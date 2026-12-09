"""
Serviciu local de anonimizare documente (DOCX / PDF) pentru n8n.

- DOCX: se editeaza direct XML-ul (document, header, footer, footnotes, comments,
  metadata, linkuri mailto), asa ca formatarea ramane 100% intacta.
  Textul spart in mai multe "run"-uri Word este tratat corect.
- PDF: redactare reala (textul original este ELIMINAT din fisier, nu doar acoperit),
  apoi se reinsereaza textul fake in acelasi loc, cu dimensiune/culoare/stil apropiate.

Endpoints:
  GET  /health
  POST /extract    (multipart: file)                     -> {"filename","ext","text"}
  POST /anonymize  (multipart: file, entities, locale)   -> fisierul anonimizat (binary)
"""
import hashlib
import io
import json
import os
import re
import random
import string
import unicodedata
import zipfile
from typing import Dict, List, Optional, Tuple

from faker import Faker
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import JSONResponse, Response
from lxml import etree

try:
    import pymupdf
except ImportError:  # versiuni vechi
    import fitz as pymupdf

SALT = os.environ.get("ANON_SALT", "schimba-ma-in-docker-compose")
REPORT_DIR = os.environ.get("REPORT_DIR", "")  # ex: /files/report (optional)

app = FastAPI(title="Doc Anonymizer")

# ----------------------------------------------------------------------------
# Utilitare generale
# ----------------------------------------------------------------------------
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}
W_P, W_T, W_DEL, W_INSTR = f"{{{W}}}p", f"{{{W}}}t", f"{{{W}}}delText", f"{{{W}}}instrText"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def norm(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip().lower()


def flex_pattern(key: str) -> str:
    """Escape + spatiile devin \\s+ (tolereaza nbsp / spatii duble)."""
    return r"\s+".join(re.escape(tok) for tok in key.split())


def match_case(src: str, dst: str) -> str:
    letters = [c for c in src if c.isalpha()]
    if len(letters) > 1 and all(c.isupper() for c in letters):
        return dst.upper()
    return dst


def build_pattern(keys: List[str]) -> Optional[re.Pattern]:
    keys = sorted({k for k in keys if k and len(k.strip()) >= 2}, key=len, reverse=True)
    if not keys:
        return None
    parts = []
    for k in keys:
        k = k.strip()
        pre = r"(?<!\w)" if re.match(r"\w", k[0]) else ""
        post = r"(?!\w)" if re.match(r"\w", k[-1]) else ""
        parts.append(f"{pre}(?:{flex_pattern(k)}){post}")
    return re.compile("|".join(parts), re.IGNORECASE)


def ascii_safe(text: str) -> str:
    """Pentru fonturile base-14 din PDF: pastram cp1252, restul -> ASCII."""
    out = []
    for ch in text:
        try:
            ch.encode("cp1252")
            out.append(ch)
        except UnicodeEncodeError:
            out.append(unicodedata.normalize("NFKD", ch).encode("ascii", "ignore").decode() or "?")
    return "".join(out)


# ----------------------------------------------------------------------------
# Detectie cu regex (date structurate)
# ----------------------------------------------------------------------------
RO_COUNTIES = ["AB", "AR", "AG", "BC", "BH", "BN", "BT", "BV", "BR", "B", "BZ", "CS", "CL", "CJ", "CT", "CV",
               "DB", "DJ", "GL", "GR", "GJ", "HR", "HD", "IL", "IS", "IF", "MM", "MH", "MS", "NT", "OT", "PH",
               "SM", "SJ", "SB", "SV", "TR", "TM", "TL", "VS", "VL", "VN"]
_cty = "|".join(sorted(RO_COUNTIES, key=len, reverse=True))
EU_VAT = "AT|BE|BG|CY|CZ|DE|DK|EE|EL|ES|FI|FR|GB|HR|HU|IE|IT|LT|LU|LV|MT|NL|PL|PT|RO|SE|SI|SK"

# (kind, regex, grup) - grup 0 = tot match-ul, 1 = doar grupul de dupa eticheta
PATTERNS: List[Tuple[str, re.Pattern, int]] = [
    ("email", re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}"), 0),
    ("iban", re.compile(r"(?<![A-Za-z0-9])[A-Z]{2}\d{2}(?:[ ]?[A-Z0-9]{4}){2,7}(?:[ ]?[A-Z0-9]{1,4})?(?![A-Za-z0-9])"), 0),
    ("iban", re.compile(r"(?i:IBAN)\s*[:.]?\s*([A-Z]{2}\d{2}(?: ?[A-Z0-9]{4}){2,7}(?: ?[A-Z0-9]{1,4})?)(?![A-Za-z0-9])"), 1),
    ("bic", re.compile(r"(?i:\b(?:BIC|SWIFT)(?:[/ ]?(?:BIC|code))?)\s*[:.]?\s*([A-Z]{4}[A-Z]{2}[A-Z0-9]{2}(?:[A-Z0-9]{3})?)(?![A-Za-z0-9])"), 1),
    ("cnp", re.compile(r"(?<!\d)[1-8]\d{12}(?!\d)"), 0),
    ("regno", re.compile(r"(?<![\w])[JFC]\d{1,2}/\d{1,6}/\d{4}(?![\w])"), 0),
    ("vat", re.compile(rf"(?<![\w])(?:{EU_VAT})\d{{8,12}}(?![\w])"), 0),
    ("vat", re.compile(
        r"(?i:\b(?:CUI|CIF|C\.U\.I\.?|cod\s+fiscal|VAT(?:\s*(?:ID|no\.?|number|nr\.?))?|USt\.?-?Id\.?(?:-?Nr\.?)?|"
        r"Steuer-?nr\.?|Tax\s*(?:ID|no\.?)|company\s*(?:no|number)))\s*[:.\-]?\s*"
        r"((?:[A-Z]{2}\s?)?\d[\d\s./\-]{4,16}\d)"), 1),
    ("phone", re.compile(r"(?<![\w+])(?:\+|00)\d{1,3}[\s.\-/]?(?:\(0\)[\s.\-]?)?\d{1,4}(?:[\s.\-/]?\d{2,4}){2,4}(?!\d)"), 0),
    ("phone", re.compile(
        r"(?i:\b(?:tel(?:efon)?|phone|fax|mobil(?:e)?|handy|gsm|mob)\.?)\s*[:.\-]?\s*"
        r"(\+?\d[\d\s.\-/()]{6,20}\d)"), 1),
    ("plate", re.compile(rf"(?<![\w])(?:{_cty})[\s\-]?\d{{2,3}}[\s\-]?[A-Z]{{3}}(?![\w])"), 0),
    ("plate", re.compile(
        r"(?i:\b(?:kennzeichen|plate(?:\s*no\.?)?|registration|nr\.?\s*[iî]nmatricul\w*|[iî]nmatricul\w*|truck|trailer|"
        r"remorc\w*|vehicul\w*|tractor\w*|zugmaschine|auflieger|lkw|kfz))\s*[:#\-]?\s*"
        r"((?:[A-Z]{1,3}[\s\-][A-Z]{1,2}[\s\-]?\d{1,4}[A-Z]?|[A-Z]{2}\d{2}\s?[A-Z]{3}|[A-Z]{2}-\d{3}-[A-Z]{2}))(?![\w])"), 1),
    ("postcode", re.compile(r"(?<![\w])[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2}(?![\w])"), 0),
    ("street", re.compile(
        r"(?<![\w])[A-ZÄÖÜ][a-zäöüß]+(?:\s[A-ZÄÖÜ][a-zäöüß]+)?(?:straße|strasse|str\.|weg|allee|platz|gasse|ring|damm)\s*\d{1,4}\s?[a-z]?(?![\w])"), 0),
    ("street", re.compile(
        r"(?i:\b(?:str(?:ada|\.)?|b-?dul(?:ul)?|bd\.?|calea|aleea|[sșş]oseaua|[sșş]os\.))\s+"
        r"[A-ZĂÂÎȘȚŞŢ][\wăâîșțşţ.\-]*(?:\s+[A-ZĂÂÎȘȚŞŢ0-9][\wăâîșțşţ.\-]*){0,3}"
        r"(?:,?\s*(?i:nr|no)\.?\s*\d+[A-Za-z]?)?"), 0),
    ("street", re.compile(
        r"(?<![\w])\d{1,4}\s+[A-Z][a-z]+(?:\s[A-Z][a-z]+)?\s+(?:Street|St\.?|Road|Rd\.?|Avenue|Ave\.?|Lane|Drive|Way|Close|Court)(?![\w])"), 0),
]

PRIORITY = ["iban", "email", "cnp", "regno", "vat", "bic", "phone", "plate", "postcode", "street"]


IBAN_LEN = {"RO": 24, "DE": 22, "GB": 22, "FR": 27, "IT": 27, "ES": 24, "NL": 18, "BE": 16, "AT": 20, "HU": 28, "PL": 28,
            "BG": 22, "CZ": 24, "SK": 24, "IE": 22, "PT": 25, "SE": 24, "DK": 18, "FI": 18, "LU": 20, "GR": 27, "HR": 21,
            "SI": 19, "LT": 20, "LV": 21, "EE": 20, "CY": 28, "MT": 31, "CH": 21}


def trim_iban(val: str) -> str:
    """Taie candidatul la lungimea standard a IBAN-ului tarii (evita sa inghita 'BIC', 'Camion' etc.)."""
    n = IBAN_LEN.get(val[:2].upper())
    if not n:
        return val
    cnt = 0
    for i, ch in enumerate(val):
        if not ch.isspace():
            cnt += 1
            if cnt == n:
                return val[: i + 1]
    return val


def mod97_ok(iban: str) -> bool:
    s = re.sub(r"\s", "", iban).upper()
    if not (15 <= len(s) <= 34):
        return False
    s = s[4:] + s[:4]
    try:
        return int("".join(str(int(c, 36)) for c in s)) % 97 == 1
    except ValueError:
        return False


def cnp_ok(c: str) -> bool:
    w = [2, 7, 9, 1, 4, 6, 3, 5, 8, 2, 7, 9]
    r = sum(int(a) * b for a, b in zip(c[:12], w)) % 11
    return int(c[12]) == (1 if r == 10 else r)


def detect_regex(text: str) -> List[Tuple[str, str]]:
    cands = []  # (start, end, kind, value)
    for kind, rx, grp in PATTERNS:
        for m in rx.finditer(text):
            val = m.group(grp)
            if not val:
                continue
            val = val.strip()
            if kind == "iban":
                val = trim_iban(val)
                if not (mod97_ok(val) or grp == 1):
                    continue
            if kind == "cnp" and not cnp_ok(val):
                continue
            if kind == "phone" and len(re.sub(r"\D", "", val)) < 7:
                continue
            cands.append((m.start(grp), m.start(grp) + len(val), kind, val))
    cands.sort(key=lambda c: (PRIORITY.index(c[2]), -(c[1] - c[0])))
    taken: List[Tuple[int, int]] = []
    out, seen = [], set()
    for s, e, kind, val in cands:
        if any(s < te and e > ts for ts, te in taken):
            continue
        taken.append((s, e))
        if norm(val) not in seen:
            seen.add(norm(val))
            out.append((val, kind))
    return out


# ----------------------------------------------------------------------------
# Generare date fake (deterministic: aceeasi valoare -> acelasi fake)
# ----------------------------------------------------------------------------
LEGAL = re.compile(r"\s*\b(S\.?R\.?L\.?(?:-D)?|S\.?A\.?|S\.?C\.?S\.?|P\.?F\.?A\.?|GmbH(?: & Co\. ?KG)?|AG|KG|UG|e\.?V\.?|"
                   r"Ltd\.?|Limited|LLC|Inc\.?|PLC|B\.?V\.?|N\.?V\.?|S\.?p\.?A\.?|S\.?r\.?l\.?|SAS|SARL|Sp\. ?z ?o\.?o\.?)\s*$",
                   re.IGNORECASE)
COUNTRIES = {"romania", "românia", "germany", "deutschland", "germania", "uk", "united kingdom", "great britain", "england",
             "france", "franta", "franța", "italy", "italia", "spain", "spania", "netherlands", "olanda", "belgium", "belgia",
             "austria", "hungary", "ungaria", "poland", "polonia", "bulgaria", "ro", "de", "gb", "fr", "it", "es", "nl", "usa"}
BRAND_WORDS = ["Logistics", "Transport", "Trans", "Cargo", "Freight", "Spedition", "Logistik", "Express", "Group"]


def guess_locale(text: str) -> str:
    t = " " + text.lower() + " "
    ro = sum(t.count(w) for w in [" str.", "strada", " nr.", "s.r.l", " srl", "bucure", "județ", "judet", "factura", "ă", "ț", "ș"])
    de = sum(t.count(w) for w in ["straße", "strasse", "gmbh", " und ", "referenz", "ladestelle", "rechnung", "ä", "ö", "ü", "ß"])
    en = sum(t.count(w) for w in [" ltd", " the ", " and ", "street", "invoice", " limited"])
    best = max([("ro_RO", ro), ("de_DE", de), ("en_GB", en)], key=lambda x: x[1])
    return best[0] if best[1] > 0 else "en_GB"


class FakeGen:
    def __init__(self, locale: str):
        self.locale = locale
        self._cache: Dict[str, Faker] = {}
        self._h = 0

    @property
    def fk(self) -> Faker:
        return self._fk(self.locale)

    def _fk(self, loc: str) -> Faker:
        if loc not in self._cache:
            self._cache[loc] = Faker(loc)
        f = self._cache[loc]
        f.seed_instance(self._h % (2 ** 32))
        return f

    def _seed(self, kind: str, value: str):
        self._h = int(hashlib.sha256(f"{SALT}|{kind}|{norm(value)}".encode()).hexdigest(), 16)
        return random.Random(self._h)

    def _loc_for(self, v: str) -> str:
        """Strazile germane/englezesti primesc fake din locale-ul potrivit, indiferent de limba documentului."""
        if re.search(r"(stra(ß|ss)e|str\.|weg|allee|platz|gasse|ring|damm)\s*\d", v, re.I):
            return "de_DE"
        if re.search(r"\b(street|road|avenue|lane|drive|close|court|way|st\.?|rd\.?|ave\.?)\b", v, re.I) or re.match(r"^[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2}$", v):
            return "en_GB"
        return self.locale

    @staticmethod
    def _closest(cands: List[str], orig: str) -> str:
        # preferam variantele nu mai lungi decat originalul (layout), apoi cele mai apropiate ca lungime
        return min(cands, key=lambda c: (len(c) > len(orig), abs(len(c) - len(orig))))

    @staticmethod
    def _shape(s: str, rng, keep: int = 0) -> str:
        out, kept = [], 0
        for ch in s:
            if ch.isalnum() and kept < keep:
                out.append(ch); kept += 1
            elif ch.isdigit():
                out.append(rng.choice(string.digits))
            elif ch.isalpha() and ch.isupper():
                out.append(rng.choice(string.ascii_uppercase))
            elif ch.isalpha():
                out.append(rng.choice(string.ascii_lowercase))
            else:
                out.append(ch)
        return "".join(out)

    def person(self, v, rng):
        return self._closest([self.fk.name() for _ in range(25)], v)

    def company(self, v, rng):
        m = LEGAL.search(v)
        suffix = m.group(1) if m else ""
        base = v[: m.start()] if m else v
        cands = [f"{self.fk.last_name()} {rng.choice(BRAND_WORDS)}" for _ in range(30)]
        fake = self._closest(cands, base.strip())
        return f"{fake} {suffix}".strip()

    def street(self, v, rng):
        fk = self._fk(self._loc_for(v))
        fake = self._closest([fk.street_address() for _ in range(25)], v)
        if re.search(r"\d", v) and not re.search(r"\d", fake):
            fake += f" {rng.randint(1, 99)}"
        return fake

    def city(self, v, rng):
        fk = self._fk(self._loc_for(v))
        name = fk.city_name if hasattr(fk, "city_name") else fk.city
        return self._closest([name() for _ in range(25)], v)

    def email(self, v, rng):
        def one():
            local = re.sub(r"[^a-z0-9]+", ".", ascii_safe(self.fk.name()).lower()).strip(".")
            dom = re.sub(r"[^a-z0-9]+", "-", ascii_safe(self.fk.last_name()).lower()).strip("-")
            return f"{local}@{dom}.example.com"
        return self._closest([one() for _ in range(30)], v)

    def phone(self, v, rng):
        keep = 4 if v.startswith("00") else 2   # pastram prefixul de tara (+40 / 0044) sau 07
        n, out = 0, []
        for ch in v:
            if ch.isdigit():
                n += 1
                out.append(ch if n <= keep else rng.choice(string.digits))
            else:
                out.append(ch)
        res = "".join(out)
        return re.sub(r"\(\d\)", "(0)", res) if "(0)" in v else res

    def iban(self, v, rng):
        comp = re.sub(r"\s", "", v).upper()
        cc, body = comp[:2], comp[4:]
        nb = "".join(rng.choice(string.digits) if c.isdigit() else rng.choice(string.ascii_uppercase) for c in body)
        num = "".join(str(int(c, 36)) for c in nb + cc + "00")
        new = f"{cc}{98 - int(num) % 97:02d}{nb}"
        out, i = [], 0
        for ch in v:
            if ch.isspace():
                out.append(ch)
            else:
                out.append(new[i]); i += 1
        return "".join(out)

    def bic(self, v, rng):
        return "".join(c if 4 <= i < 6 else rng.choice(string.ascii_uppercase) if c.isalpha() else rng.choice(string.digits)
                       for i, c in enumerate(v))

    def cnp(self, v, rng):
        body = v[0] + f"{rng.randint(0, 99):02d}{rng.randint(1, 12):02d}{rng.randint(1, 28):02d}" \
                      f"{rng.randint(1, 41):02d}{rng.randint(1, 999):03d}"
        w = [2, 7, 9, 1, 4, 6, 3, 5, 8, 2, 7, 9]
        r = sum(int(a) * b for a, b in zip(body, w)) % 11
        return body + str(1 if r == 10 else r)

    def plate(self, v, rng):
        if re.match(rf"^(?:{_cty})[\s\-]?\d{{2,3}}[\s\-]?[A-Z]{{3}}$", v):
            county = rng.choice(RO_COUNTIES)
            def rep(m):
                tok = m.group(0)
                if rep.first:
                    rep.first = False
                    return county
                if tok.isdigit():
                    return str(rng.randint(10 ** (len(tok) - 1), 10 ** len(tok) - 1))
                return "".join(rng.choice("ABCDEFGHJKLMNPRSTUVWXYZ") for _ in tok)
            rep.first = True
            return re.sub(r"[A-Z]+|\d+", rep, v)
        return self._shape(v, rng)

    def generic_digits(self, v, rng, keep_prefix=True):
        keep = len(re.match(r"^[A-Za-z]*", v).group(0)) if keep_prefix else 0
        return self._shape(v, rng, keep=keep)

    def part_fake(self, p: str, rng) -> str:
        if re.match(r"^(?:[A-Z]{1,2}[- ]?)?\d{4,6}\b", p) or re.match(r"^[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2}\b", p):
            return f"{self._fk(self._loc_for(p)).postcode()} {self.city(p, rng)}"
        if re.search(r"\d", p) and re.search(r"[A-Za-zĂÂÎȘȚăâîșț]{3,}", p):
            return self.street(p, rng)
        return self.city(p, rng)

    def make(self, kind: str, value: str) -> Dict[str, str]:
        """Returneaza {original: fake} (poate fi mai multe intrari, ex. adresa)."""
        rng = self._seed(kind, value)
        if kind == "addrpart":
            return {} if norm(value) in COUNTRIES else {value: self.part_fake(value, rng)}
        fn = {
            "person": self.person, "company": self.company, "place": self.company,
            "street": self.street, "email": self.email, "phone": self.phone, "iban": self.iban,
            "bic": self.bic, "cnp": self.cnp, "plate": self.plate,
            "vat": self.generic_digits, "regno": self.generic_digits,
            "postcode": lambda v, rng: self._shape(v, rng),
        }.get(kind)
        if not fn:
            return {}
        return {value: fn(value, rng)}


BLACKLIST = {"eur", "gbp", "ron", "usd", "cmr", "iban", "bic", "swift", "tel", "fax", "email", "e-mail", "ref", "date", "datum"}


def verify_in_text(value: str, text: str) -> bool:
    return re.search(flex_pattern(value.strip()), text, re.IGNORECASE) is not None


def build_mapping(entities: List[Tuple[str, str]], text: str, locale: str) -> Dict[str, Tuple[str, str]]:
    """entities: [(valoare, tip)] -> {norm(original): (original, fake)}"""
    gen = FakeGen(locale)
    mapping: Dict[str, Tuple[str, str]] = {}
    for value, kind in entities:
        value = value.strip()
        if len(value) < 3 or norm(value) in BLACKLIST or norm(value) in COUNTRIES:
            continue
        for orig, fake in gen.make(kind, value).items():
            if norm(orig) not in mapping and norm(orig) != norm(fake):
                mapping[norm(orig)] = (orig, fake)
    return mapping


# ----------------------------------------------------------------------------
# Extragere text
# ----------------------------------------------------------------------------
def nearest_p(el):
    anc = el.xpath("ancestor::w:p[1]", namespaces=NS)
    return anc[0] if anc else None


def paragraph_ts(p):
    return [t for t in p.iter(W_T, W_DEL) if nearest_p(t) is p]


DOCX_TEXT_PARTS = re.compile(r"^word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$")


def docx_text(data: bytes) -> str:
    out = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in z.namelist():
            if DOCX_TEXT_PARTS.match(name):
                root = etree.fromstring(z.read(name))
                for p in root.iter(W_P):
                    s = "".join(t.text or "" for t in paragraph_ts(p))
                    if s.strip():
                        out.append(s)
    return "\n".join(out)


def pdf_text(data: bytes) -> str:
    with pymupdf.open(stream=data, filetype="pdf") as doc:
        return "\n".join(page.get_text() for page in doc)


def extract_text(ext: str, data: bytes) -> str:
    if ext == "docx":
        return docx_text(data)
    if ext == "pdf":
        return pdf_text(data)
    raise HTTPException(415, f"Format nesuportat: .{ext} (doar docx / pdf)")


# ----------------------------------------------------------------------------
# DOCX: inlocuire la nivel de paragraf, peste mai multe run-uri
# ----------------------------------------------------------------------------
class Replacer:
    def __init__(self, mapping: Dict[str, Tuple[str, str]]):
        self.mapping = mapping
        self.pattern = build_pattern([o for o, _ in mapping.values()])
        self.counts: Dict[str, int] = {}

    def sub_fn(self, m: re.Match) -> str:
        hit = self.mapping.get(norm(m.group(0)))
        if not hit:
            return m.group(0)
        self.counts[hit[0]] = self.counts.get(hit[0], 0) + 1
        return match_case(m.group(0), hit[1])

    def sub(self, s: str) -> str:
        return self.pattern.sub(self.sub_fn, s) if self.pattern else s


def replace_in_paragraph(p, rep: Replacer):
    ts = paragraph_ts(p)
    if not ts or not rep.pattern:
        return
    texts = [t.text or "" for t in ts]
    full = "".join(texts)
    matches = list(rep.pattern.finditer(full))
    if not matches:
        return
    owner, local = [], []
    for i, s in enumerate(texts):
        for j in range(len(s)):
            owner.append(i); local.append(j)
    chars = [list(s) for s in texts]
    changed = set()
    for m in matches:
        new = rep.sub_fn(m)
        for k in range(m.start(), m.end()):
            chars[owner[k]][local[k]] = ""
            changed.add(owner[k])
        chars[owner[m.start()]][local[m.start()]] = new
    for i in changed:
        ts[i].text = "".join(chars[i])
        ts[i].set(XML_SPACE, "preserve")


def process_docx(data: bytes, rep: Replacer) -> bytes:
    zin = zipfile.ZipFile(io.BytesIO(data))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            raw = zin.read(info.filename)
            name = info.filename
            if DOCX_TEXT_PARTS.match(name):
                root = etree.fromstring(raw)
                for p in root.iter(W_P):
                    replace_in_paragraph(p, rep)
                for it in root.iter(W_INSTR):          # coduri de camp (ex. HYPERLINK "mailto:...")
                    if it.text:
                        it.text = rep.sub(it.text)
                for el in root.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"):
                    for a in ("descr", "title"):
                        if el.get(a):
                            el.set(a, rep.sub(el.get(a)))
                raw = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            elif name.startswith("word/_rels/") and name.endswith(".rels"):
                root = etree.fromstring(raw)
                for r in root:
                    if r.get("TargetMode") == "External" and r.get("Target"):
                        r.set("Target", rep.sub(r.get("Target")))
                raw = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            elif name == "docProps/core.xml":
                s = raw.decode("utf8")
                s = re.sub(r"(<dc:creator>).*?(</dc:creator>)", r"\1Demo User\2", s)
                s = re.sub(r"(<cp:lastModifiedBy>).*?(</cp:lastModifiedBy>)", r"\1Demo User\2", s)
                raw = s.encode("utf8")
            elif name == "docProps/app.xml":
                s = raw.decode("utf8")
                s = re.sub(r"(<Company>).*?(</Company>)", r"\1Demo Company\2", s)
                s = re.sub(r"(<Manager>).*?(</Manager>)", r"\1Demo Manager\2", s)
                raw = s.encode("utf8")
            zout.writestr(info, raw)
    return buf.getvalue()


# ----------------------------------------------------------------------------
# PDF: redactare reala + reinserare text fake
# ----------------------------------------------------------------------------
def _base14(flags: int, fontname: str) -> str:
    n = fontname.lower()
    bold = bool(flags & 16) or "bold" in n or "black" in n
    ital = bool(flags & 2) or "italic" in n or "oblique" in n
    if flags & 8 or "mono" in n or "courier" in n:
        fam = {(0, 0): "cour", (1, 0): "cobo", (0, 1): "coit", (1, 1): "cobi"}
    elif flags & 4 or "times" in n or "serif" in n and "sans" not in n:
        fam = {(0, 0): "tiro", (1, 0): "tibo", (0, 1): "tiit", (1, 1): "tibi"}
    else:
        fam = {(0, 0): "helv", (1, 0): "hebo", (0, 1): "heit", (1, 1): "hebi"}
    return fam[(int(bold), int(ital))]


def _rgb(c: int):
    return (((c >> 16) & 255) / 255, ((c >> 8) & 255) / 255, (c & 255) / 255)


def process_pdf(data: bytes, rep: Replacer) -> bytes:
    doc = pymupdf.open(stream=data, filetype="pdf")
    keys = [o for o, _ in rep.mapping.values()]
    keys.sort(key=len, reverse=True)
    for page in doc:
        # 1) gasim toate aparitiile (cele mai lungi prima, fara suprapuneri)
        hits: List[Tuple[pymupdf.Rect, str]] = []
        for k in keys:
            for r in page.search_for(k):
                if any(r.intersects(h) and (r & h).get_area() > 0.3 * r.get_area() for h, _ in hits):
                    continue
                hits.append((r, k))
        if not hits:
            continue
        # 2) info font/culoare/baseline + culoare fundal, inainte de redactare
        pix = page.get_pixmap(dpi=72)
        spans = [s for b in page.get_text("dict")["blocks"] if b.get("type") == 0
                 for l in b["lines"] for s in l["spans"]]
        words = [w for w in page.get_text("words")
                 if not any((pymupdf.Rect(w[:4]) & h).get_area() > 0.3 * pymupdf.Rect(w[:4]).get_area() for h, _ in hits)]
        jobs = []
        for r, k in hits:
            best, area = None, 0
            for s in spans:
                a = (pymupdf.Rect(s["bbox"]) & r).get_area()
                if a > area:
                    best, area = s, a
            if not best:
                continue
            x = min(max(int(r.x0) + 1, 0), pix.width - 1)
            y = min(max(int(r.y0) + 1, 0), pix.height - 1)
            bg = tuple(c / 255 for c in pix.pixel(x, y)[:3])
            orig_txt = page.get_textbox(r) or k
            fake = match_case(orig_txt, rep.mapping[norm(k)][1])
            rep.counts[k] = rep.counts.get(k, 0) + 1
            nxt = [w[0] for w in words if w[0] >= r.x1 - 1 and min(w[3], r.y1) - max(w[1], r.y0) > 0.5 * r.height]
            avail = (min(nxt) - r.x0 - 2) if nxt else (page.rect.x1 - 36 - r.x0)
            jobs.append((r, best, bg, fake, max(avail, r.width)))
        for r, s, bg, fake, avail in jobs:
            page.add_redact_annot(r, fill=bg)
        try:
            page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE, graphics=pymupdf.PDF_REDACT_LINE_ART_NONE)
        except TypeError:
            page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_NONE)
        # 3) text fake, in acelasi loc
        for r, s, bg, fake, avail in jobs:
            fn, fs = _base14(s["flags"], s["font"]), s["size"]
            txt = ascii_safe(fake)
            w = pymupdf.get_text_length(txt, fontname=fn, fontsize=fs)
            if w > avail:                       # mai lung decat spatiul liber -> micsoram fontul
                fs = max(fs * avail / w, fs * 0.55)
            page.insert_text(pymupdf.Point(r.x0, s["origin"][1]), txt, fontname=fn, fontsize=fs, color=_rgb(s["color"]))
        # linkuri mailto / uri
        for link in page.get_links():
            if link.get("uri"):
                new = rep.sub(link["uri"])
                if new != link["uri"]:
                    link["uri"] = new
                    page.update_link(link)
    doc.set_metadata({})
    try:
        doc.del_xml_metadata()
    except Exception:
        pass
    out = doc.tobytes(garbage=4, deflate=True, clean=True)
    doc.close()
    return out


# ----------------------------------------------------------------------------
# Pipeline
# ----------------------------------------------------------------------------
def anonymize_bytes(filename: str, data: bytes, llm_entities: List[dict], locale: str = "auto"):
    ext = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""
    text = extract_text(ext, data)
    if len(text.strip()) < 20:
        raise HTTPException(422, "Documentul nu are strat de text (PDF scanat?). Este nevoie de OCR inainte.")
    if locale == "auto":
        locale = guess_locale(text)

    entities: List[Tuple[str, str]] = detect_regex(text)
    seen = {norm(v) for v, _ in entities}
    dropped = []
    for e in llm_entities:
        v, k = str(e.get("value", "")).strip(), str(e.get("kind", "")).strip()
        if not v or k not in {"person", "company", "address", "place"}:
            continue
        # adresele se verifica/inlocuiesc pe bucati (in PDF o adresa e adesea pe doua randuri)
        items = [(p.strip(), "addrpart") for p in re.split(r"[,\n;]", v) if len(p.strip()) >= 3] if k == "address" else [(v, k)]
        for val, kk in items:
            if norm(val) in seen:
                continue
            if not verify_in_text(val, text):     # eliminam halucinatiile modelului
                dropped.append(val)
                continue
            seen.add(norm(val))
            entities.append((val, kk))

    mapping = build_mapping(entities, text, locale)
    rep = Replacer(mapping)
    out = process_docx(data, rep) if ext == "docx" else process_pdf(data, rep)

    report = {
        "filename": filename, "locale": locale,
        "replacements": [{"original": o, "fake": f, "count": rep.counts.get(o, 0)} for o, f in mapping.values()],
        "not_found_in_layout": [o for o, _ in mapping.values() if rep.counts.get(o, 0) == 0],
        "llm_hallucinations_dropped": dropped,
    }
    return out, report, ext


@app.get("/health")
def health():
    return {"ok": True}


@app.post("/extract")
async def extract(file: UploadFile = File(...)):
    data = await file.read()
    ext = (file.filename or "").rsplit(".", 1)[-1].lower()
    return {"filename": file.filename, "ext": ext, "text": extract_text(ext, data)}


@app.post("/anonymize")
async def anonymize(file: UploadFile = File(...), entities: str = Form("[]"), locale: str = Form("auto")):
    data = await file.read()
    try:
        llm_entities = json.loads(entities)
    except json.JSONDecodeError:
        raise HTTPException(400, "`entities` trebuie sa fie JSON valid")
    out, report, ext = anonymize_bytes(file.filename or "document", data, llm_entities, locale)
    if REPORT_DIR:
        os.makedirs(REPORT_DIR, exist_ok=True)
        with open(os.path.join(REPORT_DIR, os.path.basename(file.filename) + ".report.json"), "w", encoding="utf8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
    mime = ("application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            if ext == "docx" else "application/pdf")
    return Response(content=out, media_type=mime, headers={
        "X-Anon-Replaced": str(sum(r["count"] for r in report["replacements"])),
        "X-Anon-NotFound": str(len(report["not_found_in_layout"])),
    })
