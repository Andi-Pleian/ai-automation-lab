# AI Automation Lab

A modular, self-hosted **n8n + LLM** automation laboratory for building, testing, and documenting B2B document processing, logistics operations, and data synchronization pipelines.

This repository serves as a core engineering sandbox and reusable blueprint library. Production deployments containing proprietary business logic or sensitive client records are isolated into dedicated private repositories.

---

## Architecture & Stack

* **Orchestration:** [n8n](https://n8n.io/) (self-hosted via Docker Compose)
* **AI / Multimodal Parsing:** Google Gemini API (`gemini-3.5-flash-lite` / `gemini-3.8-flash`) with retry handling
* **Deterministic Processing:** Node.js / JavaScript transformations (`Code` nodes) for schema sanitization, date arithmetic, and rule evaluation
* **Storage & Reporting:** Google Sheets API (OAuth2 deduplicated sync) and local filesystem exports (`CSV` / `XLSX`)

```text
┌───────────────────┐     ┌────────────────────┐     ┌─────────────────────┐
│   Local / Cloud   │     │   n8n Engine       │     │   Destinations      │
│   Inputs          │────▶│  • Multimodal AI   │────▶│  • Google Sheets    │
│  • PDFs           │     │  • JS Validation   │     │  • CSV / XLSX       │
│  • CSV Reports    │     │  • Deduplication   │     │  • Alerts (Planned) │
└───────────────────┘     └────────────────────┘     └─────────────────────┘
```

---

## Repository Structure

```text
ai-automation-lab/
├── docker-compose.yml              # Self-hosted n8n container & volume configuration
├── .gitignore                      # Excludes local files, credentials, and .env secrets
├── README.md                       # Repository documentation
├── input_docs/                     # Local mount (/files/input) for incoming test documents (gitignored)
├── output_data/                    # Local mount (/files/output) for generated exports (gitignored)
└── workflows/                      # Sanitized, version-controlled n8n workflow blueprints
    └── 01_pdf_extractor.json       # v1: Multimodal PDF extraction & expiration tracker
```

---

## Workflow Catalog

| ID | Workflow File | Status | Description |
| :--- | :--- | :--- | :--- |
| **01** | `workflows/01_pdf_extractor.json` | **Active** | Reads local PDFs, extracts structured JSON via Gemini AI, calculates remaining days until expiration in JavaScript, and performs an `Append or Update` sync to Google Sheets on `document_number` with dynamic conditional formatting (`<30 days` yellow, `expired` red). |
| **02** | `workflows/02_transport_order_parser.json` | *Planned* | Extracts structured route, cargo, client, and pricing fields from freight transport orders and CMR documents. |
| **03** | `workflows/03_mapguide_reconciliation.json` | *Planned* | Parses PTV Map&Guide route/cost exports and reconciles planned vs. actual trip metrics. |
| **04** | `workflows/04_expiration_alerts.json` | *Planned* | Scheduled/triggered alert dispatcher (Email / Telegram) for documents flagged with `needs_alert = true`. |

---

## Quick Start

### 1. Prerequisites
* [Docker Desktop](https://www.docker.com/products/docker-desktop/) with Docker Compose v2
* Google Gemini API key (Google AI Studio)
* Google Cloud OAuth2 credentials (with **Google Sheets API** and **Google Drive API** enabled)

### 2. Start the n8n Container
Clone the repository, create the local mount directories and external volume, and start the stack:

```bash
git clone https://github.com/<your-username>/ai-automation-lab.git
cd ai-automation-lab
mkdir -p input_docs output_data
docker volume create n8n_data
docker compose up -d
```

Open **`http://localhost:5678`** in your browser to access the n8n editor.

### 3. Import a Workflow Blueprint
1. In the n8n editor, create a new workflow and select **... -> Import from File**.
2. Choose a blueprint from `workflows/` (e.g., `workflows/01_pdf_extractor.json`).
3. Re-link your local **Google Gemini** and **Google Sheets OAuth2** credentials inside the respective nodes.
4. Drop sanitized sample files into `./input_docs` (mapped inside the container to `/files/input`) and click **Test workflow**.

---

## Security & Data Hygiene

* **Zero Secrets in Git:** Credentials are stored inside the persistent external Docker volume (`n8n_data`), never hardcoded in exported workflow JSONs.
* **Local Sandbox Isolation:** `N8N_RESTRICT_FILE_ACCESS_TO=/files` restricts container file operations strictly to `./input_docs` and `./output_data`.
* **Sanitized Fixtures Only:** Real client invoices, policies, and transport documents remain excluded via `.gitignore`.