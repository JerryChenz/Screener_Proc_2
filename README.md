# Valuation Screener Tools

A suite of tools designed to maintain and visualize intrinsic valuation data for an equity screener pipeline. This system is designed to ingest standard JSON valuation outputs, manage them in a local flat-file database, and compile a PDF screener report with dynamic market price updating.

## Components

### 1. `screener_pdf.py` (The Compiler)
A terminal-based PDF generator that digests the valuation database and produces a formatted screener report.

*   **Quality Gate Logic:** Automatically scrubs entries based on the `quality_score`. Equities scoring below a defined "Quality Floor" (e.g., < 0.60) are categorized as "Gruesome" and their actionable price targets are nullified ("REJECTED").
*   **Dynamic Price Sync:** Before compiling the PDF, a minimalist UI prompts the user to sync live market prices via `yfinance`. Users can choose to update just top-tier ("Great") assets, both "Great" and "Good" assets, or skip the update entirely to use the static JSON data.
*   **Ranking Engine:** Equities are hierarchically sorted by Quality Tier, followed by their percentage discount relative to the fundamental "Entry Level."

### 2. `ui_json_ingest.py` (The Data Manager)
A lightweight Tkinter graphical interface for pasting new AI-generated JSON payloads into the database.

*   **Smart Ingestion:** Automatically reads the `ticker` key from the pasted JSON payload.
*   **Database Sync:** If the ticker is new, it appends the record. If the ticker already exists, it entirely overwrites the old block with the newly pasted JSON payload ("Updated and Replaced").
*   **PDF Trigger:** Includes a one-click button to spawn a subprocess and execute `screener_pdf.py` directly from the interface.

## System Workflow

1.  **Ingestion:** Generate a valuation payload from the AI Valuation system.
2.  **Paste & Sync:** Open `ui_json_ingest.py`, paste the JSON output, and click **"Sync to Database"**.
3.  **Compile:** Click **"Update Screener PDF"** in the UI (or run `screener_pdf.py` directly).
4.  **Fetch Live Data:** Choose the desired market update scope via the pop-up prompt.
5.  **Review:** Open `Screener_Report.pdf` to review the sorted, quality-filtered equity rankings.

## Prerequisites & Dependencies
*   Python 3.8+
*   `yfinance` (for live market data retrieval)
*   `reportlab` (for PDF generation)

*Note: The PDF compiler relies on local system fonts to render Chinese characters. If no supported font is found, CJK characters will render as blank spaces.*
