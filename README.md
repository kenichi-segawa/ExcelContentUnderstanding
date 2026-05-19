# Excel Table Extraction — via Azure AI Content Understanding

Extract tables from local **Excel** (`.xlsx` / `.xlsm`) files using
**Azure AI Content Understanding** (`prebuilt-layout` analyzer, GA) and
print the results to the console.

- **GA service.** Uses [`azure-ai-contentunderstanding`](https://pypi.org/project/azure-ai-contentunderstanding/) **1.1.0** (GA),
  API version `2025-11-01`.
- **Excel-only by design** — non-Excel inputs are rejected up front.
- **No PDF conversion needed.** Content Understanding accepts `.xlsx` natively,
  unlike Document Intelligence's `prebuilt-layout`
  ([known limitation](https://learn.microsoft.com/azure/ai-services/document-intelligence/prebuilt/layout?view=doc-intel-4.0.0#data-extraction)).
- **No Blob Storage required.** File bytes are streamed via
  `begin_analyze_binary` directly from local disk.
- **Entra ID auth by default** (API key optional).

This folder is a companion to [`../ExcelTableExtraction`](../ExcelTableExtraction)
which uses Document Intelligence + an `xlsx → PDF → DI` fallback. This version
removes the fallback by using a service that handles XLSX directly.

---

## Project Layout

| File | Purpose |
|---|---|
| `main.py` | **Single entry point.** Validates / generates the sample file, then runs extraction. Adds `--debug` for raw-JSON dump. |
| `extract_tables.py` | Core Content Understanding client. Sends the Excel file bytes, parses tables from the returned markdown, and pretty-prints. |
| `generate_samples.py` | Builds `sample_small.xlsx`, `sample_medium.xlsx`, `sample_large.xlsx` via `openpyxl`. |
| `requirements.txt` | Python dependencies. |
| `.env.sample` | Template for `.env`. **Copy to `.env` and fill in.** |
| `.env` | Your endpoint and optional API key. **Not committed.** |
| `.gitignore` | Excludes `.env`, generated samples, `__pycache__`, etc. |
| `README.md` | This file. |

---

## Prerequisites

- Python 3.9+
- A [Microsoft Foundry resource](https://portal.azure.com/#create/Microsoft.CognitiveServicesAIFoundry)
  in a [Content Understanding supported region](https://learn.microsoft.com/azure/ai-services/content-understanding/language-region-support).
- Signed-in identity (`az login`) with **Cognitive Services User** role on the
  resource — required when using Entra ID auth.

> **Note on model deployments:** The default analyzer (`prebuilt-layout`) does
> *not* require model deployments. If you switch to a RAG analyzer like
> `prebuilt-documentSearch`, you must first configure default model deployments
> on the resource (Content Understanding Studio → Settings → connect resource
> with **auto-deployment** enabled, or call `PATCH /contentunderstanding/defaults`).
> See [Models and deployments](https://learn.microsoft.com/azure/ai-services/content-understanding/concepts/models-deployments).

## Setup

1. **Install dependencies**
   ```powershell
   pip install -r requirements.txt
   ```

2. **Configure credentials**
   Copy `.env.sample` to `.env` and fill in your endpoint:
   ```
   CONTENTUNDERSTANDING_ENDPOINT=https://<your-resource-name>.cognitiveservices.azure.com/
   CONTENTUNDERSTANDING_KEY=
   ```
   Leave `CONTENTUNDERSTANDING_KEY` blank to use Entra ID via
   `DefaultAzureCredential` (recommended). Populate it only if you need
   API-key auth.

3. **Sign in to Azure** (only needed for Entra ID auth)
   ```powershell
   az login
   ```

---

## Quick Start

```powershell
python main.py
```

Runs `sample_small.xlsx` end-to-end. Generates the sample if missing or corrupt.

## Usage

```powershell
python main.py --sample small        # built-in small sample
python main.py --sample medium       # built-in medium sample
python main.py --sample large        # built-in large sample
python main.py --file sample_large.xlsx
python main.py --file path\to\your.xlsx
python main.py --generate-samples    # (re)generate all 3 sample workbooks
```

You can also call the extractor directly:
```powershell
python extract_tables.py sample_small.xlsx
```

**Supported inputs:** `.xlsx`, `.xlsm` only. Any other extension is rejected.

---

## Output

Each detected table prints as a formatted grid:

```
═════════════════════════════════════════════════════════════════════
  TABLE 1  —  11 rows × 5 cols
+-------------+-------------+-------------+--------------+----------+
| Employee ID | Full Name   | Department  | Salary (USD) | Status   |
+-------------+-------------+-------------+--------------+----------+
| EMP-1001    | Employee 1  | Marketing   | 93675        | Active   |
| EMP-1002    | Employee 2  | Finance     | 95841        | Inactive |
...
+-------------+-------------+-------------+--------------+----------+

✓ Done – extracted 1 table(s) from sample_small.xlsx
```

Per the [Content Understanding document elements
docs](https://learn.microsoft.com/azure/ai-services/content-understanding/document/elements),
an Excel workbook is returned as a single `DocumentContent` whose `markdown`
field contains one `# Sheet name` heading followed by a GFM pipe table per
sheet. The heading becomes the printed table title.

---

## How it works

```
Local .xlsx / .xlsm
        │
        ▼
extract_tables.py
        │  read_bytes() ──► begin_analyze_binary(
        │                       analyzer_id="prebuilt-layout",
        │                       binary_input=bytes,
        │                       content_type="application/vnd.openxmlformats-…sheet")
        ▼
Azure AI Content Understanding  (Microsoft Foundry endpoint, GA API 2025-11-01)
        │
        ▼
AnalysisResult.contents[*]   (DocumentContent, mimeType=application/zip)
        │
        └── .markdown     ← sheet heading + GFM pipe tables (one per sheet)
                  │
                  ▼
         parse_markdown_tables()
                  │
                  ▼
         Pretty-printed grid → console
```

> **Why parse markdown?** For Office files (`.xlsx`, `.docx`, …) the GA Content
> Understanding API returns the workbook as one `DocumentContent` with
> `mimeType: application/zip` and emits tables **inside the `markdown` field
> only** — `tables[]` and `pages[]` are not populated. PDFs/images do populate
> the structured collections. Our extractor checks both paths and falls back to
> markdown parsing automatically.

---

## Why Content Understanding instead of Document Intelligence?

| Capability | DI `prebuilt-layout` | Content Understanding `prebuilt-layout` (GA) |
|---|---|---|
| Accepts `.xlsx` upload | ✅ | ✅ |
| Returns tables for `.xlsx` | ❌ ([documented limitation](https://learn.microsoft.com/azure/ai-services/document-intelligence/prebuilt/layout?view=doc-intel-4.0.0#data-extraction)) | ✅ (inside `markdown`) |
| Cross-page / cross-sheet tables | Per-page | Single document |
| Requires PDF fallback for Excel | Yes (`xlsx → PDF → DI`) | **No** |
| Requires a model deployment | No | No (`prebuilt-layout` only) |

Source: [Prebuilt analyzers reference](https://learn.microsoft.com/azure/ai-services/content-understanding/concepts/prebuilt-analyzers)
and [Content Understanding Python SDK README](https://learn.microsoft.com/python/api/overview/azure/ai-contentunderstanding-readme?view=azure-python).

---

## Troubleshooting

| Symptom | Likely cause | Fix |
|---|---|---|
| `ERROR: Set CONTENTUNDERSTANDING_ENDPOINT in the .env file` | `.env` missing or placeholder not replaced | Copy `.env.sample` → `.env`, fill in your endpoint |
| `DefaultAzureCredential failed to retrieve a token` | Not signed in / no Azure role | Run `az login`; assign **Cognitive Services User** role on the resource |
| `ERROR: Only Excel files are supported` | Non-`.xlsx`/`.xlsm` input | Use the [Document Intelligence variant](../ExcelTableExtraction) for PDF/images |
| `Content Understanding request failed: ... (404)` | Resource not in a supported region | Verify [region support](https://learn.microsoft.com/azure/ai-services/content-understanding/language-region-support) |
| `DefaultsNotSet` error | You switched to a RAG analyzer (`prebuilt-*Search`) but model defaults aren't configured | Open [Content Understanding Studio](https://aka.ms/cu-studio) → Settings → connect resource with auto-deployment enabled, **or** switch back to `prebuilt-layout` |
| `No tables detected` | Analyzer doesn't expose structured tables (e.g. `prebuilt-documentSearch`), or sheet has no tabular structure | Use `prebuilt-layout` (the default) |
| Garbled Unicode in console | Console code page is not UTF-8 | Run `chcp 65001` in PowerShell, or pipe output to a UTF-8 file |
