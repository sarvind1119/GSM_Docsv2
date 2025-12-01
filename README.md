# LBSNAA Dissertation Review & Classification Pipeline

A lightweight pipeline for extracting, reviewing and classifying dissertation/case-study documents (PDF/DOCX) using chunked LLM analysis.

This repository supports:
- Extraction of text from PDF/DOCX files
- Chunked evaluation using an LLM with modular prompt templates
- Consolidation of chunk-level outputs into a final JSON/TSV per document
- Validation of Sector / Sub-sector selections against `SectorSubsector.xlsx`
- Calibration (20–20 institutional distribution) and normalized TSV outputs in `outputs/`

This project is geared toward the LBSNAA evaluation workflow but the architecture is reusable for similar document-evaluation use cases.

---

## Quick overview

- Primary pipeline scripts:
  - `lbsnaa_pipeline_v2.py` — v2, PDF-only pipeline (OpenAI GPT-based)
  - `lbsnaa_pipeline_v3.py` — adds DOCX support and more robust handling
  - `lbsnaa_pipeline_v4.py` — recursive scanning, metadata columns (folder/sub_folder), canonical TSV output

- Utilities:
  - File renamers and prefix helpers: `add_prefix.py`, `remove_prefix.py`, `subfolderprefix.py`
  - `list_files_to_csv.py` — index files to CSV
  - `generate_prompts.py` — generates the sector/subsector prompt from Excel

---

## Requirements

- Python 3.10+ recommended
- Install dependencies from `requirements.txt`:

```powershell
pip install -r requirements.txt
```

Key libraries used: pandas, PyMuPDF (fitz), python-docx (used in v3/v4), openai, openpyxl.

---

## Environment

This project expects an OpenAI API key in the environment (used for model-based review):

Create a `.env` file or set the environment variable:

```
OPENAI_API_KEY=sk-xxx
```

See `.env.example` for pointer.

---

## Run the pipeline (example)

Process a folder of dissertations and write a normalized TSV:

```powershell
python lbsnaa_pipeline_v4.py --input_dir dissertations --output_file outputs/results.tsv
```

Interactive chooser (GUI file picker):

```powershell
python lbsnaa_pipeline_v4.py --ask
```

If you use v2 or v3, adapt the commandline arguments similarly.

---

## Outputs

Normalized TSVs are saved to `outputs/`. They contain columns like Title, Author, 100_Word_Summary, Sector, Sub-sector, numeric scores (1–5), Total_score_before/after, Rating, Recommendation, file_name, folder, sub_folder.

---

## Development

- Add or update `prompts/` text sections to tune the LLM process.
- Update `SectorSubsector.xlsx` to keep canonical mapping in-sync with institutional policy.

Tests and CI included for basic repo checks — see `.github/workflows` and `tests/`.

---

## Contributing

Please read `CONTRIBUTING.md` for how to propose changes and `CODE_OF_CONDUCT.md` for community guidelines.

---

## License

This repository is provided under the MIT license — see `LICENSE`.

---

If you'd like, I can also add an example run with a single small PDF and show a sample row of output.
