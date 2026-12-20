# PRISMA Lite — local literature-review helper

A small, local Python/Streamlit app to turn a **research topic** into:

- An auditable **Excel workbook** with search logs, raw records, deduplication, preliminary screening, full-text queue, reviewer-confirmed studies, exclusions, a PRISMA 2020 checklist, and available abstracts.
- A **Markdown bibliography with abstracts** for the highest-ranked candidate articles.
- A **JSON review-state backup** you can restore later to continue manual screening.

No paid language model or server deployment is required. The app uses live scholarly **metadata** from OpenAlex and Crossref, and runs locally in your browser. An optional free OpenAlex key can increase the API quota.

## Installation (Windows, macOS, Linux)

Install Python 3.10+ from https://www.python.org/downloads/ (on Windows, enable *Add Python to PATH*).

For the quickest start, you can run **`start_windows.bat`** (Windows) or **`./start_mac_linux.sh`** (macOS/Linux). These launchers create a local environment, install the two Python dependencies, and open the app. Alternatively, install manually:

Open a terminal in this folder and run:

```bash
python -m venv .venv
```

Activate the environment:

- **Windows / PowerShell:** `.venv\Scripts\Activate.ps1`
- **macOS / Linux:** `source .venv/bin/activate`

Install the Python dependencies and launch:

```bash
pip install -r requirements.txt
streamlit run app.py
```

A local browser window should open at `http://localhost:8501`.

If Windows uses `py` instead of `python`, substitute `py`.

## Workflow

1. Enter a research topic, date range and source limits. OpenAlex and Crossref are preselected.
2. Click **Search scholarly literature**. The app requests actual API records and logs the search strings, dates, sources and retrieval caps.
3. Browse papers ranked by a simple topic-term heuristic. It does **not** pretend that this ranking is eligibility or scientific quality.
4. Review each paper's title/abstract and set `Advance to full text` or `Exclude at title/abstract` with a reason.
5. Obtain the full papers and, after reading them, set `Include` or `Exclude after full text` with an exclusion reason.
6. Download the Excel workbook, Markdown with retrieved abstracts, and JSON progress backup.
7. You may restore your JSON backup later and continue where you left off.

## Important PRISMA 2020 limitations

**This app is a literature-discovery and review-workflow assistant, not an automated guarantee of a PRISMA 2020 systematic review.** The PRISMA 2020 statement covers a review's reporting, including transparent methods, study selection, synthesis and limitations: https://www.prisma-statement.org/prisma-2020.

- Public search APIs can omit journals and metadata. Search your institution's required databases, such as Scopus, IEEE Xplore, or Web of Science, separately when necessary.
- The count `records retrieved` is **actual returned records**, not the number of indexed results. API caps and failed requests are documented. The software does not invent a PRISMA flow.
- Article scoring is a simple non-AI overlap heuristic. **No records are declared finally eligible automatically.**
- This app retrieves **metadata and available abstracts, not full texts**. Human reviewers must assess full-text eligibility and evidence quality.
- The Markdown uses abstracts supplied by OpenAlex/Crossref; it never fabricates missing abstracts. Abstracts may have publisher/author copyright restrictions. Follow your institution's rules on reuse and distribution.
- There is **no automatic research-gap claim, meta-analysis, or scientifically verified literature synthesis**. Those require careful source reading and expert judgment.
- The workbook is an auditable starting point, not a certified PRISMA 2020 report.

## Sources and API constraints

- OpenAlex: https://help.openalex.org/api/ — casual keyless use; free API key recommended for larger searches; `per_page` max is currently 100.
- Crossref: https://www.crossref.org/documentation/retrieve-metadata/rest-api/ — no API key required; optional email uses the polite pool.
- PRISMA 2020: https://www.prisma-statement.org/prisma-2020 — official reporting guideline and checklists.

The API requests are serial, with bounded retries. No passwords or API keys are saved to the workbook or JSON backup. Query URLs in logs omit secret parameters.

## Testing without internet

```bash
python -m unittest discover -s tests -v
```

The tests use canned publisher-style metadata, not live requests, and validate deduplication, counts, abstracts and XLSX structure. They also test long/non-ASCII metadata and check that the exported spreadsheet can be reopened by an independent workbook parser.

## Project files

- `app.py`: Streamlit browser UI and reviewer controls.
- `review_engine.py`: searches OpenAlex/Crossref, cleans abstracts, deduplicates and scores papers.
- `exporter.py`: produces Markdown and a styled Excel workbook with **XlsxWriter** (installed automatically from `requirements.txt`; Microsoft Excel itself is not required).
- `tests/`: local unit tests.
- `start_windows.bat` and `start_mac_linux.sh`: optional launch scripts.

**Data handling:** API responses are held in the app session until you export the JSON backup. No database account or cloud storage is set up by the app.

## Microsoft Excel compatibility fix (v1.1)

Earlier packages created `.xlsx` files using handwritten XML. Some Windows Excel installations displayed **“We found a problem with some content”**, even when ZIP/XML syntax checks succeeded. This version uses the established **XlsxWriter** package for workbook generation, preserving all 14 tabs, search logs, filters and formatting.

**Updating an existing installation:** extract the new ZIP into a new folder (or replace `exporter.py` and `requirements.txt` in the old project). Then run `python -m pip install -r requirements.txt` before starting the app. You do not need to redo your literature search if you previously saved the review-state JSON: import that JSON backup into the new version and export Excel again.

Existing downloaded `.xlsx` files are not modified by the upgrade; regenerate them from the saved JSON backup.
