# Business Analytics AI — v0.3.1

**From Raw Data to Business Decisions.**

A Streamlit decision-intelligence prototype that turns uploaded CSV/Excel data into a structured analytical workflow.

## Capabilities
- Bulk CSV/XLSX/XLS intake with per-file validation and quality summaries
- Combined analytics for files with matching field sets, plus individual file analysis
- Guided Excel template mapping with manual confirmation, preview, and formatting-preserving export
- Synthetic retail demo
- Three visual identities: Futuristic Dark, Luxury Professional, Modern Minimal
- Dataset profiling, quality checks and verified descriptive facts
- Heuristic business KPI detection (revenue, profit, cost, quantity, orders, customers)
- IQR-based statistical outlier flags with evidence and row references
- Transparent linear-trend forecast with chronological holdout MAE compared to a naive baseline
- Standalone calculation assistant for aggregates, grouped metrics, ratios, percentages, and custom arithmetic formulas
- Preview-first spreadsheet copilot for column rename, formula columns, numeric filters, sorting, and duplicate removal
- Before/after previews, validation audit, in-session undo/redo, reset, and CSV export of the working copy
- Restricted formula parser (no eval/exec or arbitrary Python); divide-by-zero and missing results are handled explicitly
- Deterministic Ask Your Data for common descriptive questions
- Interactive 2D exploration and conditional true 3D scatter
- Editable PowerPoint decision presentation
- Regression tests for upload/mapping, analytics, and deterministic calculations with GitHub Actions CI

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Important limitations
- KPI detection is based on column names and numeric types; verify units and definitions.
- Outliers are statistical flags, not confirmed errors or fraud.
- Forecasting is a simple linear baseline, not a production forecasting system. It does not model seasonality, causal drivers or external events. A forecast is withheld when the data is too short.
- Ask Your Data supports common descriptive questions and is not an LLM-powered open-ended analyst.
- No user data is sent to an external AI service by this version.
- Bulk intake and copilot transformations run synchronously in the current app session; throughput and peak memory have not yet been benchmarked, and no files-per-minute or maximum-row guarantee is made.
- Copilot edits affect an in-session working copy only. The uploaded source file is not overwritten; download the resulting CSV to keep the transformed data.
- Template mapping preselects only unique exact/known-alias matches. Review mappings before export; populated target cells are never silently overwritten.
- Use anonymised/non-confidential data in public deployments.

## Deployment
Deploy this repository as a Streamlit Community Cloud app with `app.py` as the main file. Keep secrets out of source control. Test with a representative, non-sensitive dataset before sharing publicly.

## Quality checks
Run regression tests with `python -m unittest discover -s tests -v`. GitHub Actions runs them on pushes and pull requests.
