# Business Analytics AI — v0.4.0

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
- **Universal Analytics workspace** with schema-aware field-role inference for time fields, numeric measures, dimensions, identifiers, and free text
- **Segment comparisons** with totals, averages, record counts, and share of total
- **Evidence-backed data signals** for missingness and concentration, without assuming a particular industry
- Interactive 2D exploration and conditional true 3D scatter
- Editable PowerPoint decision presentation
- Regression tests for upload/mapping, analytics, deterministic calculations, and Universal Analytics with GitHub Actions CI

## Generate a PDF report

1. Launch the app and upload a CSV/Excel file, or open the synthetic retail demo.
2. If multiple files are uploaded, choose the individual or compatible combined dataset you want to analyse.
3. Open the **PDF report** tab.
4. Enter a report title and select **Corporate**, **Futuristic**, or **Executive** styling.
5. Select **Generate PDF report**, then download the generated file.

The report is built from the currently selected dataset and its existing analytics profile. It includes:
- A dataset snapshot (record count, field count, missing cells, and duplicate rows)
- An executive readout and detected KPI measures
- A vector bar chart of the largest absolute numeric totals
- Verified descriptive facts, IQR review flags, and investigation prompts
- Methodology and limitations so statistical signals are not mistaken for confirmed causes

The report is generated locally in the Streamlit app session with ReportLab. It does not call an external generative-AI service. Review KPI labels, units, field definitions, and business context before sharing the PDF.

## Generate an Excel analytics report

1. Launch the app and upload a CSV/Excel file, or open the synthetic retail demo.
2. Choose the individual or compatible combined dataset to analyse.
3. Open the **Excel report** tab, enter a title, and select a workbook style.
4. Choose whether to include the original selected dataset in a **Raw Data** worksheet.
5. Generate and download the Excel analytics workbook.

The workbook contains an executive summary, detected KPI analysis, column-level data quality, verified descriptive facts, statistical review flags, and investigation prompts. Configure an optional dashboard chart by choosing a dimension, measure or record count, aggregation, and chart type; the exported chart and its source data are editable in Excel. When available, a KPI totals chart is included on the summary sheet. Tables are filterable, headers are styled, and worksheets use frozen header rows. Statistical flags are review prompts, not confirmed errors or causes. The workbook is generated locally from the selected dataset and its existing analytics profile.


## Release readiness

The automated regression suite covers the analytics engine, bulk upload, calculations, spreadsheet copilot, PowerPoint generation, PDF generation, and Excel report generation.

Before presenting a deployment as production-ready, complete this manual smoke-test checklist with a representative, non-sensitive dataset:

- [ ] Open the welcome page and enter the synthetic demo.
- [ ] Switch between Futuristic Dark, Luxury Professional, and Modern Minimal; check contrast and text legibility.
- [ ] Review Executive overview, Universal analytics, Explore data, Insights & actions, and Forecast lab.
- [ ] Exercise AI calculations, Spreadsheet copilot, and Ask your data; verify previews and outputs.
- [ ] Open the 3D lab with at least three numeric fields and confirm the conditional 3D view behaves as expected.
- [ ] Generate and open the PowerPoint, PDF, and Excel exports.
- [ ] Repeat key workflows at desktop, tablet, and phone widths; check horizontal overflow, readable labels, and reachable controls.
- [ ] Navigate interactive controls with a keyboard and confirm visible focus.
- [ ] Confirm the deployed Streamlit app has finished rebuilding from the latest main commit.

Automated tests do not replace browser/device visual checks. This repository does not currently include automated end-to-end browser tests, and performance under large workloads has not been benchmarked. Treat those as unverified until separately tested.

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Important limitations
- Universal Analytics uses deterministic, schema-aware heuristics and descriptive calculations; it is not an open-ended generative AI analyst.
- Segment comparisons and data signals describe observed data; they do not establish causation or explain why a pattern occurred.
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
