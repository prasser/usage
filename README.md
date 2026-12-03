# Usage analysis

Generate PNG visualizations and a PowerPoint report from project Excel exports,
including registered projects, data services, unique people and medical research topics.

## Installation

Python 3.11 or 3.12 is recommended. Run the following commands in the repository
directory. Using a virtual environment is recommended.

### Windows (PowerShell)

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

### Linux / macOS

```bash
python3 -m venv .venv
.venv/bin/python -m pip install --upgrade pip
.venv/bin/python -m pip install -r requirements.txt
```

If you already have a suitable Python environment, the installation command is
simply:

```bash
python -m pip install -r requirements.txt
```

The requirements file includes the German spaCy language model
`de_core_news_sm`, so no separate spaCy model installation is necessary.

The first run of visualization 00 also downloads these models from Hugging Face:

- [HUMADEX/german_medical_ner](https://huggingface.co/HUMADEX/german_medical_ner)
- [paraphrase-multilingual-MiniLM-L12-v2](https://huggingface.co/sentence-transformers/paraphrase-multilingual-MiniLM-L12-v2)

Internet access and sufficient disk space for PyTorch and the model cache are
required during setup. The models are cached locally and process the project
texts locally; no external inference API or API key is required. A GPU is not
required. Do not commit the virtual environment or model cache.

## Running the analysis

With the virtual environment created above, use
`.\.venv\Scripts\python.exe` on Windows or `.venv/bin/python` on Linux/macOS
instead of `python` in the following examples.

```bash
python usage-analysis.py projects.xlsx --output-dir output
```

Multiple Excel exports can also be supplied:

```bash
python usage-analysis.py projects_1.xlsx projects_2.xlsx --output-dir output
```

Without arguments, the script uses the paths configured in
`DEFAULT_INPUT_FILE` and `DEFAULT_OUTPUT_DIR`. These are machine-specific;
pass explicit paths when running on another computer.

## Visualizations

The script generates individual PNG files and a consolidated PowerPoint report.
All quarterly figures group projects by
their registration date (`Registered`), not by the date of service delivery
or completion.

| No. | PNG file | Description |
| --- | --- | --- |
| 00 | `00_medical_topic_wordcloud.png` | Automatically extracted medical topics from project titles and descriptions; similar terms are grouped and weighted by project frequency and relevance. |
| 01 | `01_registered_projects_per_quarter.png` | Number of distinct registered projects per quarter. |
| 02 | `02_registered_projects_per_quarter_by_origin.png` | Distinct registered projects per quarter, shown as All, Local and External (Extern in German; source Origin = FDPG). |
| 03 | `03_data_services_per_quarter.png` | Total service counts across all five service types per quarter (German label: Serviceleistungen). |
| 04 | `04_data_services_per_quarter_by_type.png` | Service counts per quarter, split into Feasibility, Delivery, Re-Ident, Onboarding and Separation (German labels: Serviceleistungen; Separation = Eigener Datenbereich). |
| 05 | `05_unique_people_per_quarter_all.png` | Unique PIs, team members and their union per quarter for projects with `Total Requests > 0`. |
| 06 | `06_unique_people_per_quarter_completed.png` | Unique PIs, team members and their union per quarter for completed projects, regardless of request count. |
| 07 | `07_project_status_per_quarter.png` | Current project status: Completed, Stale and Ongoing require `Total Requests > 0`; Ghost (Awaiting request; German label: Input ausstehend) includes projects regardless of request count. Stale means last activity more than three calendar months ago, excluding Completed and Ghost; Ongoing covers other known statuses not classified as Stale. |
| 08 | `08_completed_project_duration_per_quarter.png` | Boxplots of elapsed days from First Received to Last Activity for completed projects with requests; median labels and sample sizes, no individual points, display capped at 730 days. |
| 09 | `09_overview_summary.png` | Compact table without surrounding legends: totals and explicitly labeled quarterly averages overall, through 2025 and for 2026, plus trends; duration averages per project. |
| 10 | `10_unique_email_domains.png` | Overall percentage distribution of globally unique PI and team email addresses: @charite.de, @bih-charite.de and Other. Includes all projects, regardless of status, requests or registration date. |

Project counts use distinct project acronyms within each quarter. People counts
deduplicate email addresses within each quarter and are not cumulative.
Service counts sum the supplied rows without deduplication.

Figures 07 and 08 use the last loaded record per project acronym. Figure 07
assesses staleness relative to today's date; missing or inconsistent activity
dates for other known statuses with requests are counted as Ongoing with a warning.
The Ghost category also includes projects without requests. Figure 09 uses the
same status counts and service labels.
Figure 08 uses Last Activity as a proxy for completion, excludes invalid durations,
and retains all valid durations in its statistics despite the display limit.
Recent registration cohorts may be biased toward shorter durations.

Figure 09 aligns count metrics to the observed registration-quarter span, includes
zero quarters, and averages duration per completed project (sum in project-days).
The table labels quarterly averages in the column headers and identifies the
duration row's per-project average separately.
People totals sum quarterly distinct counts, not period-wide unique individuals.
The trend compares 2026 with the period through 2025; incomplete recent quarters
are not annualized. Color indicates a directional preference, not proven quality
improvement; Ongoing is neutral. Missing periods or averages are shown as unavailable.
The qualitative word cloud (00) is excluded from numerical summary.

Figure 10 counts each email address once across both roles and all projects,
case-insensitively. Domains are matched exactly; all other domains are grouped
as Other (Andere in German). Percentages use the total unique email count as
the denominator and are undefined when no valid addresses are available. The
figure is a separate overall distribution, not part of the quarterly overview (09).

### PowerPoint report

After generating visualizations 00–10, the script writes `report.pptx` to the
same output directory. It uses the repository's `template.pptx` without modifying
that file. The template must contain one example slide with a title placeholder
and a rectangle labeled `Image`. All PNGs are rendered at that rectangle's
aspect ratio and 300 DPI. Each generated figure gets one slide, in numerical
order, with its original chart title in the template title placeholder and a
title-free image at exactly the example rectangle's position and dimensions.
The existing master/layout, footer and slide numbering are retained. The
standalone PNGs retain their chart titles. If visualization 00 is skipped, the
report includes only successfully generated figures, never stale output files.

### Report language and readability

Set the global `Lan` flag in `usage-analysis.py` to `"DE"` (default) or
`"EN"` to localize generated chart titles, slide titles, axes, legends, summary
labels, notes, date and number formatting. Input column names and calculation
rules remain unchanged. Extracted medical topics retain their source language;
template artwork and fixed branding are retained. Chart font sizes are adapted
to the template image rectangle and the density of grouped charts.

### Maintaining visualizations

Whenever a visualization is added, removed or changed, update its README entry
in the same change. Keep the output filenames, descriptions, filters and
calculation rules consistent with the code. Keep individual visualizations
PNG-only and include them in the final PowerPoint report.

## Updating dependencies

After pulling changes, rerun `python -m pip install -r requirements.txt`
using the same Python environment that runs the script.

The requirements file specifies compatible version ranges rather than an exact
lockfile of all transitive dependencies.

## Data protection

Keep source Excel exports and any sensitive output files local. They may
contain personal data and confidential research information. Do not commit
them to the repository.
