# Usage analysis

Generate PNG visualizations from project Excel exports, including registered
projects, data services, unique people and medical research topics.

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

## Outputs

| No. | File | Description |
| --- | --- | --- |
| 00 | `00_medical_topic_wordcloud.png` | Medical topics extracted from titles and descriptions |
| 00 | `00_medical_topic_wordcloud.csv` | Aggregated topic frequencies and weights |
| 01 | `01_registered_projects_per_quarter.png` | Distinct projects per registration quarter |
| 02 | `02_registered_projects_per_quarter_by_origin.png` | Projects by origin |
| 03 | `03_data_services_per_quarter.png` | Total data services |
| 04 | `04_data_services_per_quarter_by_type.png` | Data services by type |
| 05 | `05_unique_people_per_quarter_all.png` | Unique people in projects with at least one request |
| 06 | `06_unique_people_per_quarter_completed.png` | Unique people in completed projects |
| 07 | `07_project_status_per_quarter.png` | Completed, Ghost, Stale and Ongoing projects with requests |
| 07 | `07_project_status_per_quarter.csv` | Quarterly lifecycle counts |
| 08 | `08_completed_project_duration_per_quarter.png` | Duration distributions for completed projects |
| 08 | `08_completed_project_duration_per_quarter.csv` | Quarterly duration summary statistics |

Quarterly analyses use the project registration date (`Registered`), not the
date of service delivery or project completion.

### Lifecycle analysis (07–08)

Both visualizations include projects with `Total Requests > 0`. Visualization 07
counts current status by registration cohort: Completed, Ghost (`Awaiting request`)
Stale (last activity strictly more than three calendar months before the reference
date, excluding Completed and Ghost), and Ongoing (other known project statuses
not classified as Stale). Missing or inconsistent activity dates are counted as
Ongoing for these other known statuses, with a warning. `Open Requests` is used for consistency warnings; `Project Status`
is authoritative. These are snapshot classifications, not historical status counts.

The staleness reference date is always today's local calendar date at runtime.
The input filenames do not affect this reference date. The underlying project status
still reflects the supplied export snapshot.

Visualization 08 measures elapsed calendar days from `First Received` to `Last Activity`
for completed projects. Invalid or reversed dates are excluded. Boxplots show medians and interquartile ranges without individual observations;
sample sizes and numeric median labels are included. The visible y-axis is limited
to 730 days; the underlying statistics are not truncated.
Last Activity is a proxy for completion time, not an actual completion timestamp.
Recent registration cohorts may be biased toward shorter durations because unfinished
projects are excluded.

For both lifecycle analyses, duplicate project acronyms are resolved using the last
loaded row (supply overlapping exports oldest first).

## Updating dependencies

After pulling changes, rerun `python -m pip install -r requirements.txt`
using the same Python environment that runs the script.

The requirements file specifies compatible version ranges rather than an exact
lockfile of all transitive dependencies.

## Data protection

Keep source Excel exports and any sensitive output files local. They may
contain personal data and confidential research information. Do not commit
them to the repository.
