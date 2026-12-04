# Usage analysis

Analyze project and service-request Excel exports and generate a PowerPoint report on research
activity, service usage, project participants, project status and medical
research topics.

The analysis runs locally. Results are saved as individual PNG graphics and
combined into a presentation using the supplied PowerPoint template.

## Installation

Python 3.11 or 3.12 is recommended. In the repository directory, create a
virtual environment and install the dependencies.

**Windows (PowerShell)**

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

**Linux / macOS**

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

If you already have a Python environment, run:

```bash
python -m pip install -r requirements.txt
```

The medical topic analysis uses the German spaCy language model included in the
requirements and two models downloaded from Hugging Face on first use:

- [HUMADEX/german_medical_ner](https://huggingface.co/HUMADEX/german_medical_ner)
- [paraphrase-multilingual-MiniLM-L12-v2](https://huggingface.co/sentence-transformers/paraphrase-multilingual-MiniLM-L12-v2)

The models are cached locally. No GPU or API key is required. Allow sufficient
disk space for the dependencies and models.

## Running the analysis

To analyze a project export:

```bash
python usage-analysis.py projects.xlsx --output-dir output
```

To include the individual service requests and generate figures 11–15, supply
the service export separately:

```bash
python usage-analysis.py projects.xlsx --service-files data_enablement_service_report_2026-12-03.xlsx --output-dir output
```

Multiple Excel exports can be combined in one analysis:

```bash
python usage-analysis.py projects_1.xlsx projects_2.xlsx --service-files services_1.xlsx services_2.xlsx --output-dir output
```

When using the virtual environment above, replace `python` with
`.\.venv\Scripts\python.exe` on Windows or `.venv/bin/python` on Linux/macOS.

The script reads the first worksheet of each Excel file. Without command-line
arguments, it uses the machine-specific paths configured in
`DEFAULT_INPUT_FILE`, `DEFAULT_SERVICE_INPUT_FILE` and `DEFAULT_OUTPUT_DIR` in
`usage-analysis.py`. If no service export is supplied and the default service
file is missing, the report contains only the project-based figures.

The service export must have the columns `Project Acronym`, `Service`,
`Request Status`, `Created`, `Closed` and `Service Request Link`.

### Language

The report is generated in German by default. Change the following setting in
`usage-analysis.py` to generate an English report instead:

```python
Lan = "DE"  # DE or EN
```

This changes titles, labels and number formatting without affecting the
underlying calculations. Medical topic terms retain their original language.

## Results

The output directory contains up to sixteen PNG graphics (300 DPI) and a
PowerPoint presentation named `report.pptx`.

| No. | Visualization | Description |
| --- | --- | --- |
| 00 | `00_medical_topic_wordcloud.png` | Medical research topics extracted from project titles and descriptions, excluding configured generic terms. |
| 01 | `01_registered_projects_per_quarter.png` | Number of distinct registered projects per quarter. |
| 02 | `02_registered_projects_per_quarter_by_origin.png` | Registered projects by origin: All, Local and External (FDPG). |
| 03 | `03_data_services_per_quarter.png` | Total number of service activities per quarter. |
| 04 | `04_data_services_per_quarter_by_type.png` | Service activities by type: Feasibility, Delivery, Re-Ident, Onboarding and Separation (Eigener Datenbereich). |
| 05 | `05_unique_people_per_quarter_all.png` | Unique principal investigators, team members and combined participants in projects with at least one request. |
| 06 | `06_unique_people_per_quarter_completed.png` | Unique participants in completed projects, regardless of request count. |
| 07 | `07_project_status_per_quarter.png` | Project status: Completed, Ghost (Input ausstehend), Stale and Ongoing. |
| 08 | `08_completed_project_duration_per_quarter.png` | Distribution of completed-project durations in days, with median values and sample sizes. |
| 09 | `09_overview_summary.png` | Totals, averages and trends overall, through 2025 and for 2026. |
| 10 | `10_unique_email_domains.png` | Percentage of unique participant email addresses belonging to @charite.de, @bih-charite.de or other domains. |
| 11 | `11_service_requests_per_quarter_by_type.png` | Individual service requests by type and creation quarter, including unassigned and other types when present. |
| 12 | `12_completed_service_duration_per_quarter.png` | Duration from Created to Closed for completed service requests, by creation quarter. |
| 13 | `13_service_request_status_per_quarter.png` | Completed, Stale and Ongoing service requests by creation quarter. |
| 14 | `14_time_to_first_service_per_quarter.png` | Days from project registration to the earliest completed service closure, by project registration quarter. |
| 15 | `15_completed_service_requests_per_quarter_by_type.png` | Closed service requests by type and actual closure quarter. |

### Configuring the medical word cloud (00)

Edit `TOPIC_EXCLUDED_TERMS` in `usage-analysis.py` to omit additional generic
or methodological terms. The list supports individual words and complete
phrases, matches normalized terms and their linguistic variants without
regard to capitalization, and filters them before ranking. A term is not
excluded merely because it contains an excluded word as a substring.

### Interpreting the results

**Time periods and counts.** Figures 01–09 group quarterly data by project registration date,
while figures 11–13 use the creation date of each service request. Figure 14 uses
project registration quarters. Figure 15 groups by the closure date of each
completed service request. Project and participant counts
are deduplicated within each quarter. Participant counts use email addresses;
the same person may appear in multiple quarters. Service counts are summed
across the supplied rows without deduplication.

**Project status (07).** Completed, Stale and Ongoing include only projects with
at least one request. Projects awaiting input are counted regardless of request
count. Stale projects are neither completed nor awaiting input and have had no
activity for more than three calendar months as of the day the analysis is run.
Other known statuses with requests are classified as Ongoing if they are not
Stale, including cases with missing or inconsistent activity dates.

**Project duration (08).** Duration is measured from the first request
(`First Received`) to the last recorded activity (`Last Activity`), which is
used as an approximation of completion. Only completed projects with requests
and valid durations are included. The chart is limited to 730 days for
readability, but longer durations remain in the statistics. For figures 07 and
08, the last loaded record for each project acronym is used; supply overlapping
exports oldest first.

**Usage trends (09).** Count averages are calculated per quarter, including
quarters with zero counts. Duration averages are calculated per completed
project, and duration totals are expressed in project-days. The trend compares
2026 averages with averages through 2025. Colors indicate a favorable or
unfavorable direction, not a demonstrated change in quality. Recent quarters
may be incomplete, and recent completed-project cohorts may favor shorter
durations.

**Email domains (10).** All PI and team email addresses are combined and
deduplicated across all projects, regardless of status, request count or
registration date. Domains are matched exactly, ignoring case. Percentages
are based on the total number of unique valid email addresses.

**Individual service requests (11–13).** Each request is linked to its project
using the project acronym, ignoring case. Multiple requests per project are
counted separately. Repeated nonempty request links use the last loaded record;
supply overlapping exports oldest first. Requests without a link are retained
individually, and requests without a matching project are retained with a warning.
Rows with invalid creation dates are excluded from figures 11–14. Blank service types appear as
Unspecified; unrecognized types appear as Other service.

For service durations, the elapsed time is measured in calendar days from
Created to Closed, using the same boxplot display and 730-day limit as figure 08.
Missing or reversed dates are excluded from duration calculations. The explicit
Open/Closed request status takes precedence; a valid closure date identifies a
completed request if the status is unknown. Open requests created more than
three calendar months ago are Stale; newer open requests are Ongoing. As the
service export has no last-activity date, age since creation is used instead.
Requests with indeterminate status are excluded from figure 13 with a warning.
The new request-level metrics are kept separate from the registration-based
usage trends in figure 09.

**Time to first service (14).** For each project with at least one valid
completed service request, the earliest valid closure date is compared with
the project's registration date. Each project contributes one duration,
regardless of how many services were completed. Requests without a linked
registration date or with missing or reversed dates are excluded. Results
use the same boxplots, median labels, sample sizes and 730-day display limit
as figure 12. Projects need not themselves be completed; projects without
a valid completed request do not contribute a duration.

**Completed services by type (15).** Only requests with `Request Status = Closed`
and a valid `Closed` date are counted. The closure date determines the calendar
quarter, irrespective of creation or project registration date. Multiple closed
requests for the same project are counted separately, and missing creation dates
do not disqualify an otherwise valid closed request. Open requests are excluded.

## PowerPoint report

The supplied `template.pptx` determines the report design. Each generated
graphic is placed on its own slide with the corresponding title, using the
position and dimensions of the rectangle labeled `Image` on the example slide.
The original template remains unchanged.

To customize the report, adapt the template's slide design and image rectangle.
The template must contain one example slide with a title placeholder and an
image rectangle labeled `Image`.

If no medical topic graphic can be generated, the presentation contains the
remaining graphics.

## Data protection

All project-data processing, statistical analysis, medical topic extraction,
chart rendering and PowerPoint generation take place locally. No external AI
inference service is used. Internet access is needed to install dependencies
and download the models; the model libraries may also contact Hugging Face
when checking cached files. The script does not enforce offline mode.

Project exports and generated reports may contain personal or confidential
research information. Store them securely and do not commit them to the
repository.

## Updating

After updating the repository, refresh the dependencies in the Python
environment used to run the analysis:

```bash
python -m pip install -r requirements.txt
```
