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

To include request-level and linked project/service analyses, supply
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

The output directory contains up to twenty-three PNG graphics (300 DPI) and a
PowerPoint presentation named `report.pptx`.

| No. | Visualization | Time anchor | Description |
| --- | --- | --- | --- |
| 00 | `00_medical_topic_wordcloud.png` | Overall | Medical research topics; no quarterly time anchor. |
| 01 | `01_registered_projects_per_quarter.png` | Project · Registered | Distinct project registrations by quarter. |
| 02 | `02_active_projects_per_quarter.png` | Project · Active interval | Distinct projects active at any time during the quarter. |
| 03 | `03_projects_with_service_per_quarter.png` | Service · Created | Distinct registered projects with at least one service request created during the quarter. |
| 04 | `04_registered_projects_per_quarter_by_origin.png` | Project · Registered | Project registrations by origin (All, Local, External). |
| 05 | `05_unique_people_per_quarter_all.png` | Project · Registered | Unique PIs, team members and combined participants in projects with at least one request. |
| 06 | `06_unique_people_per_quarter_completed.png` | Project · Last Activity | Unique participants in completed projects, regardless of request count. |
| 07 | `07_project_status_per_quarter.png` | Project · Registered | Current project status by registration cohort. |
| 08 | `08_project_problems_per_quarter.png` | Project · Registered | Completed projects that faded away or were aborted with outstanding service requests. |
| 09 | `09_completed_project_duration_per_quarter.png` | Project · Last Activity | Completed-project duration distributions in days. |
| 10 | `10_time_to_first_service_per_quarter.png` | Project · Registered | Time from project registration to the first completed service. |
| 11 | `11_data_services_per_quarter.png` | Project · Registered | Total service activities from project-level counts. |
| 12 | `12_data_services_per_quarter_by_type.png` | Project · Registered | Service activities by type from project-level counts. |
| 13 | `13_data_services_per_quarter_by_type_combined.png` | Project · Registered | Same counts, with Delivery and Re-Ident combined. |
| 14 | `14_service_requests_per_quarter_by_type.png` | Service · Created | Individual service requests by type and creation quarter. |
| 15 | `15_service_requests_per_quarter_by_type_combined.png` | Service · Created | Same creation-based counts, with Delivery and Re-Ident combined. |
| 16 | `16_completed_service_requests_per_quarter_by_type.png` | Service · Closed | Closed service requests by type and closure quarter. |
| 17 | `17_completed_service_requests_per_quarter_by_type_combined.png` | Service · Closed | Same closure-based counts, with Delivery and Re-Ident combined. |
| 18 | `18_service_request_status_per_quarter.png` | Service · Created | Current service request status by creation cohort. |
| 19 | `19_completed_service_duration_per_quarter.png` | Service · Closed | Completed service duration distributions from Created to Closed. |
| 20 | `20_unique_email_domains.png` | Overall | Percentage of unique participant email addresses by domain. |
| 21 | `21_overview_summary.png` | Project and Service | Usage trends: 2026 compared with all observed quarters through 2025. |
| 22 | `22_overview_summary_2025.png` | Project and Service | Usage trends: 2026 compared only with observed quarters in 2025. |

### Configuring the medical word cloud (00)

Edit `TOPIC_EXCLUDED_TERMS` in `usage-analysis.py` to omit additional generic
or methodological terms. The list supports individual words and complete
phrases, matches normalized terms and their linguistic variants without
regard to capitalization, and filters them before ranking. A term is not
excluded merely because it contains an excluded word as a substring.

### Interpreting the results

**Time anchors.** Quarterly chart and slide titles identify only the source
of the time axis (Project or Service). The x-axis specifies the actual
quarter. Active projects use the intersection of each project's lifetime with
calendar quarters. Projects with service use the service creation quarter.
Other general or mixed-status project analyses use `Registered`; general
or mixed-status service analyses use `Created`. Analyses restricted to
completed projects or services use the completion quarter: `Last Activity`
for completed projects (the project export has no dedicated completion date)
and `Closed` for completed service requests. The word cloud and email-domain
distribution do not use a quarterly time anchor.

**Projects (01–09).** Project and participant counts are deduplicated within
the applicable quarter; participant identities are based on email addresses.
Figure 06 uses the completion quarter of completed projects; missing
completion dates are excluded. Completed, Stale and Ongoing project statuses require at least
one request. Projects awaiting input are included regardless of request
count. Stale projects are neither completed nor awaiting input and have had
no activity for more than three calendar months as of the analysis date.
Other known statuses with requests are classified as Ongoing if not Stale,
including cases with missing or inconsistent activity dates. Project duration
uses First Received to Last Activity as a proxy for completion and includes
only completed projects with requests and valid dates, grouped by the
quarter of Last Activity. Figures 07–09 use the last loaded record per
project acronym.

**Active projects and projects with service (02–03).** Both charts cover
calendar quarters from the first valid project registration through the
analysis date, including quarters with zero counts. Active projects are
counted from their registration quarter through their completion quarter
(inclusive), or through the current quarter if not completed. Last Activity
is the completion proxy for Completed projects; records with unknown status
or missing or inconsistent completion dates are excluded with a warning.
Each project is counted once per quarter using its last loaded snapshot.

Projects with service are counted once per quarter if at least one linked
service request was created in that quarter and the project's registration
quarter is no later than that quarter. All request statuses and service types
are included; multiple requests in one quarter count as one project.
Unmatched requests, invalid dates and future dates are excluded. Figure 03
requires the service export. Both metrics can count the same project in
several quarters; their overview totals therefore represent project-quarter
counts, not distinct projects across the entire period.

**Project problems (08).** Only projects with status Completed are included.
A project is classified as Aborted (Abgebrochen) if its Open Requests
count is positive or at least one linked service request is Open. It is
classified as Faded away (Im Sande verlaufen) if Total Requests is zero
and no linked service request exists. The categories are mutually exclusive;
Aborted takes precedence. Missing request counts are not treated as zero.
If the service export is unavailable, the project export's counters are
used alone. Each project is counted once in its registration quarter.

**Time to first service (10).** The earliest valid completed service closure
is compared with the registration date of its linked project. Each eligible
project contributes one observation, regardless of the number of completed
requests. Projects without a valid completed service are excluded.

**Service counts (11–17).** Figures 11–13 sum service counts in project-export
rows, grouped by registration quarter. Figures 14–17 count individual service
requests by creation or closure quarter. Separate-type and combined-type
variants are presented together: Delivery and Re-Ident are summed into
Data and Pseudonym Delivery (Daten- und Pseudonymbereitstellung). Other
categories and overall counts are unchanged. The combined category is an
alternative grouping, not an additional service. Blank types are Unspecified
and unrecognized types are Other service. Closure-based counts include only
explicitly Closed requests with valid closure dates, even if Created is missing.

**Service status and duration (18–19).** Requests are linked to projects using
case-insensitive acronyms. Multiple requests per project count separately.
Repeated nonempty request links use the last loaded record; supply overlapping
exports oldest first. Requests without links are retained individually;
unmatched requests remain in request-level analyses with a warning.
Creation-based figures exclude invalid creation dates. Explicit Open/Closed
status takes precedence, with a valid closure date used to identify completion
if the status is unknown. Open requests created more than three calendar
months ago are Stale; newer open requests are Ongoing. Creation age is a
proxy because the export has no last-activity date. Indeterminate statuses
are excluded with a warning. Service duration is measured from Created to
Closed, grouped by closure quarter, excluding missing or reversed dates.

**Duration charts (09, 10, 19).** Boxplots show medians and sample sizes;
the display is limited to 730 days without truncating the underlying
statistics. Recent completed cohorts may favor shorter durations.

**Email domains (20).** All PI and team email addresses are combined and
deduplicated across all projects, regardless of status, request count or
registration date. Domains are matched exactly, ignoring case. Percentages
use all unique valid addresses as the denominator.

**Usage trends (21–22).** Both final overviews summarize all quarterly metrics,
including active projects, projects with service and project problems,
in two panels, separating project and service time anchors. General metrics
use registration or creation quarters; completion-only metrics use their
own observed completion-quarter ranges. Totals and quarterly averages (including zero
quarters) are shown overall, for the selected comparison period and for 2026.
Figure 21 uses all observed quarters through 2025; figure 22 uses only
observed quarters in 2025. The comparison period controls both the baseline
sum and average as well as the trend; overall totals are identical.
Duration averages
are per completed project or service, not per quarter; their totals are
project-days or service-days. The combined Delivery/Re-Ident line is an
alternative to the two separate rows and must not be added to them again.
Unchanged service categories are shown once per time anchor rather than
repeated for both variants. Trends compare 2026 averages against the chosen
baseline; colors indicate direction, not demonstrated quality changes.
The overall-only word cloud and email distribution are shown separately.

## PowerPoint report

The supplied `template.pptx` determines the report design. Each generated
graphic is placed on its own slide with the corresponding title, using the
position and dimensions of the rectangle labeled `Image` on the example slide.
The original template remains unchanged.
Slide titles use concise wording and automatically shrink to fit on one line
within the title placeholder, while retaining the template's styling.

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
