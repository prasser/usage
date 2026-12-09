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

The output directory contains up to twenty-five PNG graphics (300 DPI) and a
PowerPoint presentation named `report.pptx` with up to 26 slides: ten main
slides, a title-only Backup divider, and fifteen backup slides.
When a service export is loaded, `unlinkable-requests.txt` lists the original
project acronyms of all unmatched service requests, one line per request.
Repeated acronyms are retained to match the warning count; missing acronyms
are marked `<missing acronym>`. The UTF-8 file is overwritten on every run
with a service export and is empty when all requests are linked.

### Main section

| No. | Visualization | Time anchor | Description |
| --- | --- | --- | --- |
| 00 | `00_medical_topic_wordcloud.png` | Overall | Medical research topics; no quarterly time anchor. |
| 01 | `01_registered_projects_per_quarter_by_origin.png` | Project · Registered | Project registrations by origin (All, Local, External). |
| 02 | `02_unique_people_per_quarter_completed.png` | Project · Last Activity | Unique participants in completed projects, regardless of request count. |
| 03 | `03_active_projects_per_quarter.png` | Project · Active interval | Distinct projects active at any time during the quarter. |
| 04 | `04_cumulative_unique_people_per_quarter.png` | Project · Registered | Cumulative unique participants across all projects, regardless of status or request count. |
| 05 | `05_projects_with_service_per_quarter.png` | Service · Created | Distinct registered projects with at least one service request created during the quarter. |
| 06 | `06_service_requests_per_quarter_by_type_combined.png` | Service · Created | Combined service counts, with primary presentation labels. |
| 07 | `07_completed_service_duration_per_quarter.png` | Service · Closed | Completed service duration distributions from Created to Closed. |
| 08 | `08_unique_email_domains.png` | Overall | Unique email-domain shares; the remaining domains are labeled DHZC. |
| 09 | `09_primary_overview.png` | Project and Service | Main indicators compared overall, through 2025, in 2025 and in 2026. |

### Backup section

| No. | Visualization | Time anchor | Description |
| --- | --- | --- | --- |
| 10 | `10_registered_projects_per_quarter.png` | Project · Registered | Distinct project registrations by quarter. |
| 11 | `11_unique_people_per_quarter_all.png` | Project · Registered | Unique PIs, team members and combined participants in projects with at least one request. |
| 12 | `12_project_status_per_quarter.png` | Project · Registered | Current project status by registration cohort. |
| 13 | `13_project_problems_per_quarter.png` | Project · Registered | Completed projects that faded away or were aborted with outstanding service requests. |
| 14 | `14_completed_project_duration_per_quarter.png` | Project · Last Activity | Completed-project duration distributions in days. |
| 15 | `15_time_to_first_service_per_quarter.png` | Project · Registered | Time from project registration to the first completed service. |
| 16 | `16_data_services_per_quarter.png` | Project · Registered | Total service activities from project-level counts. |
| 17 | `17_data_services_per_quarter_by_type.png` | Project · Registered | Service activities by type from project-level counts. |
| 18 | `18_data_services_per_quarter_by_type_combined.png` | Project · Registered | Same counts, with Delivery and Re-Ident combined. |
| 19 | `19_service_requests_per_quarter_by_type.png` | Service · Created | Individual service requests by type and creation quarter. |
| 20 | `20_completed_service_requests_per_quarter_by_type.png` | Service · Closed | Closed service requests by type and closure quarter. |
| 21 | `21_completed_service_requests_per_quarter_by_type_combined.png` | Service · Closed | Same closure-based counts, with Delivery and Re-Ident combined. |
| 22 | `22_service_request_status_per_quarter.png` | Service · Created | Current service request status by creation cohort. |
| 23 | `23_overview_summary.png` | Project and Service | Usage trends: 2026 compared with all observed quarters through 2025. |
| 24 | `24_overview_summary_2025.png` | Project and Service | Usage trends: 2026 compared only with observed quarters in 2025. |

### Configuring the medical word cloud (00)

Edit `TOPIC_EXCLUDED_TERMS` in `usage-analysis.py` to omit additional generic
or methodological terms. The list supports individual words and complete
phrases, matches normalized terms and their linguistic variants without
regard to capitalization, and filters them before ranking. A term is not
excluded merely because it contains an excluded word as a substring.

### Interpreting the results

**Time anchors.** The main section uses concise presentation titles;
backup titles identify the source of the time axis (Project or Service).
The x-axis specifies the actual quarter. Active projects use the intersection of each project's lifetime with
calendar quarters. Projects with service use the service creation quarter.
Other general or mixed-status project analyses use `Registered`; general
or mixed-status service analyses use `Created`. Analyses restricted to
completed projects or services use the completion quarter: `Last Activity`
for completed projects (the project export has no dedicated completion date)
and `Closed` for completed service requests. The word cloud and email-domain
distribution do not use a quarterly time anchor.

**Projects and participants (01–05, 10–14).** Project and participant counts are deduplicated within
the applicable quarter; participant identities are based on email addresses.
Figure 02 uses the completion quarter of completed projects; missing
completion dates are excluded. Completed, Stale and Ongoing project statuses require at least
one request. Projects awaiting input are included regardless of request
count. Stale projects are neither completed nor awaiting input and have had
no activity for more than three calendar months as of the analysis date.
Other known statuses with requests are classified as Ongoing if not Stale,
including cases with missing or inconsistent activity dates. Project duration
uses First Received to Last Activity as a proxy for completion and includes
only completed projects with requests and valid dates, grouped by the
quarter of Last Activity. Figures 12–14 use the last loaded record per
project acronym.

**Active projects and projects with service (03, 05).** Both charts cover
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
Unmatched requests, invalid dates and future dates are excluded. Figure 05
requires the service export. Both metrics can count the same project in
several quarters; their overview totals therefore represent project-quarter
counts, not distinct projects across the entire period.

**Project problems (13).** Only projects with status Completed are included.
A project is classified as Aborted (Abgebrochen) if its Open Requests
count is positive or at least one linked service request is Open. It is
classified as Faded away (Im Sande verlaufen) if Total Requests is zero
and no linked service request exists. The categories are mutually exclusive;
Aborted takes precedence. Missing request counts are not treated as zero.
If the service export is unavailable, the project export's counters are
used alone. Each project is counted once in its registration quarter.

**Time to first service (15).** The earliest valid completed service closure
is compared with the registration date of its linked project. Each eligible
project contributes one observation, regardless of the number of completed
requests. Projects without a valid completed service are excluded.

**Service counts (06, 16–21).** Figures 16–18 sum service counts in project-export
rows, grouped by registration quarter. Figures 06 and 19–21 count individual service
requests by creation or closure quarter. Separate-type and combined-type
variants are presented together: Delivery and Re-Ident are summed into
Data and Pseudonym Delivery (Daten- und Pseudonymbereitstellung). Other
categories and overall counts are unchanged. The combined category is an
alternative grouping, not an additional service. The main slide uses the shorter
labels Datenbereitstellung and Machbarkeitsprüfung (Data Delivery and
Feasibility Assessment); the underlying service categories are unchanged.
Blank types are Unspecified
and unrecognized types are Other service. Closure-based counts include only
explicitly Closed requests with valid closure dates, even if Created is missing.

**Service status and duration (07, 22).** Requests are linked to projects using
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

**Duration charts (07, 14, 15).** Boxplots show medians and sample sizes.
The service duration chart (07) has a 365-day display limit and a legend
explaining the median (line and numeric label), the interquartile box
(25th to 75th percentile) and whiskers (extending to the most extreme
observations within 1.5 interquartile ranges of the box). Outliers are not
drawn. The two project-related duration charts retain the 730-day limit.
These limits affect only the visible range, not the underlying statistics.
Recent completed cohorts may favor shorter durations.

**Email domains (08).** All PI and team email addresses are combined and
deduplicated across all projects, regardless of status, request count or
registration date. Domains are matched exactly, ignoring case. Percentages
use all unique valid addresses as the denominator. The label DHZC represents
all remaining domains, not a separately verified DHZC domain classification.

**Cumulative users (04).** This figure includes every project, regardless
of status, origin or service-request count, matching the population of
the email-domain analysis (08). The time anchor is project registration,
not completion. Each quarter carries forward the actual sets of distinct
email addresses from all earlier registration quarters, including quarters
with no new registrations. PI and team sets are combined by union, not
addition; a person is counted only once in the combined series.
The final combined count matches the email-domain total when every
participant appears in at least one project with a valid registration
date. Participants who appear only in undated projects remain in the
email-domain total but cannot be placed on the cumulative timeline; a
warning reports any resulting difference. The quarterly completed-project
user analysis (02) is unchanged.

**Main usage trends (09).** Selected numerical indicators from the main section
are compared in separate overall and period columns (through 2025, 2025,
2026), followed by three quarterly-average columns for those periods and
a final relative change of the 2026 quarterly average compared with 2025.
For counts, the total columns sum the quarterly counts, including
person-quarters or project-quarters where a person or project can occur in
multiple quarters; they are not period-wide distinct-person/project counts.
Active projects are omitted from this overview to avoid misleading summed
stocks; their dedicated quarterly chart and detailed backup metrics remain.
Every row uses a category · variable label. Calculation notes are documented
here rather than displayed below the table.
Only the cumulative unique-user series appears in the main overview,
under the Users (Nutzende) labels; its totals are period-end stocks and
its quarterly columns are average quarterly stocks. The noncumulative
completed-project user chart remains unchanged. Total service counts
and services per quarter occupy separate rows: the first shows the
period totals, the second shows the overall quarterly mean, the three
period-specific quarterly means and their 2026-versus-2025 trend.
The quarterly service rate counts individual requests directly by Created
quarter, irrespective of type or status, including zero quarters within
the observed service timeline. The CohortFinder annotations (+ >150
users and + >1000 feasibility assessments) are display-only labels
supplied separately; these figures are not added to the calculated values. Service duration uses the mean
per completed service for the period, and the equally weighted average of
quarterly mean durations for the quarterly columns. Email shares use
distinct addresses globally or within projects registered in the specified
period; quarterly means average the shares of individual registration
quarters. Quarters without a valid duration or email-share denominator are
excluded from those averages. Trends are relative percentage changes,
computed before rounding. A zero baseline with a positive current value
is marked new; missing or unavailable comparisons are shown as a dash.
The final trend column uses up/down arrows to show the direction of change.
Increasing usage counts are green and decreasing counts are red; for service
duration, shorter times are green and longer times red. Email-domain shares,
unchanged values and unavailable comparisons are neutral gray. Colors indicate
an assumed favorable or unfavorable direction, not demonstrated quality.
The word cloud has no numerical indicator and is not included in this table.

**Backup usage trends (23–24).** Both detailed overviews summarize all previously reported quarterly metrics,
including active projects, projects with service and project problems,
in two panels, separating project and service time anchors. General metrics
use registration or creation quarters; completion-only metrics use their
own observed completion-quarter ranges. Totals and quarterly averages (including zero
quarters) are shown overall, for the selected comparison period and for 2026.
Figure 23 uses all observed quarters through 2025; figure 24 uses only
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
The original template remains unchanged. The ten main charts appear in the
specified presentation order, followed by a centered Backup title slide
and the remaining charts. The divider has no standalone PNG. PNG filenames
are numbered in report order, excluding the divider.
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
