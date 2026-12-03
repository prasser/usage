"""Generate PNG visualizations from project Excel exports.

Usage:
    python project_visualizations.py projects.xlsx
    python project_visualizations.py projects_1.xlsx projects_2.xlsx --output-dir plots
"""

from __future__ import annotations

import argparse
import logging
import re
from pathlib import Path
from typing import Sequence

import matplotlib

# Use a non-interactive backend: charts can also be generated on a server.
matplotlib.use("Agg")

import matplotlib.pyplot as plt
import pandas as pd
from matplotlib.figure import Figure
from matplotlib.ticker import MaxNLocator


# -----------------------------------------------------------------------------
# Configuration
# -----------------------------------------------------------------------------

DEFAULT_INPUT_FILE = Path("C:\\Users\\prasserf\\git\\usage\\data_enablement_activity_report_2026-12-03.xlsx")
DEFAULT_OUTPUT_DIR = Path("C:\\Users\\prasserf\\git\\usage\\output")
FIGURE_DPI = 300

PROJECT_ID_COLUMN = "Project Acronym"
REGISTRATION_COLUMN = "Registered"

LOGGER = logging.getLogger(__name__)


# -----------------------------------------------------------------------------
# Data loading
# -----------------------------------------------------------------------------


def load_projects(file_paths: Sequence[Path]) -> pd.DataFrame:
    """Read and combine project exports from the first sheet of each workbook."""
    frames = []

    for file_path in file_paths:
        LOGGER.info("Reading %s", file_path)
        projects = pd.read_excel(file_path, sheet_name=0)
        projects.columns = projects.columns.str.strip()

        required_columns = {PROJECT_ID_COLUMN, REGISTRATION_COLUMN}
        missing_columns = required_columns.difference(projects.columns)
        if missing_columns:
            raise ValueError(
                f"{file_path}: missing columns: {', '.join(sorted(missing_columns))}"
            )

        # Keep all columns for future visualizations.
        frames.append(projects)

    if not frames:
        raise ValueError("No input files specified.")

    combined = pd.concat(frames, ignore_index=True)
    LOGGER.info("Loaded %d rows from %d file(s)", len(combined), len(frames))
    return combined


# -----------------------------------------------------------------------------
# Shared visualization utilities
# -----------------------------------------------------------------------------


def save_figure(fig: Figure, output_dir: Path, filename: str) -> Path:
    """Save a figure as a PNG and release its resources."""
    output_path = output_dir / filename

    try:
        output_dir.mkdir(parents=True, exist_ok=True)
        fig.tight_layout()
        fig.savefig(output_path, dpi=FIGURE_DPI, bbox_inches="tight")
    finally:
        plt.close(fig)

    LOGGER.info("Saved %s", output_path)
    return output_path


# -----------------------------------------------------------------------------
# 01 | Registered projects per quarter
# -----------------------------------------------------------------------------


def count_registered_projects_per_quarter(projects: pd.DataFrame) -> pd.Series:
    """Count distinct project acronyms within each calendar quarter."""
    data = projects[[PROJECT_ID_COLUMN, REGISTRATION_COLUMN]].copy()

    # Accept both native Excel dates and German date strings (DD.MM.YYYY).
    data[REGISTRATION_COLUMN] = pd.to_datetime(
        data[REGISTRATION_COLUMN],
        format="mixed",
        dayfirst=True,
        errors="coerce",
    )
    data[PROJECT_ID_COLUMN] = data[PROJECT_ID_COLUMN].astype("string").str.strip()

    valid_rows = (
        data[REGISTRATION_COLUMN].notna()
        & data[PROJECT_ID_COLUMN].notna()
        & data[PROJECT_ID_COLUMN].ne("")
    )
    skipped_rows = int((~valid_rows).sum())
    if skipped_rows:
        LOGGER.warning(
            "Skipping %d row(s) with missing project ID or invalid registration date",
            skipped_rows,
        )

    data = data.loc[valid_rows].copy()
    if data.empty:
        raise ValueError("No projects with a valid ID and registration date found.")

    data["Quarter"] = data[REGISTRATION_COLUMN].dt.to_period("Q")

    counts = data.groupby("Quarter")[PROJECT_ID_COLUMN].nunique().sort_index()

    # Include quarters without registrations between the first and last quarter.
    all_quarters = pd.period_range(counts.index.min(), counts.index.max(), freq="Q")
    counts = counts.reindex(all_quarters, fill_value=0)
    counts.index.name = "Quarter"
    counts.name = "Distinct Projects"
    return counts


def plot_registered_projects_per_quarter(
    projects: pd.DataFrame, output_dir: Path
) -> Path:
    """Create a bar chart of unique project registrations per quarter."""
    counts = count_registered_projects_per_quarter(projects)
    LOGGER.info("Distinct projects per quarter:\n%s", counts.to_string())

    labels = [f"{quarter.year} Q{quarter.quarter}" for quarter in counts.index]
    figure_width = max(8, min(24, 2.5 + 0.65 * len(counts)))
    fig, ax = plt.subplots(figsize=(figure_width, 5))

    bars = ax.bar(labels, counts.to_numpy(), width=0.72)
    ax.bar_label(bars, padding=3, fontsize=9)

    ax.set_title("Registered Projects per Quarter", loc="left", fontweight="bold")
    ax.set_xlabel("Registration quarter")
    ax.set_ylabel("Distinct projects")
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.set_ylim(0, max(1, counts.max() * 1.18))
    ax.set_axisbelow(True)
    ax.grid(axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.setp(ax.get_xticklabels(), rotation=45, ha="right")

    return save_figure(fig, output_dir, "01_registered_projects_per_quarter.png")


# -----------------------------------------------------------------------------
# 02 | Registered projects per quarter by origin
# -----------------------------------------------------------------------------


def count_registered_projects_per_quarter_by_origin(
    projects: pd.DataFrame,
) -> pd.DataFrame:
    """Count distinct project acronyms per quarter, overall and by origin."""
    if "Origin" not in projects.columns:
        raise ValueError("Missing column: Origin")

    data = projects[[PROJECT_ID_COLUMN, REGISTRATION_COLUMN, "Origin"]].copy()
    data[REGISTRATION_COLUMN] = pd.to_datetime(
        data[REGISTRATION_COLUMN], format="mixed", dayfirst=True, errors="coerce"
    )
    data[PROJECT_ID_COLUMN] = data[PROJECT_ID_COLUMN].astype("string").str.strip()
    data["Origin"] = data["Origin"].astype("string").str.strip().str.casefold()

    valid_rows = (
        data[REGISTRATION_COLUMN].notna()
        & data[PROJECT_ID_COLUMN].notna()
        & data[PROJECT_ID_COLUMN].ne("")
    )
    data = data.loc[valid_rows].copy()
    if data.empty:
        raise ValueError("No projects with a valid ID and registration date found.")

    data["Quarter"] = data[REGISTRATION_COLUMN].dt.to_period("Q")
    all_quarters = pd.period_range(
        data["Quarter"].min(), data["Quarter"].max(), freq="Q", name="Quarter"
    )
    counts = pd.DataFrame(index=all_quarters)

    for label, origin in (("All", None), ("Local", "local"), ("FDPG", "fdpg")):
        subset = data if origin is None else data.loc[data["Origin"].eq(origin)]
        counts[label] = (
            subset.groupby("Quarter")[PROJECT_ID_COLUMN]
            .nunique()
            .reindex(all_quarters, fill_value=0)
        )

    return counts


def plot_registered_projects_per_quarter_by_origin(
    projects: pd.DataFrame, output_dir: Path
) -> Path:
    """Create a grouped bar chart of project registrations by origin."""
    counts = count_registered_projects_per_quarter_by_origin(projects)
    LOGGER.info("Distinct projects per quarter by origin:\n%s", counts.to_string())

    labels = [f"{quarter.year} Q{quarter.quarter}" for quarter in counts.index]
    positions = list(range(len(labels)))
    figure_width = max(10, min(30, 2.5 + 1.05 * len(counts)))
    fig, ax = plt.subplots(figsize=(figure_width, 5))

    width = 0.25
    for index, group in enumerate(counts.columns):
        offset = (index - (len(counts.columns) - 1) / 2) * width
        values = counts[group].to_numpy()
        bars = ax.bar(
            [position + offset for position in positions],
            values,
            width=width,
            label=group,
        )
        ax.bar_label(
            bars,
            labels=[str(value) if value else "" for value in values],
            padding=3,
            fontsize=9,
        )

    ax.set_title("Registered Projects per Quarter by Origin", loc="left", fontweight="bold")
    ax.set_xlabel("Registration quarter")
    ax.set_ylabel("Distinct projects")
    ax.set_xticks(positions, labels)
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.set_ylim(0, max(1, counts.to_numpy().max() * 1.18))
    ax.set_axisbelow(True)
    ax.grid(axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper left", bbox_to_anchor=(1.01, 1), frameon=False)
    plt.setp(ax.get_xticklabels(), rotation=45, ha="right")

    return save_figure(fig, output_dir, "02_registered_projects_per_quarter_by_origin.png")


# -----------------------------------------------------------------------------
# 03 | Data services per registration quarter
# -----------------------------------------------------------------------------


def sum_data_services_per_quarter(projects: pd.DataFrame) -> pd.DataFrame:
    """Sum each data service for projects registered in each calendar quarter."""
    services = ("Feasibility", "Delivery", "Re-Ident", "Onboarding", "Separation")
    required = [REGISTRATION_COLUMN, *(f"Data Service : {service}" for service in services)]

    # Normalize whitespace in exported headers without changing the source data.
    columns = {" ".join(str(column).split()): column for column in projects.columns}
    missing = [column for column in required if column not in columns]
    if missing:
        raise ValueError(f"Missing columns: {', '.join(missing)}")

    data = projects[[columns[column] for column in required]].copy()
    data.columns = [REGISTRATION_COLUMN, *services]
    data[REGISTRATION_COLUMN] = pd.to_datetime(
        data[REGISTRATION_COLUMN], format="mixed", dayfirst=True, errors="coerce"
    )
    valid_dates = data[REGISTRATION_COLUMN].notna()
    if not valid_dates.all():
        LOGGER.warning("Skipping %d row(s) with invalid registration dates", (~valid_dates).sum())
    data = data.loc[valid_dates].copy()
    if data.empty:
        raise ValueError("No valid registration dates found.")

    for service in services:
        raw = data[service]
        numeric = pd.to_numeric(raw, errors="coerce")
        invalid = raw.notna() & raw.astype("string").str.strip().ne("") & numeric.isna()
        if invalid.any():
            LOGGER.warning("Treating %d non-numeric value(s) in %s as zero", invalid.sum(), service)
        data[service] = numeric.fillna(0)

    data["Quarter"] = data[REGISTRATION_COLUMN].dt.to_period("Q")
    counts = data.groupby("Quarter")[list(services)].sum().sort_index()
    all_quarters = pd.period_range(
        counts.index.min(), counts.index.max(), freq="Q", name="Quarter"
    )
    return counts.reindex(all_quarters, fill_value=0)


def plot_data_services_per_quarter(projects: pd.DataFrame, output_dir: Path) -> Path:
    """Plot the total number of data services per project registration quarter."""
    counts = sum_data_services_per_quarter(projects).sum(axis=1)
    LOGGER.info("Total data services per registration quarter:\n%s", counts.to_string())

    labels = [f"{quarter.year} Q{quarter.quarter}" for quarter in counts.index]
    figure_width = max(8, min(24, 2.5 + 0.65 * len(counts)))
    fig, ax = plt.subplots(figsize=(figure_width, 5))

    bars = ax.bar(labels, counts.to_numpy(), width=0.72)
    ax.bar_label(bars, padding=3, fontsize=9)

    ax.set_title("Data Services per Registration Quarter", loc="left", fontweight="bold")
    ax.set_xlabel("Registration quarter")
    ax.set_ylabel("Number of data services")
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.set_ylim(0, max(1, counts.max() * 1.18))
    ax.set_axisbelow(True)
    ax.grid(axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.setp(ax.get_xticklabels(), rotation=45, ha="right")

    return save_figure(fig, output_dir, "03_data_services_per_quarter.png")


# -----------------------------------------------------------------------------
# 04 | Data services per registration quarter by type
# -----------------------------------------------------------------------------


def plot_data_services_per_quarter_by_type(projects: pd.DataFrame, output_dir: Path) -> Path:
    """Plot service totals by project registration quarter as grouped bars."""
    counts = sum_data_services_per_quarter(projects)
    LOGGER.info("Data services per registration quarter by type:\n%s", counts.to_string())

    labels = [f"{quarter.year} Q{quarter.quarter}" for quarter in counts.index]
    positions = list(range(len(labels)))
    figure_width = max(12, min(36, 2.5 + 1.4 * len(counts)))
    fig, ax = plt.subplots(figsize=(figure_width, 5))

    width = 0.16
    for index, service in enumerate(counts.columns):
        offset = (index - (len(counts.columns) - 1) / 2) * width
        values = counts[service].to_numpy()
        bars = ax.bar(
            [position + offset for position in positions],
            values,
            width=width,
            label=service,
        )
        ax.bar_label(
            bars,
            labels=[f"{value:g}" if value else "" for value in values],
            padding=3,
            fontsize=8,
        )

    ax.set_title("Data Services per Registration Quarter by Type", loc="left", fontweight="bold")
    ax.set_xlabel("Registration quarter")
    ax.set_ylabel("Number of data services")
    ax.set_xticks(positions, labels)
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.set_ylim(0, max(1, counts.to_numpy().max() * 1.18))
    ax.set_axisbelow(True)
    ax.grid(axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper left", bbox_to_anchor=(1.01, 1), frameon=False)
    plt.setp(ax.get_xticklabels(), rotation=45, ha="right")

    return save_figure(fig, output_dir, "04_data_services_per_quarter_by_type.png")


# -----------------------------------------------------------------------------
# 05 + 06 | Unique people per registration quarter
# -----------------------------------------------------------------------------


def extract_email_addresses(value: object) -> set[str]:
    """Extract unique, case-insensitive addresses from a PI or team cell."""
    if pd.isna(value):
        return set()
    addresses = set()
    for entry in str(value).split("|"):
        # Prefer the address in angle brackets to the display name.
        bracketed = re.findall(r"<([^<>]+)>", entry)
        candidates = bracketed or [entry]
        for candidate in candidates:
            addresses.update(
                email.casefold()
                for email in re.findall(
                    r"[\w.!#$%&'*+/=?^{}~-]+@[\w.-]+\.[A-Za-z]{2,}", candidate
                )
            )
    return addresses


def count_unique_people_per_quarter(
    projects: pd.DataFrame, selection: pd.Series
) -> pd.DataFrame:
    """Count unique people within each registration quarter and selected cohort."""
    pi_column = "Principal Investigator"
    team_column = "Project Team"
    required = [REGISTRATION_COLUMN, pi_column, team_column]
    missing = [column for column in required if column not in projects.columns]
    if missing:
        raise ValueError(f"Missing columns: {', '.join(missing)}")

    data = projects[required].copy()
    data[REGISTRATION_COLUMN] = pd.to_datetime(
        data[REGISTRATION_COLUMN], format="mixed", dayfirst=True, errors="coerce"
    )
    data["Quarter"] = data[REGISTRATION_COLUMN].dt.to_period("Q")
    valid_dates = data["Quarter"].notna()
    if not valid_dates.all():
        LOGGER.warning("Skipping %d row(s) with invalid registration dates", (~valid_dates).sum())
    if not valid_dates.any():
        raise ValueError("No valid registration dates found.")

    # Use the same timeline for both cohorts, including quarters with no matches.
    all_quarters = pd.period_range(
        data["Quarter"].min(), data["Quarter"].max(), freq="Q", name="Quarter"
    )
    counts = pd.DataFrame(
        0, index=all_quarters, columns=["PIs", "Team Members", "PIs + Team Members"], dtype=int
    )
    selected = data.loc[valid_dates & selection.fillna(False)]

    for quarter, group in selected.groupby("Quarter"):
        pis = {email for cell in group[pi_column] for email in extract_email_addresses(cell)}
        team = {email for cell in group[team_column] for email in extract_email_addresses(cell)}
        counts.loc[quarter] = [len(pis), len(team), len(pis | team)]

    return counts


def plot_unique_people_per_quarter(
    counts: pd.DataFrame, output_dir: Path, cohort: str, filename: str
) -> Path:
    """Plot the three unique-person counts as grouped bars."""
    LOGGER.info("Unique people per registration quarter (%s):\n%s", cohort, counts.to_string())
    labels = [f"{quarter.year} Q{quarter.quarter}" for quarter in counts.index]
    positions = list(range(len(labels)))
    figure_width = max(10, min(30, 2.5 + 1.05 * len(counts)))
    fig, ax = plt.subplots(figsize=(figure_width, 5))

    width = 0.25
    for index, role in enumerate(counts.columns):
        offset = (index - (len(counts.columns) - 1) / 2) * width
        values = counts[role].to_numpy()
        bars = ax.bar(
            [position + offset for position in positions], values, width=width, label=role
        )
        ax.bar_label(
            bars, labels=[str(value) if value else "" for value in values], padding=3, fontsize=9
        )

    ax.set_title(f"Unique People per Registration Quarter ({cohort})", loc="left", fontweight="bold")
    ax.set_xlabel("Registration quarter")
    ax.set_ylabel("Distinct people")
    ax.set_xticks(positions, labels)
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.set_ylim(0, max(1, counts.to_numpy().max() * 1.18))
    ax.set_axisbelow(True)
    ax.grid(axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper left", bbox_to_anchor=(1.01, 1), frameon=False)
    plt.setp(ax.get_xticklabels(), rotation=45, ha="right")

    return save_figure(fig, output_dir, filename)


def plot_unique_people_per_quarter_all(projects: pd.DataFrame, output_dir: Path) -> Path:
    """Include all projects with at least one request, regardless of status or origin."""
    selection = pd.to_numeric(projects["Total Requests"], errors="coerce").gt(0)
    counts = count_unique_people_per_quarter(projects, selection)
    return plot_unique_people_per_quarter(
        counts, output_dir, "All", "05_unique_people_per_quarter_all.png"
    )


def plot_unique_people_per_quarter_completed(projects: pd.DataFrame, output_dir: Path) -> Path:
    """Include completed projects, regardless of request count or origin."""
    selection = projects["Project Status"].astype("string").str.strip().str.casefold().eq("completed")
    counts = count_unique_people_per_quarter(projects, selection)
    return plot_unique_people_per_quarter(
        counts, output_dir, "Completed", "06_unique_people_per_quarter_completed.png"
    )


# -----------------------------------------------------------------------------
# Execution
# -----------------------------------------------------------------------------


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "input_files",
        type=Path,
        nargs="*",
        default=[DEFAULT_INPUT_FILE],
        help="One or more project Excel files",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_OUTPUT_DIR,
        help="Directory for PNG files (default: output)",
    )
    return parser.parse_args()


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
    args = parse_args()

    # Read each input file once and share the data across visualizations.
    projects = load_projects(args.input_files)

    # Register additional visualization functions here.
    visualizations = [
        plot_registered_projects_per_quarter,
        plot_registered_projects_per_quarter_by_origin,
        plot_data_services_per_quarter,
        plot_data_services_per_quarter_by_type,
        plot_unique_people_per_quarter_all,
        plot_unique_people_per_quarter_completed,
    ]

    for visualize in visualizations:
        visualize(projects, args.output_dir)


if __name__ == "__main__":
    main()
