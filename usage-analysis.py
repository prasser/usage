"""Generate PNG visualizations from project Excel exports.

Usage:
    python project_visualizations.py projects.xlsx
    python project_visualizations.py projects_1.xlsx projects_2.xlsx --output-dir plots
"""

from __future__ import annotations

import argparse
import logging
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
    ]

    for visualize in visualizations:
        visualize(projects, args.output_dir)


if __name__ == "__main__":
    main()
