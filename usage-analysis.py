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
# 00 | Medical research topics (word cloud)
# -----------------------------------------------------------------------------

# Install optional dependencies:
#   python -m pip install spacy sentence-transformers transformers wordcloud
#   python -m spacy download de_core_news_sm
# Both Hugging Face models are downloaded on first use and then run locally.
# Medical NER reference: Sallauka et al., Applied Sciences 2025, 15, 5585.
# https://doi.org/10.3390/app15105585

TOPIC_MAX_WORDS = 70
TOPIC_MAX_PER_PROJECT = 10
TOPIC_SPACY_MODEL = "de_core_news_sm"
TOPIC_NER_MODEL = "HUMADEX/german_medical_ner"
TOPIC_EMBEDDING_MODEL = "sentence-transformers/paraphrase-multilingual-MiniLM-L12-v2"

TOPIC_STOP_WORDS = set("""
    patient patienten patientin patientinnen proband probanden teilnehmer teilnehmende
    person mensch gruppe kohorte population fall faelle fallzahl stichprobe
    studie studien studienprojekt observationsstudie beobachtungsstudie
    kohortenstudie pilotstudie retrospektiv prospektiv randomisiert monozentrisch
    multizentrisch klinisch medizinisch wissenschaftlich aktuell moeglich
    projekt forschung forschungsprojekt untersuchung analyse auswertung
    datenanalyse daten datensatz routinedaten routinebildgebungsdaten
    datenerhebung erfassung dokumentation information parameter messwert
    ergebnis ziel zielsetzung fragestellung hypothese einfluss zusammenhang
    vergleich methode verfahren prozess zeit zeitraum jahr tag anzahl
    diagnose diagnostik behandlung therapie krankheit erkrankung symptom
    klinik universitaet universitaetsmedizin charite bih medic highmed fdpg racoon
    combine quick covidstudie
    patient patients participant participants cohort population study studies
    research project data dataset analysis assessment evaluation result results
    aim objective objectives methods method effect impact clinical medical
    retrospective prospective diagnosis treatment disease diseases symptom
    symptoms outcome outcomes sample samples trial trials
""".split())

# Explicit aliases only: do not automatically equate medically related concepts.
# Extend this dictionary as additional spelling variants occur in the corpus.
TOPIC_ALIASES = {
    "Sepsis": ("sepsis",),
    "Septischer Schock": ("septischer schock", "septischen schocks", "septisch schock",
                          "septic shock"),
    "Biomarker": ("biomarker", "biomarkers"),
    "Myokardinfarkt": ("herzinfarkt", "myocardial infarction", "myokardinfarkt"),
    "Herzinsuffizienz": ("herzinsuffizienz", "heart failure"),
    "Schlaganfall": ("schlaganfall", "stroke", "apoplex"),
    "Magnetresonanztomographie": ("magnetresonanztomographie",
                                  "magnetresonanztomografie", "mrt", "mri"),
    "Computertomographie": ("computertomographie", "computertomografie", "ct"),
    "Akutes Nierenversagen": ("akutes nierenversagen", "akut nierenversagen",
                              "akute nierenschaedigung", "acute kidney injury", "aki"),
    "COVID-19": ("covid-19", "covid19", "covid 19"),
    "SARS-CoV-2": ("sars-cov-2", "sars cov 2"),
    "Diabetes mellitus Typ 2": ("typ-2-diabetes", "typ 2 diabetes",
                                "diabetes mellitus typ 2", "type 2 diabetes", "t2dm"),
    "Diabetes mellitus Typ 1": ("typ-1-diabetes", "typ 1 diabetes",
                                "diabetes mellitus typ 1", "type 1 diabetes", "t1dm"),
    "COPD": ("copd", "chronisch obstruktive lungenerkrankung",
             "chronisch obstruktiv lungenerkrankung"),
    "Intensivmedizin": ("intensivmedizin", "intensive care medicine"),
    "Mortalität": ("mortalitaet", "mortalität", "sterblichkeit", "mortality"),
    "Künstliche Intelligenz": ("künstliche intelligenz", "künstlich intelligenz",
                               "artificial intelligence"),
    "Maschinelles Lernen": ("maschinelles lernen", "maschinell lernen", "machine learning"),
}

TOPIC_MEDICAL_EXAMPLES = (
    "Krankheiten, Pathophysiologie: Sepsis, Herzinfarkt, Pneumonie, Diabetes",
    "Tumoren, Onkologie, Krebs, Metastasen, Immuntherapie",
    "Symptome, Komplikationen, Organversagen, Atemnot, Entzündung",
    "Bildgebung, Radiologie, Magnetresonanztomographie, Ultraschall",
    "Labormedizin, Biomarker, Genetik, Proteomik, molekulare Diagnostik",
    "Medikamente, Arzneimittel, Operation, Beatmung, Transplantation",
    "Klinische Endpunkte, Überleben, Mortalität, Morbidität, Prognose",
    "Intensivmedizin, Notfallmedizin, Neurologie, Kardiologie, Pädiatrie",
    "Medizinische Informatik, klinische Entscheidungsunterstützung, künstliche Intelligenz",
)
TOPIC_GENERIC_EXAMPLES = (
    "Studie, Forschungsprojekt, Hypothese, Fragestellung, Ziel, Untersuchung",
    "Retrospektive Analyse, Datenerhebung, Routinedaten, Parameter, Auswertung",
    "Patienten, Probanden, Studienpopulation, Kohorte, Stichprobe",
    "Organisation, Universität, Institution, Projektname, Krankenhausverwaltung",
    "Informationen, Ergebnisse, Methoden, Anzahl, Zeitraum, Vergleich",
)


def topic_key(value: str) -> str:
    """Normalize capitalization, German umlaut spellings and punctuation."""
    import unicodedata

    value = unicodedata.normalize("NFKC", value).casefold()
    value = value.replace("ä", "ae").replace("ö", "oe").replace("ü", "ue")
    return "".join(character for character in value if character.isalnum())


def topic_candidate(span, aliases: dict[str, str], entity_score: float = 0.0):
    """Return a normalized key and readable label, excluding generic fragments."""
    def generic(token):
        return (
            token.is_stop
            or topic_key(token.text) in TOPIC_STOP_WORDS
            or topic_key(token.lemma_) in TOPIC_STOP_WORDS
        )

    start, end = 0, len(span)
    while start < end and (span[start].is_punct or generic(span[start])):
        start += 1
    while end > start and (span[end - 1].is_punct or generic(span[end - 1])):
        end -= 1
    if start == end:
        return None

    span = span[start:end]
    surface = span.text.strip()
    lemmas = " ".join(
        token.text if token.text.isupper() else token.lemma_ or token.text
        for token in span
    )
    key = topic_key(lemmas)
    canonical = aliases.get(topic_key(surface)) or aliases.get(key)
    if canonical:
        return topic_key(canonical), canonical, True

    if len(key) < 3 or len(span) > 6 or not any(c.isalpha() for c in surface):
        return None
    if "@" in surface or "http" in surface.casefold() or key in TOPIC_STOP_WORDS:
        return None
    if not any(token.pos_ in {"NOUN", "PROPN"} for token in span) and entity_score < 0.65:
        return None
    if entity_score < 0.65 and any(token.ent_type_ in {"PER", "PERSON", "ORG", "LOC", "GPE"} for token in span):
        return None

    # German singular forms for single nouns; keep natural inflection in phrases.
    label = surface
    if len(span) == 1 and span[0].pos_ == "NOUN" and not any(c.isupper() for c in surface[1:]):
        label = span[0].lemma_ or surface
    label = label[0].upper() + label[1:]
    return key, label, False


def medical_topic_frequencies(projects: pd.DataFrame, nlp, medical_ner, encoder) -> pd.DataFrame:
    """Extract and rank medical topics, counting each concept once per project."""
    columns = [PROJECT_ID_COLUMN, "Project Title", "Project Description"]
    missing = [column for column in columns if column not in projects.columns]
    if missing:
        raise ValueError(f"Missing columns: {', '.join(missing)}")

    aliases = {
        topic_key(variant): canonical
        for canonical, variants in TOPIC_ALIASES.items()
        for variant in (canonical, *variants)
    }
    # Repeated exports of the same project must not inflate topic frequencies.
    records = {}
    for index, (acronym, title, description) in enumerate(
        projects[columns].fillna("").astype(str).itertuples(index=False, name=None)
    ):
        identity = ("project", acronym.strip().casefold()) if acronym.strip() else ("row", index)
        for is_title, value in ((True, title), (False, description)):
            value = " ".join(value.split())
            if value:
                records[(identity, is_title, value)] = acronym.strip()

    empty = pd.DataFrame(columns=["Term", "Projects", "Mean relevance", "Weight"])
    if not records:
        return empty

    texts = [record[2] for record in records]
    LOGGER.info("Extracting medical topics from %d text fields", len(texts))
    candidates = []
    # NER provides domain-specific evidence; noun phrases cover additional research
    # themes such as biomarkers and clinical endpoints.
    for record, doc, entities in zip(
        records, nlp.pipe(texts, batch_size=32), medical_ner(texts, batch_size=8)
    ):
        identity, is_title, _ = record
        acronym = records[record]
        found = {}

        def add(span, confidence=0.0):
            if span is None or not len(span):
                return
            candidate = topic_candidate(span, aliases, confidence)
            if candidate is None:
                return
            key, label, known = candidate
            if is_title and key == topic_key(acronym) and not known and confidence < 0.65:
                return
            context = span.sent.text
            item = (identity, is_title, key, label, context, confidence, known)
            # Retain the strongest medical evidence for this span and context.
            slot = (key, context)
            if slot not in found or confidence > found[slot][5]:
                found[slot] = item

        for entity in entities:
            if entity.get("entity_group") not in {"PROBLEM", "TEST", "TREATMENT"}:
                continue
            if float(entity["score"]) < 0.60:
                continue
            span = doc.char_span(entity["start"], entity["end"], alignment_mode="expand")
            add(span, float(entity["score"]))

        for token in doc:
            if token.pos_ not in {"NOUN", "PROPN"}:
                continue
            # Keep adjective+noun and compound noun phrases together.
            start = token.i
            while start > token.sent.start and token.i - start < 3:
                previous = doc[start - 1]
                if previous.pos_ not in {"ADJ", "NOUN", "PROPN"} or previous.is_stop:
                    break
                if topic_key(previous.lemma_) in TOPIC_STOP_WORDS:
                    break
                start -= 1
            add(doc[start:token.i + 1])
        candidates.extend(found.values())

    if not candidates:
        return empty

    # KeyBERT-style semantic ranking with a medical-vs-generic relevance check.
    # Embeddings are computed locally, once per distinct phrase/context.
    unique_texts = list(dict.fromkeys(
        [*TOPIC_MEDICAL_EXAMPLES, *TOPIC_GENERIC_EXAMPLES,
         *(item[3] for item in candidates), *(item[4] for item in candidates)]
    ))
    vectors = dict(zip(unique_texts, encoder.encode(
        unique_texts, batch_size=32, normalize_embeddings=True,
        convert_to_numpy=True, show_progress_bar=False
    )))

    by_project = {}
    for identity, is_title, key, label, context, confidence, known in candidates:
        vector = vectors[label]
        medical = max(float(vector @ vectors[anchor]) for anchor in TOPIC_MEDICAL_EXAMPLES)
        generic = max(float(vector @ vectors[anchor]) for anchor in TOPIC_GENERIC_EXAMPLES)
        relevance = max(0.0, float(vector @ vectors[context]))

        # Conservative heuristic for non-NER terms; thresholds can be tuned.
        if not known and confidence < 0.65:
            if medical < 0.30 or medical < generic + 0.04 or relevance < 0.20:
                continue
        medical_evidence = max(medical, confidence, 0.80 if known else 0.0)
        score = 0.65 * relevance + 0.35 * medical_evidence + (0.15 if is_title else 0.0)
        terms = by_project.setdefault(identity, {})
        if key not in terms or score > terms[key][1]:
            terms[key] = (label, score)

    # Count document frequency rather than raw word frequency and limit each
    # project's influence, regardless of the length of its description.
    totals = {}
    for terms in by_project.values():
        ranked = sorted(terms.items(), key=lambda item: (-item[1][1], item[0]))
        for key, (label, score) in ranked[:TOPIC_MAX_PER_PROJECT]:
            entry = totals.setdefault(key, {"labels": {}, "count": 0, "score": 0.0})
            entry["labels"][label] = entry["labels"].get(label, 0) + 1
            entry["count"] += 1
            entry["score"] += score

    rows = []
    for entry in totals.values():
        count = entry["count"]
        mean = entry["score"] / count
        label = sorted(entry["labels"], key=lambda label: (-entry["labels"][label], label))[0]
        rows.append((label, count, mean, count * (0.65 + 0.35 * mean)))

    result = pd.DataFrame(rows, columns=empty.columns)
    return result.sort_values(["Weight", "Projects", "Term"], ascending=[False, False, True])


def plot_medical_topic_wordcloud(projects: pd.DataFrame, output_dir: Path) -> Path | None:
    """Generate an aggregate German medical-topic word cloud (optional dependencies)."""
    try:
        import spacy
        from sentence_transformers import SentenceTransformer
        from transformers import pipeline
        from wordcloud import WordCloud
    except ImportError as error:
        LOGGER.warning(
            "Skipping visualization 00: %s. Install spacy, sentence-transformers, "
            "transformers and wordcloud; run python -m spacy download de_core_news_sm.",
            error,
        )
        return None

    try:
        nlp = spacy.load(TOPIC_SPACY_MODEL)
        medical_ner = pipeline(
            "token-classification", model=TOPIC_NER_MODEL, tokenizer=TOPIC_NER_MODEL,
            aggregation_strategy="simple", stride=32, device=-1, trust_remote_code=False
        )
        encoder = SentenceTransformer(TOPIC_EMBEDDING_MODEL, trust_remote_code=False)
    except (OSError, ImportError) as error:
        LOGGER.warning("Skipping visualization 00: could not load NLP models: %s", error)
        return None

    topics = medical_topic_frequencies(projects, nlp, medical_ner, encoder)
    if topics.empty:
        LOGGER.warning("Skipping visualization 00: no medical topics passed the filters.")
        return None

    # Prefer recurring themes when they exist; retain singletons for small datasets.
    if len(projects) >= 10 and (topics["Projects"] >= 2).any():
        topics = topics.loc[topics["Projects"] >= 2]
    topics = topics.head(TOPIC_MAX_WORDS)
    frequencies = dict(zip(topics["Term"], topics["Weight"]))

    # Save the aggregated ranking alongside the PNG for transparent review.
    output_dir.mkdir(parents=True, exist_ok=True)
    topics.to_csv(output_dir / "00_medical_topic_wordcloud.csv", index=False, encoding="utf-8-sig")
    cloud = WordCloud(
        width=1800, height=1000, background_color="white", max_words=TOPIC_MAX_WORDS,
        random_state=42, collocations=False, prefer_horizontal=0.95,
        colormap="viridis", relative_scaling=0.6
    ).generate_from_frequencies(frequencies)

    fig, ax = plt.subplots(figsize=(12, 7))
    ax.imshow(cloud, interpolation="bilinear")
    ax.set_title("Medical Research Topics", loc="left", fontweight="bold")
    ax.axis("off")
    return save_figure(fig, output_dir, "00_medical_topic_wordcloud.png")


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
        plot_medical_topic_wordcloud,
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
