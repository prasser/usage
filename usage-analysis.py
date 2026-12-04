"""Generate PNG visualizations from project Excel exports.

Usage:
    python project_visualizations.py projects.xlsx
    python project_visualizations.py projects_1.xlsx projects_2.xlsx --output-dir plots
"""

from __future__ import annotations

import argparse
import logging
import re
from copy import deepcopy
from dataclasses import dataclass
from functools import lru_cache, partial
from io import BytesIO
from pathlib import Path
from typing import Sequence

import matplotlib

# Use a non-interactive backend: charts can also be generated on a server.
matplotlib.use("Agg")

import matplotlib.pyplot as plt
import pandas as pd
from matplotlib.figure import Figure
from matplotlib.container import BarContainer
from matplotlib.text import Annotation
from matplotlib.ticker import FuncFormatter, MaxNLocator
from pptx import Presentation
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE


# -----------------------------------------------------------------------------
# Configuration
# -----------------------------------------------------------------------------

DEFAULT_INPUT_FILE = Path("C:\\Users\\prasserf\\git\\usage\\data_enablement_activity_report_2026-12-03.xlsx")
DEFAULT_OUTPUT_DIR = Path("C:\\Users\\prasserf\\git\\usage\\output")
DEFAULT_SERVICE_INPUT_FILE = DEFAULT_INPUT_FILE.with_name("data_enablement_service_report_2026-12-03.xlsx")
DEFAULT_TEMPLATE_FILE = Path(__file__).resolve().with_name("template.pptx")
Lan = "DE"  # Report language: DE or EN
FIGURE_DPI = 300
EMU_PER_INCH = 914400

PROJECT_ID_COLUMN = "Project Acronym"
REGISTRATION_COLUMN = "Registered"
SERVICE_TYPES = ("Feasibility", "Delivery", "Re-Ident", "Onboarding", "Separation")
SERVICE_REQUEST_COLUMNS = (
    PROJECT_ID_COLUMN, "Service", "Request Status", "Created", "Closed", "Service Request Link",
)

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


def load_service_requests(file_paths: Sequence[Path], projects: pd.DataFrame) -> pd.DataFrame:
    """Load request-level exports and link each request to at most one project."""
    frames = []
    for path in file_paths:
        LOGGER.info("Reading service requests from %s", path)
        data = pd.read_excel(path, sheet_name=0)
        data.columns = data.columns.str.strip()
        missing = [column for column in SERVICE_REQUEST_COLUMNS if column not in data.columns]
        if missing:
            raise ValueError(f"{path}: missing service columns: {', '.join(missing)}")
        frames.append(data[list(SERVICE_REQUEST_COLUMNS)].copy())
    if not frames:
        raise ValueError("No service request files specified.")
    return prepare_service_requests(pd.concat(frames, ignore_index=True), projects)


def prepare_service_requests(requests: pd.DataFrame, projects: pd.DataFrame) -> pd.DataFrame:
    """Normalize request data, deduplicate known request links and attach project metadata.

    A project acronym is not a request identifier: several requests may belong
    to one project. Unmatched requests remain in the request-level analysis.
    """
    data = requests[list(SERVICE_REQUEST_COLUMNS)].copy()
    links = data["Service Request Link"].astype("string").str.strip()
    # The last loaded record wins for the same nonempty request link. Rows
    # without a link cannot be safely deduplicated and are kept individually.
    duplicates = links.notna() & links.ne("") & links.duplicated(keep="last")
    if duplicates.any():
        LOGGER.info("Using last loaded record for %d duplicate service request(s)", duplicates.sum())
    data = data.loc[~duplicates].copy()

    data["_project_key"] = data[PROJECT_ID_COLUMN].astype("string").str.strip().str.casefold()
    lookup = projects[[PROJECT_ID_COLUMN, REGISTRATION_COLUMN]].copy()
    lookup["_project_key"] = lookup[PROJECT_ID_COLUMN].astype("string").str.strip().str.casefold()
    lookup = lookup.loc[lookup["_project_key"].notna() & lookup["_project_key"].ne("")]
    lookup = lookup.drop_duplicates("_project_key", keep="last")
    lookup = lookup[["_project_key", REGISTRATION_COLUMN]].rename(
        columns={REGISTRATION_COLUMN: "Project Registered"}
    )
    data = data.merge(lookup, on="_project_key", how="left", validate="many_to_one", indicator=True)
    unmatched = data["_merge"].ne("both")
    if unmatched.any():
        LOGGER.warning(
            "%d service request(s) could not be linked to a project; retaining them in service analyses",
            unmatched.sum(),
        )
    data = data.drop(columns=["_project_key", "_merge"])

    for column in ("Created", "Closed", "Project Registered"):
        data[column] = pd.to_datetime(
            data[column], format="mixed", dayfirst=True, errors="coerce"
        ).dt.normalize()
    data["Request Status"] = data["Request Status"].astype("string").str.strip().str.casefold()
    service = data["Service"].astype("string").str.strip()
    normalized = service.str.replace(
        r"^Data\s+Service\s*:\s*", "", regex=True, case=False
    ).str.strip().str.casefold()
    known_types = {service.casefold(): service for service in SERVICE_TYPES}
    data["Service Type"] = normalized.map(known_types).fillna("Other service")
    unspecified = normalized.isna() | normalized.eq("").fillna(False)
    data.loc[unspecified, "Service Type"] = "Unspecified"
    data["Quarter"] = data["Created"].dt.to_period("Q")
    invalid = data["Quarter"].isna()
    if invalid.any():
        LOGGER.warning(
            "%d service request(s) have invalid Created dates; excluding them from figures 11–14",
            invalid.sum(),
        )
    if not data["Quarter"].notna().any():
        LOGGER.warning("No service requests with a valid Created date found.")
    # Keep these rows for closure-based counts, which do not require Created.
    LOGGER.info("Prepared %d individual service request(s)", len(data))
    return data


# -----------------------------------------------------------------------------
# Shared visualization utilities
# -----------------------------------------------------------------------------


@dataclass(frozen=True)
class RenderedFigure:
    """Standalone PNG, slide title and title-free PNG for the report."""
    path: Path
    title: str
    report_png: bytes


def report_image_placeholder(slide):
    """Find the example image rectangle by its label in the template."""
    markers = [
        shape for shape in slide.shapes
        if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
        and shape.auto_shape_type == MSO_AUTO_SHAPE_TYPE.RECTANGLE
        and shape.has_text_frame
        and shape.text.strip().casefold() == "image"
    ]
    if len(markers) != 1:
        raise ValueError("Template slide must contain exactly one rectangle labeled 'Image'.")
    return markers[0]


def open_report_template(template_file: Path):
    """Load the one-slide template without changing its masters or layouts."""
    if not template_file.is_file():
        raise FileNotFoundError(f"PowerPoint template not found: {template_file}")
    presentation = Presentation(str(template_file))
    if len(presentation.slides) != 1 or presentation.slides[0].shapes.title is None:
        raise ValueError("The PowerPoint template must have exactly one slide with a title placeholder.")
    report_image_placeholder(presentation.slides[0])
    return presentation


@lru_cache(maxsize=1)
def report_image_bounds(template_file: Path) -> tuple[int, int, int, int]:
    """Read the exact image rectangle in PowerPoint EMUs."""
    marker = report_image_placeholder(open_report_template(template_file).slides[0])
    return tuple(int(value) for value in (marker.left, marker.top, marker.width, marker.height))


def tr(de: str, en: str) -> str:
    """Select the language of generated labels without changing input data."""
    if Lan == "DE":
        return de
    if Lan == "EN":
        return en
    raise ValueError(f"Unsupported Lan={Lan!r}; use DE or EN.")


def report_category(value: str) -> str:
    """Translate presentation labels only; keep aggregation keys unchanged."""
    if value == "FDPG":
        return tr("Extern", "External")
    german = {
        "All": "Alle",
        "Local": "Lokal",
        "Feasibility": "Machbarkeit",
        "Delivery": "Datenbereitstellung",
        "Re-Ident": "Re-Identifizierung",
        "Onboarding": "Onboarding",
        "Separation": "Eigener Datenbereich",
        "Unspecified": "Nicht zugeordnet",
        "Other service": "Sonstige",
        "PIs": "Projektleitung",
        "Team Members": "Teammitglieder",
        "PIs + Team Members": "Projektleitung + Team",
        "Completed": "Abgeschlossen",
        "Ghost": "Input ausstehend",
        "Stale": "Inaktiv (> 3 Monate)",
        "Ongoing": "In Bearbeitung",
    }
    return tr(german.get(value, value), value)


def report_cohort(value: str) -> str:
    """Use complete project-cohort names in titles."""
    if value == "All":
        return tr("Alle Projekte", "All Projects")
    if value == "Completed":
        return tr("Abgeschlossene Projekte", "Completed Projects")
    raise ValueError(f"Unknown project cohort: {value!r}")


def localize_number(text: str) -> str:
    """Use German or English decimal and thousands separators."""
    return tr(text.translate(str.maketrans(",.", ".,")), text)


def chart_number(value: float) -> str:
    return localize_number(f"{value:g}")


def report_date(value: pd.Timestamp) -> str:
    return value.strftime(tr("%d.%m.%Y", "%Y-%m-%d"))


def style_figure_for_report(fig: Figure) -> None:
    """Set readable font sizes at the final template dimensions."""
    for ax in fig.axes:
        for loc in ("left", "center", "right"):
            title = ax.get_title(loc=loc)
            if title:
                ax.set_title(title, loc=loc, fontsize=17, fontweight="bold")
        if not ax.axison:
            continue

        ax.xaxis.label.set_fontsize(13)
        ax.yaxis.label.set_fontsize(13)
        ax.tick_params(axis="both", labelsize=12)
        ax.yaxis.set_major_formatter(FuncFormatter(lambda value, _: chart_number(value)))
        legend = ax.get_legend()
        if legend is not None:
            for label in legend.get_texts():
                label.set_fontsize(12)

        # Keep dense groups legible: rotate value labels rather than letting
        # adjacent labels overlap. Sparse charts can use the full font size.
        bars = sum(len(container.patches) for container in ax.containers
                   if isinstance(container, BarContainer))
        annotations = [item for item in ax.texts
                       if isinstance(item, Annotation) and item.get_text()]
        if bars and annotations:
            available = fig.get_figwidth() * 72 * (0.67 if legend else 0.83)
            pitch = available / bars
            longest = max(len(item.get_text()) for item in annotations)
            rotate = pitch < longest * 6.5 + 2
            size = max(8.5, min(11.5, pitch * 0.90)) if rotate else 11.5
            for item in annotations:
                item.set_fontsize(size)
                if rotate:
                    item.set_rotation(90)
            if rotate:
                bottom, top = ax.get_ylim()
                # Extra space for vertical numbers; do not affect boxplot caps.
                ax.set_ylim(bottom, bottom + (top - bottom) * 1.15)
        else:
            for item in ax.texts:
                item.set_fontsize(max(11.5, item.get_fontsize()))


def save_figure(fig: Figure, output_dir: Path, filename: str) -> RenderedFigure:
    """Render to the template aspect ratio and retain a title-free report image."""
    output_path = output_dir / filename

    try:
        output_dir.mkdir(parents=True, exist_ok=True)
        _, _, width, height = report_image_bounds(DEFAULT_TEMPLATE_FILE)
        fig.set_size_inches(width / EMU_PER_INCH, height / EMU_PER_INCH)
        style_figure_for_report(fig)
        titles = [
            (ax, loc, ax.get_title(loc=loc))
            for ax in fig.axes for loc in ("left", "center", "right")
            if ax.get_title(loc=loc)
        ]
        title = titles[0][2] if titles else filename.removesuffix(".png").replace("_", " ")

        # Do not use bbox_inches="tight": cropping changes the canvas ratio.
        # Keep visible titles in standalone PNGs and move them into slide titles
        # for the report, without writing any additional image files.
        with plt.rc_context({"savefig.bbox": None}):
            fig.tight_layout()
            fig.savefig(output_path, dpi=FIGURE_DPI, metadata={"Title": title}, facecolor="white")

            for ax, loc, _ in titles:
                ax.set_title("", loc=loc)
            fig.tight_layout()
            buffer = BytesIO()
            fig.savefig(
                buffer, format="png", dpi=FIGURE_DPI,
                metadata={"Title": title}, facecolor="white",
            )
    finally:
        plt.close(fig)

    LOGGER.info("Saved %s", output_path)
    return RenderedFigure(output_path, title, buffer.getvalue())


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

# Exclude generic or methodological terms from the medical topic word cloud.
# Extend this list with individual words or complete phrases as needed.
TOPIC_EXCLUDED_TERMS = [
    "Therapie",
    "HDP",
    "Versorgung",
    "Behandlung",
    "Analyse",
    "Anlage",
    "Artificial Intelligence",
    "Auswertung",
    "Beobachtungsstudie",
    "Bidirektionale Schnittstelle",
    "Cross-sectoral",
    "Datum",
    "Evaluation",
    "Klinischen Daten",
    "Multimodal",
    "Of patients",
    "Pseudonymisierung",
    "Retrospektive Analyse",
    "Retrospektive Auswertung",
    "Retrospektive Datenanalyse",
    "Retrospektive Studie",
    "Risikofaktor",
    "Risikoscor",
    "Risikostratifizierung",
    "Routinedatenanalys",
    "Studie",
    "Untersuchung",
    "Validierung",
    "Veränderung",
    "With",
    "Zentral",
    "Outcomes",
]

# Numerical thresholds for automatic medical topic extraction and merging.
TOPIC_MIN_NER_CONFIDENCE = 0.65
TOPIC_MERGE_SIMILARITY = 0.96


def topic_key(value: str) -> str:
    """Normalize capitalization, German umlaut spellings and punctuation."""
    import unicodedata

    value = unicodedata.normalize("NFKC", value).casefold()
    value = value.replace("ä", "ae").replace("ö", "oe").replace("ü", "ue")
    return "".join(character for character in value if character.isalnum())


def topic_candidate(span):
    """Normalize a medical entity using spaCy's built-in linguistic analysis."""
    start, end = 0, len(span)
    while start < end and (span[start].is_punct or span[start].is_stop):
        start += 1
    while end > start and (span[end - 1].is_punct or span[end - 1].is_stop):
        end -= 1
    if start == end:
        return None

    span = span[start:end]
    surface = span.text.strip()
    if "@" in surface or "http" in surface.casefold():
        return None
    if not any(token.is_alpha or any(c.isalpha() for c in token.text) for token in span):
        return None

    # Ignore ordinary person, organization and place names when the entire
    # candidate is classified as such by the general German NER model.
    if any(
        entity.start <= span.start and entity.end >= span.end
        and entity.label_ in {"PER", "PERSON", "ORG", "LOC", "GPE"}
        for entity in span.doc.ents
    ):
        return None

    lemmas = " ".join(
        token.text if token.text.isupper() else token.lemma_ or token.text
        for token in span
    )
    key = topic_key(lemmas)
    if len(key) < 2:
        return None

    label = surface
    if len(span) == 1 and span[0].pos_ == "NOUN" and not surface.isupper():
        label = span[0].lemma_ or surface
    label = label[0].upper() + label[1:]
    return key, label


def topic_exclusion_keys(nlp) -> set[str]:
    """Normalize configured exclusions, including their linguistic variants."""
    keys = {topic_key(term) for term in TOPIC_EXCLUDED_TERMS}
    for doc in nlp.pipe(TOPIC_EXCLUDED_TERMS, batch_size=32):
        # Use the same linguistic normalization as the extracted candidates.
        candidate = topic_candidate(doc[:])
        if candidate is not None:
            key, label = candidate
            keys.update((key, topic_key(label)))
    return keys - {""}


def merge_similar_medical_topics(terms: dict, encoder) -> list[dict]:
    """Group near-equivalent phrases conservatively using learned embeddings.

    Each term contains its observed labels, NER categories and project scores.
    Complete-link matching prevents chains of merely related concepts.
    """
    from difflib import SequenceMatcher

    if not terms:
        return []

    def representative(term):
        return min(term["labels"], key=lambda label: (-term["labels"][label], label))

    keys = sorted(terms, key=lambda key: (-len(terms[key]["projects"]), key))
    labels = [representative(terms[key]) for key in keys]
    vectors = encoder.encode(
        labels, batch_size=32, normalize_embeddings=True,
        convert_to_numpy=True, show_progress_bar=False
    )
    # Keep numbered variants and stages distinct, including Roman numerals.
    numbers = [tuple(re.findall(r"\d+|\b[IVXLCDM]+\b", label)) for label in labels]
    categories = [terms[key]["categories"] for key in keys]
    groups = []
    for i, key in enumerate(keys):
        similarities = vectors[:i] @ vectors[i]

        def compatible(j):
            if numbers[i] != numbers[j] or not categories[i].intersection(categories[j]):
                return False
            similarity = float(similarities[j])
            if similarity >= TOPIC_MERGE_SIMILARITY:
                return True
            # A second, stricter spelling-variant check also requires strong
            # semantic agreement. Short abbreviations use semantic evidence only.
            return (
                min(len(key), len(keys[j])) >= 8
                and similarity >= 0.90
                and SequenceMatcher(None, key, keys[j]).ratio() >= 0.94
            )

        for group in groups:
            if all(compatible(j) for j in group):
                group.append(i)
                break
        else:
            groups.append([i])

    merged = []
    for group in groups:
        combined = {"labels": {}, "projects": {}}
        for i in group:
            term = terms[keys[i]]
            for label, count in term["labels"].items():
                combined["labels"][label] = combined["labels"].get(label, 0) + count
            for project, score in term["projects"].items():
                combined["projects"][project] = max(score, combined["projects"].get(project, 0.0))
        merged.append({
            "label": representative(combined),
            "projects": combined["projects"],
            "variants": sorted(combined["labels"]),
        })
    return merged


def medical_topic_frequencies(projects: pd.DataFrame, nlp, medical_ner, encoder) -> pd.DataFrame:
    """Discover medical entities and rank them by project frequency and relevance."""
    import math

    columns = [PROJECT_ID_COLUMN, "Project Title", "Project Description"]
    missing = [column for column in columns if column not in projects.columns]
    if missing:
        raise ValueError(f"Missing columns: {', '.join(missing)}")

    # Count distinct projects rather than repeated words or repeated exports.
    records = {}
    for index, (acronym, title, description) in enumerate(
        projects[columns].fillna("").astype(str).itertuples(index=False, name=None)
    ):
        identity = ("project", acronym.strip().casefold()) if acronym.strip() else ("row", index)
        for is_title, value in ((True, title), (False, description)):
            value = " ".join(value.split())
            if value:
                records[(identity, is_title, value)] = None

    empty = pd.DataFrame(columns=["Term", "Projects", "Mean relevance", "Weight", "Variants"])
    if not records:
        return empty

    texts = [record[2] for record in records]
    LOGGER.info("Extracting medical entities from %d text fields", len(texts))
    excluded_keys = topic_exclusion_keys(nlp)
    candidates = []
    for record, doc, entities in zip(
        records, nlp.pipe(texts, batch_size=32), medical_ner(texts, batch_size=8)
    ):
        identity, is_title, _ = record
        for entity in entities:
            confidence = float(entity["score"])
            if confidence < TOPIC_MIN_NER_CONFIDENCE:
                continue
            span = doc.char_span(entity["start"], entity["end"], alignment_mode="expand")
            candidate = topic_candidate(span) if span is not None else None
            if candidate is None:
                continue
            key, label = candidate
            # Match complete normalized terms, not arbitrary substrings.
            if excluded_keys.intersection((key, topic_key(label), topic_key(span.text))):
                continue
            candidates.append((
                identity, is_title, key, label, span.sent.text,
                confidence, entity["entity_group"]
            ))

    if not candidates:
        return empty

    # Relevance is measured against the actual sentence, not example topics.
    unique_texts = list(dict.fromkeys(
        text for item in candidates for text in (item[3], item[4])
    ))
    vectors = dict(zip(unique_texts, encoder.encode(
        unique_texts, batch_size=32, normalize_embeddings=True,
        convert_to_numpy=True, show_progress_bar=False
    )))

    terms = {}
    for identity, is_title, key, label, context, confidence, category in candidates:
        relevance = max(0.0, min(1.0, float(vectors[label] @ vectors[context])))
        score = min(1.0, 0.65 * confidence + 0.35 * relevance + (0.10 if is_title else 0.0))
        term = terms.setdefault(key, {"labels": {}, "projects": {}, "categories": set()})
        # The displayed label is based on actual observed variants.
        term["labels"][label] = term["labels"].get(label, 0) + 1
        term["projects"][identity] = max(score, term["projects"].get(identity, 0.0))
        term["categories"].add(category)

    # Merge spelling/synonym variants before counting or limiting project topics.
    merged = merge_similar_medical_topics(terms, encoder)
    project_topics = {}
    for i, term in enumerate(merged):
        for identity, score in term["projects"].items():
            project_topics.setdefault(identity, []).append((i, score))

    # Limit the contribution of any one project to its highest-ranked concepts.
    selected = {}
    for identity, items in project_topics.items():
        for i, score in sorted(items, key=lambda item: (-item[1], item[0]))[:TOPIC_MAX_PER_PROJECT]:
            selected.setdefault(i, []).append(score)

    project_count = len({record[0] for record in records})
    rows = []
    for i, scores in selected.items():
        term = merged[i]
        count = len(scores)
        mean = sum(scores) / count
        # A corpus-derived IDF factor mildly downweights ubiquitous terms.
        # Frequency remains the main driver of the displayed word size.
        specificity = math.log1p(project_count / count) / math.log1p(project_count)
        weight = count * (0.65 + 0.35 * mean) * (0.75 + 0.25 * specificity)
        rows.append((term["label"], count, mean, weight, " | ".join(term["variants"])))

    return pd.DataFrame(rows, columns=empty.columns).sort_values(
        ["Weight", "Projects", "Term"], ascending=[False, False, True]
    )


def plot_medical_topic_wordcloud(projects: pd.DataFrame, output_dir: Path) -> RenderedFigure | None:
    """Generate an aggregate German medical-topic word cloud (optional dependencies)."""
    try:
        import spacy
        from sentence_transformers import SentenceTransformer
        from transformers import AutoModelForTokenClassification, AutoTokenizer, TokenClassificationPipeline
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
        # The model uses BIOES tags. Treat S as a new entity and E as its
        # continuation so that multiword entities are not split at the last word.
        class MedicalEntityPipeline(TokenClassificationPipeline):
            def get_tag(self, entity_name):
                prefix, separator, label = entity_name.partition("-")
                if separator and prefix in {"B", "I", "E", "S"}:
                    return ("B" if prefix in {"B", "S"} else "I"), label
                return super().get_tag(entity_name)

        medical_ner = MedicalEntityPipeline(
            model=AutoModelForTokenClassification.from_pretrained(
                TOPIC_NER_MODEL, trust_remote_code=False
            ),
            tokenizer=AutoTokenizer.from_pretrained(
                TOPIC_NER_MODEL, use_fast=True, trust_remote_code=False
            ),
            aggregation_strategy="first", stride=32, device=-1
        )
        encoder = SentenceTransformer(TOPIC_EMBEDDING_MODEL, trust_remote_code=False)
    except (OSError, ImportError) as error:
        LOGGER.warning("Skipping visualization 00: could not load NLP models: %s", error)
        return None

    topics = medical_topic_frequencies(projects, nlp, medical_ner, encoder)
    if topics.empty:
        LOGGER.warning("Skipping visualization 00: no medical topics passed the filters.")
        return None

    # Rank all automatically discovered topics; rare medical topics remain eligible.
    topics = topics.head(TOPIC_MAX_WORDS)
    frequencies = dict(zip(topics["Term"], topics["Weight"]))

    _, _, image_width, image_height = report_image_bounds(DEFAULT_TEMPLATE_FILE)
    cloud = WordCloud(
        width=round(1000 * image_width / image_height), height=1000,
        background_color="white", max_words=TOPIC_MAX_WORDS,
        random_state=42, collocations=False, prefer_horizontal=0.95,
        colormap="viridis", relative_scaling=0.6
    ).generate_from_frequencies(frequencies)

    fig, ax = plt.subplots(figsize=(12, 7))
    ax.imshow(cloud, interpolation="bilinear")
    ax.set_title(tr("Medizinische Forschungsthemen", "Medical Research Topics"), loc="left", fontweight="bold")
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
) -> RenderedFigure:
    """Create a bar chart of unique project registrations per quarter."""
    counts = count_registered_projects_per_quarter(projects)
    LOGGER.info("Distinct projects per quarter:\n%s", counts.to_string())

    labels = [f"{quarter.year} Q{quarter.quarter}" for quarter in counts.index]
    figure_width = max(8, min(24, 2.5 + 0.65 * len(counts)))
    fig, ax = plt.subplots(figsize=(figure_width, 5))

    bars = ax.bar(labels, counts.to_numpy(), width=0.72)
    ax.bar_label(bars, fmt=chart_number, padding=3, fontsize=11.5)

    ax.set_title(tr("Registrierte Projekte", "Registered Projects"), loc="left", fontweight="bold")
    ax.set_xlabel(tr("Registrierungsquartal", "Registration quarter"))
    ax.set_ylabel(tr("Anzahl eindeutiger Projekte", "Distinct projects"))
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
) -> RenderedFigure:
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
            label=report_category(group),
        )
        ax.bar_label(
            bars,
            labels=[chart_number(value) if value else "" for value in values],
            padding=3,
            fontsize=9,
        )

    ax.set_title(tr("Registrierte Projekte nach Herkunft", "Registered Projects by Origin"), loc="left", fontweight="bold")
    ax.set_xlabel(tr("Registrierungsquartal", "Registration quarter"))
    ax.set_ylabel(tr("Anzahl eindeutiger Projekte", "Distinct projects"))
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
    services = SERVICE_TYPES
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


def plot_data_services_per_quarter(projects: pd.DataFrame, output_dir: Path) -> RenderedFigure:
    """Plot the total number of data services per project registration quarter."""
    counts = sum_data_services_per_quarter(projects).sum(axis=1)
    LOGGER.info("Total data services per registration quarter:\n%s", counts.to_string())

    labels = [f"{quarter.year} Q{quarter.quarter}" for quarter in counts.index]
    figure_width = max(8, min(24, 2.5 + 0.65 * len(counts)))
    fig, ax = plt.subplots(figsize=(figure_width, 5))

    bars = ax.bar(labels, counts.to_numpy(), width=0.72)
    ax.bar_label(bars, fmt=chart_number, padding=3, fontsize=11.5)

    ax.set_title(tr("Serviceleistungen", "Data Services"), loc="left", fontweight="bold")
    ax.set_xlabel(tr("Registrierungsquartal", "Registration quarter"))
    ax.set_ylabel(tr("Anzahl Serviceleistungen", "Number of data services"))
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


def plot_service_counts(
    counts: pd.DataFrame, output_dir: Path, *, title: str, xlabel: str, filename: str
) -> RenderedFigure:
    """Render grouped service counts on the supplied quarterly time axis."""
    labels = [f"{quarter.year} Q{quarter.quarter}" for quarter in counts.index]
    positions = list(range(len(labels)))
    figure_width = max(12, min(36, 2.5 + 1.4 * len(counts)))
    fig, ax = plt.subplots(figsize=(figure_width, 5))

    width = min(0.25, 0.80 / len(counts.columns))
    for index, service in enumerate(counts.columns):
        offset = (index - (len(counts.columns) - 1) / 2) * width
        values = counts[service].to_numpy()
        bars = ax.bar(
            [position + offset for position in positions],
            values,
            width=width,
            label=report_category(service),
        )
        ax.bar_label(
            bars,
            labels=[chart_number(value) if value else "" for value in values],
            padding=3,
            fontsize=8,
        )

    ax.set_title(title, loc="left", fontweight="bold")
    ax.set_xlabel(xlabel)
    ax.set_ylabel(tr("Anzahl Serviceleistungen", "Number of data services"))
    ax.set_xticks(positions, labels)
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.set_ylim(0, max(1, counts.to_numpy().max() * 1.18) if not counts.empty else 1)
    ax.set_axisbelow(True)
    ax.grid(axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper left", bbox_to_anchor=(1.01, 1), frameon=False)
    plt.setp(ax.get_xticklabels(), rotation=45, ha="right")

    return save_figure(fig, output_dir, filename)


def plot_data_services_per_quarter_by_type(projects: pd.DataFrame, output_dir: Path) -> RenderedFigure:
    """Plot service totals by project registration quarter as grouped bars."""
    counts = sum_data_services_per_quarter(projects)
    LOGGER.info("Data services per registration quarter by type:\n%s", counts.to_string())
    return plot_service_counts(
        counts, output_dir,
        title=tr("Serviceleistungen nach Typ", "Data Services by Type"),
        xlabel=tr("Registrierungsquartal", "Registration quarter"),
        filename="04_data_services_per_quarter_by_type.png",
    )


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
) -> RenderedFigure:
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
            [position + offset for position in positions], values, width=width, label=report_category(role)
        )
        ax.bar_label(
            bars, labels=[chart_number(value) if value else "" for value in values], padding=3, fontsize=9
        )

    ax.set_title(f"{tr('Beteiligte Personen', 'Unique People')} ({report_cohort(cohort)})",
                 loc="left", fontweight="bold")
    ax.set_xlabel(tr("Registrierungsquartal", "Registration quarter"))
    ax.set_ylabel(tr("Anzahl eindeutiger Personen", "Distinct people"))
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


def plot_unique_people_per_quarter_all(projects: pd.DataFrame, output_dir: Path) -> RenderedFigure:
    """Include all projects with at least one request, regardless of status or origin."""
    selection = pd.to_numeric(projects["Total Requests"], errors="coerce").gt(0)
    counts = count_unique_people_per_quarter(projects, selection)
    return plot_unique_people_per_quarter(
        counts, output_dir, "All", "05_unique_people_per_quarter_all.png"
    )


def plot_unique_people_per_quarter_completed(projects: pd.DataFrame, output_dir: Path) -> RenderedFigure:
    """Include completed projects, regardless of request count or origin."""
    selection = projects["Project Status"].astype("string").str.strip().str.casefold().eq("completed")
    counts = count_unique_people_per_quarter(projects, selection)
    return plot_unique_people_per_quarter(
        counts, output_dir, "Completed", "06_unique_people_per_quarter_completed.png"
    )


# -----------------------------------------------------------------------------
# 07 + 08 | Project lifecycle and completion duration
# -----------------------------------------------------------------------------


def prepare_lifecycle_projects(projects: pd.DataFrame) -> pd.DataFrame:
    """Prepare one snapshot record per project, with normalized dates and status."""
    columns = [PROJECT_ID_COLUMN, REGISTRATION_COLUMN, "First Received", "Last Activity",
               "Total Requests", "Open Requests", "Project Status"]
    missing = [column for column in columns if column not in projects.columns]
    if missing:
        raise ValueError(f"Missing columns: {', '.join(missing)}")

    data = projects[columns].copy()
    data[PROJECT_ID_COLUMN] = data[PROJECT_ID_COLUMN].astype("string").str.strip().str.casefold()
    valid_ids = data[PROJECT_ID_COLUMN].notna() & data[PROJECT_ID_COLUMN].ne("")
    if not valid_ids.all():
        LOGGER.warning("Skipping %d lifecycle row(s) without a project ID", (~valid_ids).sum())
    data = data.loc[valid_ids].copy()

    # Input exports are concatenated in their supplied order; the latest loaded
    # row wins for repeated project IDs. Supply overlapping snapshots oldest first.
    duplicates = data[PROJECT_ID_COLUMN].duplicated(keep="last")
    if duplicates.any():
        LOGGER.info("Using the last loaded record for %d duplicate lifecycle row(s)", duplicates.sum())
    data = data.loc[~duplicates].copy()

    for column in (REGISTRATION_COLUMN, "First Received", "Last Activity"):
        data[column] = pd.to_datetime(
            data[column], format="mixed", dayfirst=True, errors="coerce"
        ).dt.normalize()
    for column in ("Total Requests", "Open Requests"):
        data[column] = pd.to_numeric(data[column], errors="coerce")
    data["Project Status"] = data["Project Status"].astype("string").str.strip().str.casefold()
    data["Quarter"] = data[REGISTRATION_COLUMN].dt.to_period("Q")
    invalid = data["Quarter"].isna()
    if invalid.any():
        LOGGER.warning("Skipping %d lifecycle project(s) without a valid registration date", invalid.sum())
    return data.loc[~invalid].copy()


def lifecycle_quarters(data: pd.DataFrame) -> pd.PeriodIndex:
    """Include every registration quarter, even without qualifying projects."""
    if data.empty:
        raise ValueError("No projects with a valid ID and registration date found.")
    return pd.period_range(data["Quarter"].min(), data["Quarter"].max(), freq="Q", name="Quarter")


def count_project_status_per_quarter(projects: pd.DataFrame, as_of: pd.Timestamp) -> pd.DataFrame:
    """Count lifecycle categories; awaiting-request projects need no requests."""
    data = prepare_lifecycle_projects(projects)
    quarters = lifecycle_quarters(data)
    requested = data["Total Requests"].gt(0).fillna(False)
    status = data["Project Status"]
    completed = requested & status.eq("completed").fillna(False)
    ghost = status.eq("awaiting request").fillna(False)
    other = requested & status.notna() & status.ne("") & ~completed & ~ghost

    cutoff = as_of.normalize() - pd.DateOffset(months=3)
    last = data["Last Activity"]
    first = data["First Received"]
    valid_activity = last.notna() & last.le(as_of.normalize()) & (first.isna() | last.ge(first))
    stale = other & valid_activity & last.lt(cutoff)
    ongoing = other & ~stale
    unknown_activity = other & ~valid_activity
    if unknown_activity.any():
        LOGGER.warning("Cannot assess staleness for %d project(s) with missing or inconsistent activity dates; counting as Ongoing",
                       unknown_activity.sum())
    inconsistent = completed & data["Open Requests"].gt(0)
    if inconsistent.any():
        LOGGER.warning("%d completed project(s) still report open requests; using Project Status as authoritative",
                       inconsistent.sum())

    counts = pd.DataFrame(index=quarters)
    for label, selection in (
        ("Completed", completed),
        ("Ghost", ghost),
        ("Stale", stale),
        ("Ongoing", ongoing),
    ):
        counts[label] = data.loc[selection.fillna(False)].groupby("Quarter").size().reindex(quarters, fill_value=0)
    return counts


def plot_project_status_per_quarter(
    projects: pd.DataFrame, output_dir: Path, *, as_of: pd.Timestamp
) -> RenderedFigure:
    """Plot current lifecycle categories by registration cohort, not historical status."""
    counts = count_project_status_per_quarter(projects, as_of)
    LOGGER.info("Project lifecycle per registration quarter (as of %s):\n%s", as_of.date(), counts.to_string())

    labels = [f"{quarter.year} Q{quarter.quarter}" for quarter in counts.index]
    positions = list(range(len(labels)))
    fig, ax = plt.subplots(figsize=(max(10, min(30, 2.5 + 1.05 * len(counts))), 5))
    width = 0.20
    for index, category in enumerate(counts.columns):
        offset = (index - (len(counts.columns) - 1) / 2) * width
        values = counts[category].to_numpy()
        bars = ax.bar([position + offset for position in positions], values, width=width, label=report_category(category))
        ax.bar_label(bars, labels=[chart_number(value) if value else "" for value in values], padding=3, fontsize=9)

    ax.set_title(tr("Projektstatus", "Project Status"), loc="left", fontweight="bold")
    ax.set_xlabel(tr("Registrierungsquartal", "Registration quarter"))
    ax.set_ylabel(tr("Anzahl eindeutiger Projekte", "Distinct projects"))
    ax.set_xticks(positions, labels)
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.set_ylim(0, max(1, counts.to_numpy().max() * 1.18))
    ax.set_axisbelow(True)
    ax.grid(axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper left", bbox_to_anchor=(1.01, 1), frameon=False)
    plt.setp(ax.get_xticklabels(), rotation=45, ha="right")
    return save_figure(fig, output_dir, "07_project_status_per_quarter.png")


def completed_project_durations_per_quarter(projects: pd.DataFrame) -> tuple[pd.PeriodIndex, pd.Series]:
    """Return elapsed calendar days for completed projects with requests and valid dates."""
    data = prepare_lifecycle_projects(projects)
    quarters = lifecycle_quarters(data)
    completed = data["Project Status"].eq("completed").fillna(False)
    data = data.loc[completed & data["Total Requests"].gt(0)].copy()
    duration = (data["Last Activity"] - data["First Received"]).dt.days
    valid = duration.notna() & duration.ge(0)
    if not valid.all():
        LOGGER.warning("Excluding %d completed project(s) with missing or reversed start/end dates", (~valid).sum())
    durations = pd.Series(duration.loc[valid].astype(int).to_numpy(),
                          index=pd.PeriodIndex(data.loc[valid, "Quarter"], name="Quarter"),
                          name="Duration (days)", dtype=int)
    return quarters, durations


def plot_quarterly_duration_boxplots(
    quarters: pd.PeriodIndex, durations: pd.Series, output_dir: Path, *,
    title: str, xlabel: str, ylabel: str, empty_message: str, filename: str,
) -> RenderedFigure:
    """Render duration distributions with median labels and a 730-day display limit."""
    groups = {quarter: group.to_list() for quarter, group in durations.groupby(level=0)}
    samples = [groups.get(quarter, []) for quarter in quarters]
    stats = pd.DataFrame(index=quarters)
    grouped = durations.groupby(level=0)
    stats["Count"] = grouped.size().reindex(quarters, fill_value=0)
    stats["Median days"] = grouped.median().reindex(quarters)
    stats["Mean days"] = grouped.mean().reindex(quarters)
    stats["Q1 days"] = grouped.quantile(0.25).reindex(quarters)
    stats["Q3 days"] = grouped.quantile(0.75).reindex(quarters)
    stats["Min days"] = grouped.min().reindex(quarters)
    stats["Max days"] = grouped.max().reindex(quarters)
    LOGGER.info("%s:\n%s", title, stats.to_string())

    positions = list(range(len(quarters)))
    labels = [f"{quarter.year} Q{quarter.quarter}\n(n={len(values)})"
              for quarter, values in zip(quarters, samples)]
    fig, ax = plt.subplots(figsize=(max(10, min(30, 2.5 + 0.85 * len(quarters))), 5.5))
    nonempty = [(position, values) for position, values in zip(positions, samples) if values]
    if nonempty:
        boxes = ax.boxplot([values for _, values in nonempty], positions=[position for position, _ in nonempty],
                   widths=0.5, manage_ticks=False, showfliers=False, patch_artist=True,
                   boxprops={"facecolor": "C0", "alpha": 0.20, "edgecolor": "C0"},
                   medianprops={"color": "C1", "linewidth": 2},
                   whiskerprops={"color": "C0"}, capprops={"color": "C0"})
        # Label the actual median above each upper whisker. If the boxplot
        # extends beyond the visible range, keep the label at the top.
        for index, (position, _) in enumerate(nonempty):
            median = stats.loc[quarters[position], "Median days"]
            whisker_top = max(boxes["whiskers"][2 * index + 1].get_ydata())
            label_y = min(float(whisker_top) + 10, 690)
            ax.text(
                position, label_y, chart_number(median),
                ha="center", va="bottom", fontsize=9, fontweight="bold", color="C1",
            )
    else:
        ax.text(0.5, 0.5, empty_message, transform=ax.transAxes,
                ha="center", va="center")

    ax.set_title(title, loc="left", fontweight="bold")
    ax.set_xlabel(xlabel)
    ax.set_ylabel(ylabel)
    ax.set_xticks(positions, labels)
    ax.set_xlim(-0.5, max(0.5, len(quarters) - 0.5))
    # Limit only the visible range, not the underlying duration statistics.
    ax.set_ylim(0, 365 * 2)
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    ax.set_axisbelow(True)
    ax.grid(axis="y", alpha=0.25)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.setp(ax.get_xticklabels(), rotation=45, ha="right")
    return save_figure(fig, output_dir, filename)


def plot_completed_project_duration_per_quarter(projects: pd.DataFrame, output_dir: Path) -> RenderedFigure:
    """Show duration distributions as boxplots with median labels."""
    quarters, durations = completed_project_durations_per_quarter(projects)
    return plot_quarterly_duration_boxplots(
        quarters, durations, output_dir,
        title=tr("Laufzeit abgeschlossener Projekte", "Duration of Completed Projects"),
        xlabel=tr("Registrierungsquartal (n = Projekte mit gültiger Laufzeit)",
                  "Registration quarter (n = projects with valid duration)"),
        ylabel=tr("Erste Anfrage bis letzte Aktivität (Tage)", "First Received to Last Activity (days)"),
        empty_message=tr("Keine abgeschlossenen Projekte mit gültiger Laufzeit",
                         "No completed projects with valid duration"),
        filename="08_completed_project_duration_per_quarter.png",
    )


# -----------------------------------------------------------------------------
# 09 | Overview summary
# -----------------------------------------------------------------------------


def summarize_overview_metric(
    series: pd.Series, quarters: pd.PeriodIndex, direction: int = 0,
    *, per_project: bool = False,
) -> dict[str, object]:
    """Summarize totals and means over all, <=2025, and 2026 registration cohorts.

    Count metrics are averaged per observed calendar quarter (including empty
    quarters). Duration metrics are averaged per completed project.
    Direction indicates whether an increase is desirable (+1), undesirable (-1),
    or merely descriptive (0).
    """
    if not isinstance(series.index, pd.PeriodIndex):
        raise ValueError("Overview metrics require a quarterly PeriodIndex.")

    data = series.astype(float)
    if not per_project:
        data = data.reindex(quarters, fill_value=0)

    periods = (quarters, quarters[quarters.year <= 2025], quarters[quarters.year == 2026])
    values = []
    means = []
    for period in periods:
        if len(period) == 0:
            values.append(float("nan"))
            means.append(float("nan"))
            continue
        subset = data.loc[data.index.isin(period)].dropna()
        values.append(float(subset.sum()))
        means.append(float(subset.mean()) if not subset.empty else float("nan"))

    before, current = means[1], means[2]
    tone = "neutral"
    trend = tr("k. A.", "n/a")
    if pd.notna(before) and pd.notna(current):
        diff = current - before
        if abs(diff) < 1e-9:
            trend = "0%"
        else:
            arrow = "↑" if diff > 0 else "↓"
            trend = f"{arrow} {(diff / before) * 100:+.0f}%" if before else f"{arrow} {tr('neu', 'new')}"
            if direction:
                tone = "good" if direction * diff > 0 else "bad"

    return {"sums": values, "means": means, "trend": trend, "tone": tone}


def build_overview_summary_rows(
    projects: pd.DataFrame, as_of: pd.Timestamp
) -> tuple[pd.PeriodIndex, list[dict[str, object]]]:
    """Reuse the underlying calculations of visualizations 01–08."""
    registered = count_registered_projects_per_quarter(projects)
    origin = count_registered_projects_per_quarter_by_origin(projects)
    services = sum_data_services_per_quarter(projects)
    requested = pd.to_numeric(projects["Total Requests"], errors="coerce").gt(0)
    completed = projects["Project Status"].astype("string").str.strip().str.casefold().eq("completed")
    people_all = count_unique_people_per_quarter(projects, requested)
    people_completed = count_unique_people_per_quarter(projects, completed)
    lifecycle = count_project_status_per_quarter(projects, as_of)
    duration_quarters, durations = completed_project_durations_per_quarter(projects)

    # Align all count metrics to the same calendar span.
    indices = [
        registered.index, origin.index, services.index, people_all.index,
        people_completed.index, lifecycle.index, duration_quarters,
    ]
    quarters = pd.period_range(
        min(index.min() for index in indices),
        max(index.max() for index in indices),
        freq="Q", name="Quarter",
    )

    rows = []

    def add(group, label, series, direction=0, *, per_project=False):
        rows.append({
            "group": group,
            "label": label,
            "per_project": per_project,
            **summarize_overview_metric(
                series, quarters, direction, per_project=per_project
            ),
        })

    # 01–02: All is identical to the overall registration count.
    add("Projects", tr("Registrierte Projekte (alle)", "Registered projects (All)"), registered, 1)
    for category in ("Local", "FDPG"):
        add("Projects", f"{tr('Registrierte Projekte', 'Registered projects')} ({report_category(category)})",
            origin[category], 1)

    # 03–04: total and separate service types.
    add("Data services", tr("Serviceleistungen (gesamt)", "Data services (Total)"), services.sum(axis=1), 1)
    for service in services.columns:
        add("Data services", f"{tr('Serviceleistungen', 'Data services')}: {report_category(service)}",
            services[service], 1)

    # 05–06: sum the quarterly distinct-person counts, not a global union.
    for category, data in (("All", people_all), ("Completed", people_completed)):
        for role in data.columns:
            add(f"People ({category})", f"{report_category(role)} ({report_category(category)})",
                data[role], 1)

    # 07: more ongoing projects are not unambiguously good or bad.
    directions = {"Completed": 1, "Ghost": -1, "Stale": -1, "Ongoing": 0}
    for status in lifecycle.columns:
        add("Lifecycle", f"{tr('Projekte', 'Projects')}: {report_category(status)}",
            lifecycle[status], directions.get(status, 0))

    # 08: pool original project-level durations, not boxplot medians.
    add("Duration", tr("Projektlaufzeit (Tage)", "Completion duration (days)"),
        durations, -1, per_project=True)
    return quarters, rows


def format_overview_value(value: float, *, average: bool = False) -> str:
    """Format counts and averages; distinguish unavailable data from zero."""
    if pd.isna(value):
        return "—"
    return localize_number(f"{value:,.1f}" if average else f"{value:,.0f}")


def plot_overview_summary(
    projects: pd.DataFrame, output_dir: Path, *, as_of: pd.Timestamp
) -> RenderedFigure:
    """Create a PNG overview of the numeric metrics and their trends."""
    _, rows = build_overview_summary_rows(projects, as_of)
    headers = [
        tr("Kennzahl", "Metric"), tr("Summe ges.", "Sum All"),
        tr("Summe ≤ 2025", "Sum ≤ 2025"), tr("Summe 2026", "Sum 2026"),
        tr("Ø/Quartal\ngesamt", "Avg/quarter\nAll"),
        tr("Ø/Quartal\n≤ 2025", "Avg/quarter\n≤ 2025"),
        tr("Ø/Quartal\n2026", "Avg/quarter\n2026"),
        tr("Trend 2026\nvs. ≤ 2025", "2026 trend\nvs. ≤ 2025"),
    ]
    cells = []
    for row in rows:
        cells.append([
            tr("Projektlaufzeit (Tage, Ø je Projekt)", "Duration (days, avg/project)")
            if row["per_project"] else row["label"],
            *(format_overview_value(value) for value in row["sums"]),
            *(format_overview_value(value, average=True) for value in row["means"]),
            row["trend"],
        ])

    fig, ax = plt.subplots(figsize=(17, max(8, 2.6 + 0.36 * len(rows))))
    fig.patch.set_facecolor("white")
    ax.axis("off")
    ax.set_title(
        tr("Nutzungstrends", "Usage Trends"),
        loc="left", fontsize=18, fontweight="bold", color="#16324A", pad=18,
    )
    table = ax.table(
        cellText=cells, colLabels=headers, cellLoc="right", colLoc="center",
        colWidths=[0.30, 0.09, 0.09, 0.09, 0.09, 0.09, 0.09, 0.16],
        bbox=[0, 0.01, 1, 0.98],
    )
    table.auto_set_font_size(False)
    table.set_fontsize(10)

    trend_colors = {
        "good": ("#E7F2E9", "#235E39"),
        "bad": ("#F9E8E7", "#A03936"),
        "neutral": ("#EDF1F5", "#475569"),
    }
    previous_group = None
    group_index = -1
    for i, row in enumerate(rows, start=1):
        new_group = row["group"] != previous_group
        if new_group:
            group_index += 1
        previous_group = row["group"]
        background = "#FFFFFF" if group_index % 2 == 0 else "#F2F6F9"
        for j in range(len(headers)):
            cell = table[i, j]
            cell.set_facecolor(background)
            cell.set_edgecolor("#CDD8E2" if new_group else "#E4EAF0")
            cell.set_linewidth(0.7 if new_group else 0.35)
            cell.PAD = 0.045
            cell.set_text_props(color="#16324A")
            if j == 0:
                cell.set_text_props(ha="left", weight="bold" if new_group else "normal")
            elif j in (3, 6):
                cell.set_text_props(weight="bold")
        trend_cell = table[i, len(headers) - 1]
        fill, foreground = trend_colors[row["tone"]]
        trend_cell.set_facecolor(fill)
        trend_cell.set_text_props(color=foreground, ha="center", weight="bold")

    for j in range(len(headers)):
        cell = table[0, j]
        cell.set_height(cell.get_height() * 1.8)
        cell.PAD = 0.035
        cell.set_facecolor("#23435E")
        cell.set_edgecolor("#FFFFFF")
        cell.set_linewidth(0.5)
        cell.set_text_props(color="white", weight="bold", ha="left" if j == 0 else "center")

    return save_figure(fig, output_dir, "09_overview_summary.png")


# -----------------------------------------------------------------------------
# 10 | Email domain distribution
# -----------------------------------------------------------------------------


def count_unique_email_domains(projects: pd.DataFrame) -> pd.Series:
    """Count globally unique PI/team email addresses by exact domain."""
    columns = ["Principal Investigator", "Project Team"]
    missing = [column for column in columns if column not in projects.columns]
    if missing:
        raise ValueError(f"Missing columns: {', '.join(missing)}")

    addresses = {
        address
        for column in columns
        for cell in projects[column]
        for address in extract_email_addresses(cell)
    }
    counts = {"@charite.de": 0, "@bih-charite.de": 0, "Other": 0}
    for address in addresses:
        domain = "@" + address.rsplit("@", 1)[-1].casefold()
        counts[domain if domain in ("@charite.de", "@bih-charite.de") else "Other"] += 1

    return pd.Series(counts, dtype=int, name="Unique email addresses")


def plot_unique_email_domains(projects: pd.DataFrame, output_dir: Path) -> RenderedFigure:
    """Plot the overall percentage distribution of unique PI/team email addresses."""
    counts = count_unique_email_domains(projects)
    total = int(counts.sum())
    LOGGER.info("Unique email addresses by domain (n=%d):\n%s", total, counts.to_string())

    fig, ax = plt.subplots(figsize=(12, 5))
    ax.set_title(
        tr("E-Mail-Domänen der Projektbeteiligten", "Email Domains of Project Participants"),
        loc="left", fontweight="bold",
    )

    if not total:
        ax.text(
            0.5, 0.5,
            tr("Keine gültigen E-Mail-Adressen vorhanden", "No valid email addresses available"),
            transform=ax.transAxes, ha="center", va="center", fontsize=15,
        )
        ax.axis("off")
    else:
        shares = counts * (100.0 / total)
        labels = ["@charite.de", "@bih-charite.de", tr("Andere", "Other")]
        bars = ax.bar(labels, shares.to_numpy(), width=0.55)
        ax.bar_label(
            bars,
            labels=[localize_number(f"{share:.1f}") + " %" for share in shares],
            padding=4, fontsize=12, fontweight="bold",
        )
        ax.set_ylabel(tr("Anteil eindeutiger E-Mail-Adressen (%)",
                         "Share of unique email addresses (%)"))
        ax.set_xlabel(
            tr("Projektleitung + Team", "PIs + Team Members")
            + f" (n = {localize_number(f'{total:,}')})"
        )
        ax.set_yticks(range(0, 101, 20))
        # Headroom for labels; the percentages themselves are bounded by 100.
        ax.set_ylim(0, 110)
        ax.set_axisbelow(True)
        ax.grid(axis="y", alpha=0.25)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

    return save_figure(fig, output_dir, "10_unique_email_domains.png")


# -----------------------------------------------------------------------------
# 11–13 | Request-level service analyses (Created quarter)
# -----------------------------------------------------------------------------


def service_request_quarters(requests: pd.DataFrame) -> pd.PeriodIndex:
    """Return all calendar quarters covered by the prepared Quarter column."""
    if requests.empty:
        return pd.PeriodIndex([], freq="Q", name="Quarter")
    return pd.period_range(requests["Quarter"].min(), requests["Quarter"].max(), freq="Q", name="Quarter")


def count_service_requests_by_type(requests: pd.DataFrame) -> pd.DataFrame:
    """Count individual requests by service type and the prepared quarter."""
    quarters = service_request_quarters(requests)
    types = list(SERVICE_TYPES)
    for category in ("Unspecified", "Other service"):
        if requests["Service Type"].eq(category).any():
            types.append(category)
    counts = pd.DataFrame(index=quarters)
    for service in types:
        counts[service] = (
            requests.loc[requests["Service Type"].eq(service)]
            .groupby("Quarter").size().reindex(quarters, fill_value=0)
        )
    return counts


def plot_service_requests_by_type(requests: pd.DataFrame, output_dir: Path) -> RenderedFigure:
    """Plot requests by their own creation date instead of project registration."""
    counts = count_service_requests_by_type(requests)
    LOGGER.info("Service requests by creation quarter and type:\n%s", counts.to_string())
    return plot_service_counts(
        counts, output_dir,
        title=tr("Serviceleistungen nach Typ (2)", "Data Services by Type (2)"),
        xlabel=tr("Erstellungsquartal", "Creation quarter"),
        filename="11_service_requests_per_quarter_by_type.png",
    )


def service_request_completed_mask(requests: pd.DataFrame) -> pd.Series:
    """Use explicit request status, falling back to a valid closure date if unknown."""
    status = requests["Request Status"]
    closed = status.eq("closed").fillna(False)
    opened = status.eq("open").fillna(False)
    valid_end = requests["Closed"].notna() & requests["Closed"].ge(requests["Created"])
    return closed | (~opened & valid_end)


def completed_service_durations_per_quarter(requests: pd.DataFrame) -> tuple[pd.PeriodIndex, pd.Series]:
    """Return elapsed calendar days between creation and closure of completed requests."""
    quarters = service_request_quarters(requests)
    completed = requests.loc[service_request_completed_mask(requests)]
    duration = (completed["Closed"] - completed["Created"]).dt.days
    valid = duration.notna() & duration.ge(0)
    if not valid.all():
        LOGGER.warning(
            "Excluding %d completed service request(s) with missing or reversed dates",
            (~valid).sum(),
        )
    durations = pd.Series(
        duration.loc[valid].astype(int).to_numpy(),
        index=pd.PeriodIndex(completed.loc[valid, "Quarter"], name="Quarter"),
        name="Duration (days)", dtype=int,
    )
    return quarters, durations


def plot_completed_service_duration_per_quarter(
    requests: pd.DataFrame, output_dir: Path
) -> RenderedFigure:
    """Show completed service duration distributions by creation quarter."""
    quarters, durations = completed_service_durations_per_quarter(requests)
    return plot_quarterly_duration_boxplots(
        quarters, durations, output_dir,
        title=tr("Laufzeit abgeschlossener Serviceleistungen", "Duration of Completed Services"),
        xlabel=tr("Erstellungsquartal (n = Serviceleistungen mit gültiger Laufzeit)",
                  "Creation quarter (n = services with valid duration)"),
        ylabel=tr("Erstellung bis Abschluss (Tage)", "Created to Closed (days)"),
        empty_message=tr("Keine abgeschlossenen Serviceleistungen mit gültiger Laufzeit",
                         "No completed services with valid duration"),
        filename="12_completed_service_duration_per_quarter.png",
    )


def count_service_request_status_per_quarter(
    requests: pd.DataFrame, as_of: pd.Timestamp
) -> pd.DataFrame:
    """Count current service status by creation cohort.

    Open requests older than three calendar months are considered stale.
    The export has no last-activity date, so Created is the age proxy.
    """
    quarters = service_request_quarters(requests)
    completed = service_request_completed_mask(requests)
    status = requests["Request Status"]
    opened = status.eq("open").fillna(False)
    cutoff = as_of.normalize() - pd.DateOffset(months=3)
    stale = opened & requests["Created"].lt(cutoff)
    ongoing = opened & ~stale

    conflicting = (
        (opened & requests["Closed"].notna())
        | (status.eq("closed").fillna(False) & requests["Closed"].isna())
        | (requests["Closed"].notna() & requests["Closed"].lt(requests["Created"]))
    )
    if conflicting.any():
        LOGGER.warning(
            "%d service request(s) have inconsistent closure dates; explicit Open/Closed status takes precedence",
            conflicting.sum(),
        )
    unknown = ~(completed | stale | ongoing)
    if unknown.any():
        LOGGER.warning("Skipping %d service request(s) with indeterminate status", unknown.sum())

    counts = pd.DataFrame(index=quarters)
    for label, selection in (("Completed", completed), ("Stale", stale), ("Ongoing", ongoing)):
        counts[label] = requests.loc[selection].groupby("Quarter").size().reindex(quarters, fill_value=0)
    return counts


def plot_service_request_status_per_quarter(
    requests: pd.DataFrame, output_dir: Path, *, as_of: pd.Timestamp
) -> RenderedFigure:
    """Plot current service request status by creation quarter."""
    counts = count_service_request_status_per_quarter(requests, as_of)
    LOGGER.info("Service request status by creation quarter (as of %s):\n%s", as_of.date(), counts.to_string())
    return plot_service_counts(
        counts, output_dir,
        title=tr("Serviceleistungsstatus", "Service Request Status"),
        xlabel=tr("Erstellungsquartal", "Creation quarter"),
        filename="13_service_request_status_per_quarter.png",
    )


# -----------------------------------------------------------------------------
# 14 | Time to first service
# -----------------------------------------------------------------------------


def time_to_first_service_per_quarter(
    requests: pd.DataFrame, projects: pd.DataFrame
) -> tuple[pd.PeriodIndex, pd.Series]:
    """Measure days from project registration to the first valid service closure."""
    quarters = count_registered_projects_per_quarter(projects).index
    completed = requests.loc[service_request_completed_mask(requests), [
        PROJECT_ID_COLUMN, "Project Registered", "Created", "Closed",
    ]].copy()
    completed["_project_key"] = completed[PROJECT_ID_COLUMN].astype("string").str.strip().str.casefold()
    valid = (
        completed["_project_key"].notna()
        & completed["_project_key"].ne("").fillna(False)
        & completed["Project Registered"].notna()
        & completed["Closed"].notna()
        & completed["Closed"].ge(completed["Created"])
        & completed["Closed"].ge(completed["Project Registered"])
    )
    if not valid.all():
        LOGGER.warning(
            "Excluding %d completed service request(s) without a valid linked project or closure date",
            (~valid).sum(),
        )

    # Only one observation per project, regardless of how many requests closed.
    first = completed.loc[valid].groupby("_project_key").agg(
        Registered=("Project Registered", "first"),
        FirstClosed=("Closed", "min"),
    )
    days = (first["FirstClosed"] - first["Registered"]).dt.days
    durations = pd.Series(
        days.astype(int).to_numpy(),
        index=pd.PeriodIndex(first["Registered"].dt.to_period("Q"), name="Quarter"),
        name="Duration (days)", dtype=int,
    )
    return quarters, durations


def plot_time_to_first_service_per_quarter(
    requests: pd.DataFrame, output_dir: Path, *, projects: pd.DataFrame
) -> RenderedFigure:
    """Show project-level time to the first completed service by registration quarter."""
    quarters, durations = time_to_first_service_per_quarter(requests, projects)
    return plot_quarterly_duration_boxplots(
        quarters, durations, output_dir,
        title=tr("Zeit bis zur ersten Serviceleistung", "Time to first service"),
        xlabel=tr("Registrierungsquartal (n = Projekte mit abgeschlossener Serviceleistung)",
                  "Registration quarter (n = projects with a completed service)"),
        ylabel=tr("Registrierung bis erster Serviceabschluss (Tage)",
                  "Registration to first service closure (days)"),
        empty_message=tr("Keine Projekte mit gültiger Laufzeit bis zur ersten Serviceleistung",
                         "No projects with valid time to first service"),
        filename="14_time_to_first_service_per_quarter.png",
    )


# -----------------------------------------------------------------------------
# 15 | Completed service requests by closure quarter and type
# -----------------------------------------------------------------------------


def count_completed_service_requests_by_type(requests: pd.DataFrame) -> pd.DataFrame:
    """Count explicitly closed service requests in their actual closure quarter."""
    closed = requests["Request Status"].eq("closed").fillna(False)
    valid = requests["Closed"].notna()
    if (closed & ~valid).any():
        LOGGER.warning(
            "Excluding %d closed service request(s) without a valid Closed date from figure 15",
            (closed & ~valid).sum(),
        )
    data = requests.loc[closed & valid].copy()
    data["Quarter"] = data["Closed"].dt.to_period("Q")
    return count_service_requests_by_type(data)


def plot_completed_service_requests_by_type(
    requests: pd.DataFrame, output_dir: Path
) -> RenderedFigure:
    """Show completed service counts by actual closure quarter and service type."""
    counts = count_completed_service_requests_by_type(requests)
    LOGGER.info("Completed service requests by closure quarter and type:\n%s", counts.to_string())
    return plot_service_counts(
        counts, output_dir,
        title=tr("Abgeschlossene Serviceleistungen nach Typ", "Completed Data Services by Type"),
        xlabel=tr("Abschlussquartal", "Closure quarter"),
        filename="15_completed_service_requests_per_quarter_by_type.png",
    )


# -----------------------------------------------------------------------------
# PowerPoint report
# -----------------------------------------------------------------------------


def create_powerpoint_report(figures: Sequence[RenderedFigure], output_dir: Path) -> Path:
    """Duplicate the template slide and replace its Image rectangle on each slide."""
    if not figures:
        raise ValueError("No visualizations were generated.")

    presentation = open_report_template(DEFAULT_TEMPLATE_FILE)
    prototype = presentation.slides[0]
    layout = prototype.slide_layout
    prototype_shapes = [deepcopy(shape._element) for shape in prototype.shapes]
    bounds = report_image_bounds(DEFAULT_TEMPLATE_FILE)

    # This template contains only local shapes and inherited master/layout artwork.
    # Reject unexpected slide-level relationship references rather than copying
    # a shape whose image, chart or hyperlink relationship would be invalid.
    rel_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    if any(
        name.startswith(rel_ns)
        for element in prototype_shapes for node in element.iter() for name in node.attrib
    ):
        raise ValueError("Template slide shapes must not contain external slide relationships.")

    for index, figure in enumerate(figures, start=1):
        if index == 1:
            slide = prototype
        else:
            slide = presentation.slides.add_slide(layout)
            # Copy the actual example slide's shapes, including its title,
            # footer and slide-number placeholders, preserving their styling.
            for shape in list(slide.shapes):
                shape._element.getparent().remove(shape._element)
            for element in prototype_shapes:
                slide.shapes._spTree.insert_element_before(deepcopy(element), "p:extLst")

        title = slide.shapes.title
        paragraph = title.text_frame.paragraphs[0]
        if paragraph.runs:
            paragraph.runs[0].text = figure.title
            for run in paragraph.runs[1:]:
                run.text = ""
        else:
            paragraph.add_run().text = figure.title
        for paragraph in title.text_frame.paragraphs[1:]:
            paragraph.clear()
        title.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE

        for field in slide._element.xpath('.//a:fld[@type="slidenum"]/a:t'):
            field.text = str(index)

        marker = report_image_placeholder(slide)
        # Exact rectangle bounds; no cropping or arbitrary offsets.
        picture = slide.shapes.add_picture(BytesIO(figure.report_png), *bounds)
        picture.name = figure.path.stem
        marker._element.addprevious(picture._element)
        marker._element.getparent().remove(marker._element)

    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / "report.pptx"
    presentation.save(str(output_path))
    LOGGER.info("Saved %s with %d slides", output_path, len(figures))
    return output_path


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
        "--service-files",
        type=Path,
        nargs="+",
        default=None,
        help="One or more service request Excel files (default: configured service export, if available)",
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
    tr("", "")  # Validate the configured language before processing.

    # Read each input file once and share the data across visualizations.
    projects = load_projects(args.input_files)

    as_of = pd.Timestamp.today().normalize()
    service_files = args.service_files
    if service_files is None and DEFAULT_SERVICE_INPUT_FILE.is_file():
        service_files = [DEFAULT_SERVICE_INPUT_FILE]
    requests = load_service_requests(service_files, projects) if service_files else None
    if requests is None:
        LOGGER.warning("No service export provided or found at %s; skipping figures 11–15",
                       DEFAULT_SERVICE_INPUT_FILE)

    # Register additional visualization functions here.
    visualizations = [
        plot_medical_topic_wordcloud,
        plot_registered_projects_per_quarter,
        plot_registered_projects_per_quarter_by_origin,
        plot_data_services_per_quarter,
        plot_data_services_per_quarter_by_type,
        plot_unique_people_per_quarter_all,
        plot_unique_people_per_quarter_completed,
        partial(plot_project_status_per_quarter, as_of=as_of),
        plot_completed_project_duration_per_quarter,
        partial(plot_overview_summary, as_of=as_of),
        plot_unique_email_domains,
    ]

    figures: list[RenderedFigure] = []
    for visualize in visualizations:
        figure = visualize(projects, args.output_dir)
        if figure is not None:
            figures.append(figure)

    expected = len(visualizations)
    if requests is not None:
        created_requests = requests.loc[requests["Quarter"].notna()].copy()
        service_visualizations = [
            plot_service_requests_by_type,
            plot_completed_service_duration_per_quarter,
            partial(plot_service_request_status_per_quarter, as_of=as_of),
            partial(plot_time_to_first_service_per_quarter, projects=projects),
        ]
        expected += len(service_visualizations) + 1
        for visualize in service_visualizations:
            figures.append(visualize(created_requests, args.output_dir))
        figures.append(plot_completed_service_requests_by_type(requests, args.output_dir))

    if len(figures) != expected:
        LOGGER.warning("Only %d of %d visualizations were generated; report includes available results only",
                       len(figures), expected)
    create_powerpoint_report(figures, args.output_dir)


if __name__ == "__main__":
    main()
