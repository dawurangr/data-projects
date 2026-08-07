"""Portfolio research-security form and PubMed review automation.

This script extracts answers from two Government of Canada research-security
PDF forms, evaluates whether required questions were completed, creates
review-ready Excel workbooks, searches PubMed for recent publications, and
checks publication affiliations against a Named Research Organizations list.

The script preserves the spelling and accents in researcher names. Text is
normalised only inside dedicated comparison helpers used for searching and
matching. It is never globally normalised or rewritten before being exported.

Important review boundary:

* Researcher identification is name-based and may produce false positives or
  false negatives.
* Affiliation matching is conservative exact matching after limited text
  normalisation.
* Every potential match requires human review.
* This program does not make legal, compliance, national-security, funding, or
  other eligibility decisions.
"""

from __future__ import annotations

import argparse
import html
import logging
import os
import re
import sys
import unicodedata
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

from Bio import Entrez
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pypdf import PdfReader
from pypdf.errors import PdfReadError

LOGGER = logging.getLogger("research_security_automation")

# ---------------------------------------------------------------------------
# Form definitions
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class FieldSpec:
    """Definition of one field that must be read from a PDF form."""

    pdf_name: str
    label: str
    required: bool
    answer_type: str  # "text" or "choice"


@dataclass(frozen=True)
class AnswerRecord:
    """One extracted answer together with completion metadata."""

    field: FieldSpec
    value: str
    answered: bool


@dataclass(frozen=True)
class NROEntry:
    """One canonical Named Research Organization name or alias."""

    canonical_name: str
    match_name: str
    country: str


@dataclass(frozen=True)
class PublicationRecord:
    """Publication data written to the PubMed output workbook."""

    title: str
    publication_date: str
    doi: str
    all_affiliations: str
    all_authors: str
    matched_nro_affiliations: str
    review_status: str


@dataclass(frozen=True)
class RunSettings:
    """Resolved file locations and runtime options."""

    risk_input_dir: Path
    attestation_input_dir: Path
    nro_list_path: Path
    risk_output_dir: Path
    attestation_output_dir: Path
    pubmed_output_dir: Path
    manual_review_output_dir: Path
    entrez_email: str | None
    entrez_api_key: str | None
    years: int
    max_results: int
    skip_pubmed: bool


RISK_FIELDS: tuple[FieldSpec, ...] = (
    FieldSpec("FamilyName[0]", "Family name of applicant", True, "text"),
    FieldSpec("GivenName[0]", "Initial(s) of all given names of applicant", True, "text"),
    FieldSpec("institution[0]", "Grant administering institution", True, "text"),
    FieldSpec(
        "CMinerals[0]",
        "1.1 Are you working in a research area that is related to critical minerals, including critical mineral supply chains?",
        True,
        "choice",
    ),
    FieldSpec(
        "CInfrastructure[0]",
        "1.2 Are you working in a research area that is classified within one of the critical infrastructure sectors of the National Strategy for Critical Infrastructure?",
        True,
        "choice",
    ),
    FieldSpec(
        "PersonalData[0]",
        "1.3 Does this research project involve the use of personal data that could be sensitive?",
        True,
        "choice",
    ),
    FieldSpec(
        "Datasets[0]",
        "1.4 Does this research project involve the development or use of large datasets that could be sensitive?",
        True,
        "choice",
    ),
    FieldSpec(
        "ECL[0]",
        "1.5 Are you working in a research area that is related to goods or technology that are included on the Export Control List (ECL) of the Export and Import Permits Act (EIPA)?",
        True,
        "choice",
    ),
    FieldSpec(
        "Sensitive[0]",
        "1.6 Are you working in a research area that may be considered sensitive or dual-use as listed in List 1 of Annex A of the National Security Guidelines for Research Partnerships?",
        True,
        "choice",
    ),
    FieldSpec(
        "ForeignInfl[0]",
        "2.1 Are there any indications that your partner organization(s) could be subject to foreign government influence, interference, or control?",
        True,
        "choice",
    ),
    FieldSpec(
        "Unethical[0]",
        "2.2 Are there any indications that suggest a lack of transparency or unethical behaviour from your partner organization(s), that may impact the proposed research project?",
        True,
        "choice",
    ),
    FieldSpec(
        "ConfOfInt[0]",
        "2.3 Are there any indications that an individual(s) involved in the research project from your partner organization(s) could have conflicts of interest or affiliations that could lead to unauthorized knowledge transfer?",
        True,
        "choice",
    ),
    FieldSpec(
        "ResearchAccess[0]",
        "2.4 Are there any indications that as a result of this research project, your partner organization(s) will or could have access to your research institution’s Canadian facilities, networks, or assets on campus, including infrastructure that houses sensitive data?",
        True,
        "choice",
    ),
    FieldSpec("Risks[0]", "Section 3: Risk Identification", False, "text"),
    FieldSpec("Plan_Risks[0]", "Section 4: Risk Mitigation Plan", False, "text"),
)

ATTESTATION_FIELDS: tuple[FieldSpec, ...] = (
    FieldSpec("Date of attestation_af_date", "Date of attestation", True, "text"),
    FieldSpec("Last name of researcher", "Last name", True, "text"),
    FieldSpec("First name of researcher", "First name", True, "text"),
    FieldSpec("Primary affiliation of researcher", "Affiliation", True, "text"),
    FieldSpec("Email address", "Email", True, "text"),
    FieldSpec("Public profile link of researcher (optional)", "Profile link", False, "text"),
    FieldSpec("Attestation statement", "Attestation statement", True, "choice"),
)

CHOICE_VALUE_MAP: Mapping[str, str] = {
    "/0": "Yes",
    "/1": "No",
    "/2": "Unsure",
    "/Yes": "Yes",
    "/No": "No",
    "/Unsure": "Unsure",
    "/Off": "Not Answered",
    "0": "Yes",
    "1": "No",
    "2": "Unsure",
    "Yes": "Yes",
    "No": "No",
    "Unsure": "Unsure",
    "Off": "Not Answered",
}

WORKBOOK_HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
WORKBOOK_HEADER_FONT = Font(color="FFFFFF", bold=True)
WORKBOOK_SUBHEADER_FILL = PatternFill("solid", fgColor="D9EAF7")
WORKBOOK_THIN_BORDER = Border(
    left=Side(style="thin", color="B7C9D6"),
    right=Side(style="thin", color="B7C9D6"),
    top=Side(style="thin", color="B7C9D6"),
    bottom=Side(style="thin", color="B7C9D6"),
)
POTENTIAL_MATCH_FILL = PatternFill("solid", fgColor="FCE4D6")
NO_EXACT_MATCH_FILL = PatternFill("solid", fgColor="E2F0D9")

POTENTIAL_MATCH_STATUS = "Potential match - manual review required"
NO_EXACT_MATCH_STATUS = "No exact match detected"
EXCEL_FORMULA_PREFIXES = ("=", "+", "-", "@")

# ---------------------------------------------------------------------------
# General helpers
# ---------------------------------------------------------------------------


def configure_logging(level: str) -> None:
    """Configure readable console logging."""

    logging.basicConfig(
        level=getattr(logging, level.upper()),
        format="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def clean_display_text(value: Any) -> str:
    """Convert a PDF or XML value to clean display text without losing accents."""

    if value is None:
        return ""
    text = str(value)
    if text in {"None", "null"}:
        return ""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def excel_safe_string(value: Any) -> str:
    """Return display text that Excel will not interpret as a formula.

    PDF fields, PubMed records, and reference workbooks are external inputs.
    Prefixing formula-like strings with an apostrophe preserves their visible
    value while forcing Excel to store them as text.
    """

    text = clean_display_text(value)
    if text.startswith(EXCEL_FORMULA_PREFIXES):
        return f"'{text}"
    return text


def strip_markup(value: Any) -> str:
    """Remove simple XML/HTML tags returned inside PubMed text fields."""

    text = html.unescape(clean_display_text(value))
    return re.sub(r"<[^>]+>", "", text).strip()


def normalise_for_comparison(value: str, *, remove_accents: bool = False) -> str:
    """Create a comparison-only representation of text.

    This helper must never be used to create file names or exported display
    values. Its only purpose is deterministic comparisons.
    """

    text = unicodedata.normalize("NFKC", value).casefold()
    if remove_accents:
        text = "".join(
            char
            for char in unicodedata.normalize("NFKD", text)
            if not unicodedata.combining(char)
        )
    text = text.replace("\u00a0", " ")
    text = re.sub(r"\s+", " ", text)
    text = text.strip(" \t\r\n.,;:()[]{}\"'")
    return text


def safe_filename_component(value: str, fallback: str = "Unknown") -> str:
    """Return a Windows-safe file-name component while preserving Unicode."""

    value = clean_display_text(value) or fallback
    value = re.sub(r"[<>:\"/\\|?*]", "_", value)
    value = re.sub(r"\s+", " ", value).strip(" .")
    return value or fallback


def unique_path(path: Path) -> Path:
    """Avoid overwriting a file when two outputs receive the same minute stamp."""

    if not path.exists():
        return path
    counter = 2
    while True:
        candidate = path.with_name(f"{path.stem} ({counter}){path.suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def timestamp_for_filename(now: datetime | None = None) -> str:
    """Return a readable, Windows-safe timestamp."""

    current = now or datetime.now().astimezone()
    return current.strftime("%b %d %Y %Hh%M")


def daily_stamp(now: datetime | None = None) -> str:
    current = now or datetime.now().astimezone()
    return current.strftime("%b %d %Y")


def deduplicate_preserve_order(values: Iterable[str]) -> list[str]:
    seen: set[str] = set()
    output: list[str] = []
    for value in values:
        cleaned = clean_display_text(value)
        if not cleaned:
            continue
        key = normalise_for_comparison(cleaned)
        if key not in seen:
            seen.add(key)
            output.append(cleaned)
    return output


# ---------------------------------------------------------------------------
# PDF extraction and completion checks
# ---------------------------------------------------------------------------


def leaf_field_name(full_name: str) -> str:
    """Return the short field name from a fully qualified XFA/AcroForm name."""

    return full_name.rsplit(".", 1)[-1]


def extract_form_values(pdf_path: Path) -> dict[str, Any]:
    """Read all form fields from a PDF and index them by their leaf names."""

    try:
        reader = PdfReader(str(pdf_path), strict=False)
    except (PdfReadError, OSError) as exc:
        raise RuntimeError(f"Could not open PDF: {pdf_path}") from exc

    if reader.is_encrypted:
        try:
            decrypt_result = reader.decrypt("")
        except Exception as exc:  # pragma: no cover - library-specific failures
            raise RuntimeError(f"PDF is encrypted and could not be opened: {pdf_path}") from exc
        if decrypt_result == 0:
            raise RuntimeError(f"PDF is encrypted and requires a password: {pdf_path}")

    try:
        form_fields = reader.get_fields() or {}
    except Exception as exc:  # pragma: no cover - malformed PDF edge cases
        raise RuntimeError(f"Could not extract form fields from: {pdf_path}") from exc

    if not form_fields:
        raise RuntimeError(f"No fillable form fields were found in: {pdf_path}")

    leaf_values: dict[str, Any] = {}
    for full_name, field_data in form_fields.items():
        if not isinstance(field_data, Mapping):
            continue
        short_name = leaf_field_name(str(full_name))
        value = field_data.get("/V")
        if value is None:
            value = field_data.get("/DV")
        if short_name not in leaf_values or clean_display_text(value):
            leaf_values[short_name] = value

    return leaf_values


def translate_choice(value: Any) -> str:
    """Translate raw PDF button values into human-readable answers."""

    raw = clean_display_text(value)
    if not raw:
        return "Not Answered"
    if raw not in CHOICE_VALUE_MAP:
        raise ValueError(f"Unsupported PDF choice value: {raw!r}")
    return CHOICE_VALUE_MAP[raw]


def extract_answers(pdf_path: Path, field_specs: Sequence[FieldSpec]) -> list[AnswerRecord]:
    """Extract fields in a stable output order and evaluate whether each was answered."""

    raw_values = extract_form_values(pdf_path)
    missing_fields = [
        spec.pdf_name
        for spec in field_specs
        if spec.required and spec.pdf_name not in raw_values
    ]
    if missing_fields:
        missing_display = ", ".join(missing_fields)
        raise ValueError(
            "PDF form is missing required fields and may be an unsupported or "
            f"incompatible form version: {missing_display}"
        )

    results: list[AnswerRecord] = []

    for spec in field_specs:
        raw_value = raw_values.get(spec.pdf_name)
        if spec.answer_type == "choice":
            try:
                translated = translate_choice(raw_value)
            except ValueError as exc:
                raise ValueError(
                    f"PDF field {spec.pdf_name!r} contains an incompatible choice value."
                ) from exc
            answered = translated not in {"", "Not Answered", "Off"}
            display_value = translated
        else:
            display_value = clean_display_text(raw_value)
            answered = bool(display_value)
            if not answered and spec.required:
                display_value = "Not Answered"

        results.append(AnswerRecord(spec, display_value, answered))

    return results


def completion_rows(records: Sequence[AnswerRecord]) -> tuple[str, str]:
    """Return the completion level and a readable list of missing questions."""

    missing = [record.field.label for record in records if record.field.required and not record.answered]
    if missing:
        return "Incomplete: Unanswered questions.", "\n".join(missing)
    return "Complete: All required questions answered.", "None"


def answer_value(records: Sequence[AnswerRecord], pdf_name: str) -> str:
    """Find one extracted value by its original PDF field name."""

    for record in records:
        if record.field.pdf_name == pdf_name:
            return record.value
    return ""


# ---------------------------------------------------------------------------
# Named Research Organization matching
# ---------------------------------------------------------------------------


def split_aliases(value: str) -> list[str]:
    """Split aliases stored in one Excel cell without splitting names on commas."""

    return [item.strip() for item in re.split(r"[;|\n]+", value) if item.strip()]


def load_nro_list(excel_path: Path) -> list[NROEntry]:
    """Load canonical NRO names and aliases from the reference workbook."""

    if not excel_path.exists():
        raise FileNotFoundError(f"NRO list was not found: {excel_path}")

    workbook = load_workbook(excel_path, read_only=True, data_only=True)
    worksheet = workbook.active
    rows = worksheet.iter_rows(values_only=True)

    try:
        headers = next(rows)
    except StopIteration as exc:
        workbook.close()
        raise ValueError(f"NRO workbook is empty: {excel_path}") from exc

    header_lookup = {
        normalise_for_comparison(clean_display_text(header)): index
        for index, header in enumerate(headers)
        if clean_display_text(header)
    }

    required_header = normalise_for_comparison("Research Organization")
    aliases_header = normalise_for_comparison("Known alias(es)")
    country_header = normalise_for_comparison("Country")

    if required_header not in header_lookup:
        workbook.close()
        raise ValueError("NRO workbook must contain a 'Research Organization' column.")

    entries: list[NROEntry] = []
    seen: set[str] = set()

    for row in rows:
        canonical = clean_display_text(row[header_lookup[required_header]])
        if not canonical:
            continue
        aliases_value = ""
        if aliases_header in header_lookup and header_lookup[aliases_header] < len(row):
            aliases_value = clean_display_text(row[header_lookup[aliases_header]])
        country = ""
        if country_header in header_lookup and header_lookup[country_header] < len(row):
            country = clean_display_text(row[header_lookup[country_header]])

        match_names = [canonical, *split_aliases(aliases_value)]
        for match_name in match_names:
            match_key = normalise_for_comparison(match_name)
            if not match_key or match_key in seen:
                continue
            seen.add(match_key)
            entries.append(NROEntry(canonical, match_name, country))

    workbook.close()
    return entries


def affiliation_candidates(affiliation: str) -> set[str]:
    """Create exact comparison candidates from an affiliation string.

    PubMed affiliations often contain department, institution, city, and country
    in one comma-separated string. This function creates complete segments and
    short adjacent segment windows. Matching remains equality-based after text
    normalisation. It does not use fuzzy scores or unrestricted substring checks.
    """

    candidates: set[str] = set()
    for semicolon_part in re.split(r"[;\n]+", affiliation):
        semicolon_part = clean_display_text(semicolon_part)
        if not semicolon_part:
            continue

        candidates.add(normalise_for_comparison(semicolon_part))
        comma_parts = [part.strip() for part in semicolon_part.split(",") if part.strip()]
        for part in comma_parts:
            candidates.add(normalise_for_comparison(part))

        max_window = min(5, len(comma_parts))
        for width in range(2, max_window + 1):
            for start in range(len(comma_parts) - width + 1):
                combined = ", ".join(comma_parts[start : start + width])
                candidates.add(normalise_for_comparison(combined))

    return {candidate for candidate in candidates if candidate}


def exact_match_affiliations(
    affiliations: Sequence[str],
    nro_entries: Sequence[NROEntry],
) -> list[str]:
    """Return canonical NRO names matched by exact affiliation equality.

    Comparison is case-insensitive and spacing-insensitive, but it is not fuzzy.
    A canonical name or alias must equal a complete affiliation candidate.
    """

    all_candidates: set[str] = set()
    for affiliation in affiliations:
        all_candidates.update(affiliation_candidates(affiliation))

    matched: list[str] = []
    seen: set[str] = set()
    for entry in nro_entries:
        match_key = normalise_for_comparison(entry.match_name)
        canonical_key = normalise_for_comparison(entry.canonical_name)
        if match_key in all_candidates and canonical_key not in seen:
            seen.add(canonical_key)
            matched.append(entry.canonical_name)

    return matched


# ---------------------------------------------------------------------------
# PubMed search and parsing
# ---------------------------------------------------------------------------


def configure_entrez(email: str, api_key: str | None) -> None:
    """Configure Biopython's Entrez client for NCBI E-utilities."""

    Entrez.email = email
    Entrez.tool = "PortfolioResearchSecurityAutomation"
    Entrez.max_tries = 3
    Entrez.sleep_between_tries = 15
    if api_key:
        Entrez.api_key = api_key


def accentless_variant(value: str) -> str:
    """Create a search-only ASCII-equivalent variant without changing output text."""

    return "".join(
        char
        for char in unicodedata.normalize("NFKD", value)
        if not unicodedata.combining(char)
    )


def build_pubmed_author_query(first_name: str, last_name: str) -> str:
    """Build a precise author query with full-name and initial fallbacks."""

    first = clean_display_text(first_name)
    last = clean_display_text(last_name)
    if not first or not last:
        raise ValueError("Both first and last name are required for a PubMed search.")

    last_variants = deduplicate_preserve_order([last, accentless_variant(last)])
    initial = first[0]
    terms: list[str] = []
    for last_variant in last_variants:
        terms.append(f'"{last_variant} {first}"[fau]')
        terms.append(f'"{last_variant} {initial}"[au]')
    return " OR ".join(f"({term})" for term in terms)


def search_pubmed(
    first_name: str,
    last_name: str,
    *,
    years: int,
    max_results: int,
) -> list[str]:
    """Search PubMed for recent records associated with the researcher name."""

    current = datetime.now().astimezone().date()
    start_year = current.year - years
    term = build_pubmed_author_query(first_name, last_name)

    LOGGER.info("Searching PubMed for %s %s", first_name, last_name)
    with Entrez.esearch(
        db="pubmed",
        term=term,
        retmax=max_results,
        sort="pub date",
        datetype="pdat",
        mindate=f"{start_year}/01/01",
        maxdate=current.strftime("%Y/%m/%d"),
    ) as handle:
        record = Entrez.read(handle)

    return [str(item) for item in record.get("IdList", [])]


def author_matches_researcher(author: Mapping[str, Any], first_name: str, last_name: str) -> bool:
    """Confirm that a PubMed author node matches the requested researcher."""

    record_last = clean_display_text(author.get("LastName"))
    if not record_last:
        return False

    requested_last = normalise_for_comparison(last_name, remove_accents=True)
    record_last_key = normalise_for_comparison(record_last, remove_accents=True)
    if requested_last != record_last_key:
        return False

    requested_first = normalise_for_comparison(first_name, remove_accents=True)
    record_fore_name = clean_display_text(author.get("ForeName"))
    if record_fore_name:
        record_first = normalise_for_comparison(record_fore_name, remove_accents=True)
        if record_first == requested_first:
            return True
        return record_first.startswith(
            (requested_first + " ", requested_first + "-")
        )

    initials = normalise_for_comparison(clean_display_text(author.get("Initials")))
    return bool(initials and requested_first and initials[0] == requested_first[0])


def extract_publication_date(article: Mapping[str, Any]) -> str:
    """Extract the best available PubMed publication date."""

    article_node = article.get("MedlineCitation", {}).get("Article", {})
    article_dates = article_node.get("ArticleDate", [])
    if article_dates:
        date_node = article_dates[0]
        year = clean_display_text(date_node.get("Year"))
        month = clean_display_text(date_node.get("Month"))
        day = clean_display_text(date_node.get("Day"))
        return "-".join(part for part in (year, month.zfill(2), day.zfill(2)) if part)

    pub_date = (
        article_node.get("Journal", {})
        .get("JournalIssue", {})
        .get("PubDate", {})
    )
    year = clean_display_text(pub_date.get("Year"))
    month = clean_display_text(pub_date.get("Month"))
    day = clean_display_text(pub_date.get("Day"))
    if year:
        return " ".join(part for part in (year, month, day) if part)

    medline_date = clean_display_text(pub_date.get("MedlineDate"))
    return medline_date or "Not Available"


def extract_doi(article: Mapping[str, Any]) -> str:
    """Extract the DOI from PubMed article identifiers."""

    article_ids = article.get("PubmedData", {}).get("ArticleIdList", [])
    for article_id in article_ids:
        attributes = getattr(article_id, "attributes", {})
        if str(attributes.get("IdType", "")).casefold() == "doi":
            return clean_display_text(article_id)
    return "Not Available"


def parse_authors_and_affiliations(
    article: Mapping[str, Any],
) -> tuple[list[Mapping[str, Any]], list[str], list[str]]:
    """Return author nodes, display author names, and unique affiliations."""

    author_nodes = (
        article.get("MedlineCitation", {})
        .get("Article", {})
        .get("AuthorList", [])
    )

    display_authors: list[str] = []
    affiliations: list[str] = []

    for author in author_nodes:
        if not isinstance(author, Mapping):
            continue
        collective = clean_display_text(author.get("CollectiveName"))
        last_name = clean_display_text(author.get("LastName"))
        fore_name = clean_display_text(author.get("ForeName"))
        initials = clean_display_text(author.get("Initials"))

        if collective:
            display_authors.append(collective)
        elif last_name:
            display_given = fore_name or initials
            display_authors.append(f"{last_name}, {display_given}".rstrip(", "))

        for affiliation_node in author.get("AffiliationInfo", []) or []:
            if isinstance(affiliation_node, Mapping):
                affiliation = clean_display_text(affiliation_node.get("Affiliation"))
                if affiliation:
                    affiliations.append(affiliation)

    return list(author_nodes), deduplicate_preserve_order(display_authors), deduplicate_preserve_order(affiliations)


def fetch_pubmed_details(
    pubmed_ids: Sequence[str],
    first_name: str,
    last_name: str,
    nro_entries: Sequence[NROEntry],
) -> list[PublicationRecord]:
    """Fetch, validate, and transform PubMed records."""

    if not pubmed_ids:
        return []

    with Entrez.efetch(
        db="pubmed",
        id=",".join(pubmed_ids),
        rettype="xml",
        retmode="xml",
    ) as handle:
        records = Entrez.read(handle)

    publications: list[PublicationRecord] = []

    for article in records.get("PubmedArticle", []):
        if not isinstance(article, Mapping):
            continue

        author_nodes, display_authors, affiliations = parse_authors_and_affiliations(article)
        if not any(
            author_matches_researcher(author, first_name, last_name)
            for author in author_nodes
            if isinstance(author, Mapping)
        ):
            continue

        article_node = article.get("MedlineCitation", {}).get("Article", {})
        title = strip_markup(article_node.get("ArticleTitle")) or "Not Available"
        matching_nros = exact_match_affiliations(affiliations, nro_entries)
        review_status = (
            POTENTIAL_MATCH_STATUS
            if matching_nros
            else NO_EXACT_MATCH_STATUS
        )

        publications.append(
            PublicationRecord(
                title=title,
                publication_date=extract_publication_date(article),
                doi=extract_doi(article),
                all_affiliations="; ".join(affiliations) if affiliations else "Not Available",
                all_authors="; ".join(display_authors) if display_authors else "Not Available",
                matched_nro_affiliations="; ".join(matching_nros) if matching_nros else "None",
                review_status=review_status,
            )
        )

    return publications


# ---------------------------------------------------------------------------
# Excel output
# ---------------------------------------------------------------------------


def estimated_wrapped_lines(value: Any, characters_per_line: int) -> int:
    """Estimate wrapped Excel lines for readable generated row heights."""

    text = clean_display_text(value)
    lines = text.splitlines() or [""]
    return sum(
        max(1, (len(line) + characters_per_line - 1) // characters_per_line)
        for line in lines
    )


def style_header_row(worksheet: Any, start_column: int, end_column: int, row: int = 1) -> None:
    for column in range(start_column, end_column + 1):
        cell = worksheet.cell(row=row, column=column)
        cell.fill = WORKBOOK_HEADER_FILL
        cell.font = WORKBOOK_HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = WORKBOOK_THIN_BORDER


def style_data_region(worksheet: Any, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    for row in worksheet.iter_rows(
        min_row=min_row,
        max_row=max_row,
        min_col=min_col,
        max_col=max_col,
    ):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = WORKBOOK_THIN_BORDER


def write_qa_workbook(records: Sequence[AnswerRecord], output_path: Path) -> Path:
    """Write a two-column Question and Answer workbook."""

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Form Review"
    worksheet.append(["Question", "Answer"])

    for record in records:
        worksheet.append([record.field.label, excel_safe_string(record.value)])

    completion_level, missing_questions = completion_rows(records)
    worksheet.append(["Completion Level", completion_level])
    worksheet.append(["Questions without answers", missing_questions])

    style_header_row(worksheet, 1, 2)
    style_data_region(worksheet, 2, worksheet.max_row, 1, 2)
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = f"A1:B{worksheet.max_row}"
    worksheet.column_dimensions["A"].width = 82
    worksheet.column_dimensions["B"].width = 45

    for row_index in range(2, worksheet.max_row + 1):
        question_lines = estimated_wrapped_lines(
            worksheet.cell(row=row_index, column=1).value,
            72,
        )
        answer_lines = estimated_wrapped_lines(
            worksheet.cell(row=row_index, column=2).value,
            38,
        )
        worksheet.row_dimensions[row_index].height = min(
            108,
            max(36, 18 * max(question_lines, answer_lines)),
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    final_path = unique_path(output_path)
    workbook.save(final_path)
    return final_path


def write_pubmed_workbook(
    attestation_records: Sequence[AnswerRecord],
    publications: Sequence[PublicationRecord],
    query_status: str,
    output_path: Path,
) -> Path:
    """Write attestation review data beside the PubMed publication table."""

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "PubMed Review"

    # Question and Answer table in columns A:B.
    worksheet.cell(row=1, column=1, value="Question")
    worksheet.cell(row=1, column=2, value="Answer")
    for row_index, record in enumerate(attestation_records, start=2):
        worksheet.cell(row=row_index, column=1, value=record.field.label)
        worksheet.cell(row=row_index, column=2, value=excel_safe_string(record.value))

    completion_level, missing_questions = completion_rows(attestation_records)
    next_row = len(attestation_records) + 2
    worksheet.cell(row=next_row, column=1, value="Completion Level")
    worksheet.cell(row=next_row, column=2, value=completion_level)
    worksheet.cell(row=next_row + 1, column=1, value="Questions without answers")
    worksheet.cell(row=next_row + 1, column=2, value=missing_questions)
    worksheet.cell(row=next_row + 2, column=1, value="PubMed Query Status")
    worksheet.cell(row=next_row + 2, column=2, value=query_status)

    # PubMed table begins in the next column and publication data begins on row 2.
    publication_headers = [
        "Publication Title",
        "Publication Date",
        "DOI",
        "All Affiliations",
        "All Authors",
        "Matched NRO Affiliations",
        "Review Status",
    ]
    for column_index, header in enumerate(publication_headers, start=3):
        worksheet.cell(row=1, column=column_index, value=header)

    for row_index, publication in enumerate(publications, start=2):
        values = [
            excel_safe_string(publication.title),
            excel_safe_string(publication.publication_date),
            excel_safe_string(publication.doi),
            excel_safe_string(publication.all_affiliations),
            excel_safe_string(publication.all_authors),
            excel_safe_string(publication.matched_nro_affiliations),
            publication.review_status,
        ]
        for column_index, value in enumerate(values, start=3):
            worksheet.cell(row=row_index, column=column_index, value=value)

    max_qa_row = next_row + 2
    max_pubmed_row = max(2, len(publications) + 1)
    max_row = max(max_qa_row, max_pubmed_row)

    style_header_row(worksheet, 1, 2)
    style_header_row(worksheet, 3, 9)
    style_data_region(worksheet, 2, max_qa_row, 1, 2)
    if publications:
        style_data_region(worksheet, 2, max_pubmed_row, 3, 9)

    worksheet.freeze_panes = "C2"
    worksheet.auto_filter.ref = f"C1:I{max_pubmed_row}"

    widths = {
        "A": 42,
        "B": 42,
        "C": 58,
        "D": 18,
        "E": 24,
        "F": 75,
        "G": 75,
        "H": 42,
        "I": 20,
    }
    for column, width in widths.items():
        worksheet.column_dimensions[column].width = width

    for row_index in range(2, max_row + 1):
        worksheet.row_dimensions[row_index].height = 54

    for row_index in range(2, max_pubmed_row + 1):
        status_cell = worksheet.cell(row=row_index, column=9)
        if status_cell.value == NO_EXACT_MATCH_STATUS:
            status_cell.fill = NO_EXACT_MATCH_FILL
        elif status_cell.value == POTENTIAL_MATCH_STATUS:
            status_cell.fill = POTENTIAL_MATCH_FILL
            status_cell.font = Font(bold=True, color="9C0006")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    final_path = unique_path(output_path)
    workbook.save(final_path)
    return final_path


def write_manual_review_workbook(
    potential_match_rows: Sequence[tuple[str, str, PublicationRecord]],
    output_path: Path,
) -> Path:
    """Write a consolidated workbook of potential matches for human review."""

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Potential Match Review"

    headers = [
        "Last Name",
        "First Name",
        "Publication Title",
        "Publication Date",
        "DOI",
        "All Affiliations",
        "All Authors",
        "Matched NRO Affiliations",
        "Review Status",
    ]
    worksheet.append(headers)

    for last_name, first_name, publication in potential_match_rows:
        worksheet.append(
            [
                excel_safe_string(last_name),
                excel_safe_string(first_name),
                excel_safe_string(publication.title),
                excel_safe_string(publication.publication_date),
                excel_safe_string(publication.doi),
                excel_safe_string(publication.all_affiliations),
                excel_safe_string(publication.all_authors),
                excel_safe_string(publication.matched_nro_affiliations),
                publication.review_status,
            ]
        )

    style_header_row(worksheet, 1, 9)
    if worksheet.max_row >= 2:
        style_data_region(worksheet, 2, worksheet.max_row, 1, 9)
        for row_index in range(2, worksheet.max_row + 1):
            worksheet.cell(row=row_index, column=9).fill = POTENTIAL_MATCH_FILL
            worksheet.cell(row=row_index, column=9).font = Font(bold=True, color="9C0006")
            worksheet.row_dimensions[row_index].height = 54

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = f"A1:I{worksheet.max_row}"
    widths = [22, 22, 58, 18, 24, 75, 75, 42, 20]
    for index, width in enumerate(widths, start=1):
        worksheet.column_dimensions[get_column_letter(index)].width = width

    output_path.parent.mkdir(parents=True, exist_ok=True)
    final_path = unique_path(output_path)
    workbook.save(final_path)
    return final_path


# ---------------------------------------------------------------------------
# File processing
# ---------------------------------------------------------------------------


def list_pdf_files(directory: Path) -> list[Path]:
    if not directory.exists():
        LOGGER.warning("Input directory does not exist: %s", directory)
        return []
    return sorted(path for path in directory.iterdir() if path.is_file() and path.suffix.casefold() == ".pdf")


def process_risk_assessments(settings: RunSettings) -> tuple[int, list[str]]:
    """Process every risk-assessment PDF and return success count and errors."""

    processed = 0
    errors: list[str] = []

    for pdf_path in list_pdf_files(settings.risk_input_dir):
        try:
            records = extract_answers(pdf_path, RISK_FIELDS)
            last_name = answer_value(records, "FamilyName[0]")
            first_name = answer_value(records, "GivenName[0]")
            file_name = (
                f"{safe_filename_component(last_name)}_"
                f"{safe_filename_component(first_name)}__Risk Assessment "
                f"{timestamp_for_filename()}.xlsx"
            )
            output_path = settings.risk_output_dir / file_name
            written = write_qa_workbook(records, output_path)
            LOGGER.info("Risk Assessment output saved: %s", written)
            processed += 1
        except Exception as exc:
            message = f"{pdf_path.name}: {exc}"
            LOGGER.exception("Risk Assessment processing failed for %s", pdf_path)
            errors.append(message)

    return processed, errors


def process_attestations(
    settings: RunSettings,
    nro_entries: Sequence[NROEntry],
) -> tuple[int, list[tuple[str, str, PublicationRecord]], list[str]]:
    """Process attestations, PubMed checks, and manual-review collection."""

    processed = 0
    potential_match_rows: list[tuple[str, str, PublicationRecord]] = []
    errors: list[str] = []

    for pdf_path in list_pdf_files(settings.attestation_input_dir):
        try:
            records = extract_answers(pdf_path, ATTESTATION_FIELDS)
            last_name = answer_value(records, "Last name of researcher")
            first_name = answer_value(records, "First name of researcher")
            safe_last = safe_filename_component(last_name)
            safe_first = safe_filename_component(first_name)
            stamp = timestamp_for_filename()

            attestation_path = settings.attestation_output_dir / (
                f"{safe_last}_{safe_first}__Attestation {stamp}.xlsx"
            )
            written_attestation = write_qa_workbook(records, attestation_path)
            LOGGER.info("Attestation output saved: %s", written_attestation)

            if settings.skip_pubmed:
                LOGGER.info("PubMed search skipped for %s %s", first_name, last_name)
                processed += 1
                continue

            try:
                pubmed_ids = search_pubmed(
                    first_name,
                    last_name,
                    years=settings.years,
                    max_results=settings.max_results,
                )
                publications = fetch_pubmed_details(
                    pubmed_ids,
                    first_name,
                    last_name,
                    nro_entries,
                )
                query_status = (
                    f"Publications found: {len(publications)}"
                    if publications
                    else "No publications found for the exact researcher name."
                )
            except Exception as exc:
                LOGGER.exception("PubMed processing failed for %s %s", first_name, last_name)
                publications = []
                query_status = f"PubMed query error: {exc}"
                errors.append(f"{pdf_path.name}: PubMed query error: {exc}")

            pubmed_path = settings.pubmed_output_dir / (
                f"{safe_last}_{safe_first}__PubMed {stamp}.xlsx"
            )
            written_pubmed = write_pubmed_workbook(
                records,
                publications,
                query_status,
                pubmed_path,
            )
            LOGGER.info("PubMed output saved: %s", written_pubmed)

            for publication in publications:
                if publication.review_status == POTENTIAL_MATCH_STATUS:
                    potential_match_rows.append((last_name, first_name, publication))

            processed += 1
        except Exception as exc:
            message = f"{pdf_path.name}: {exc}"
            LOGGER.exception("Attestation processing failed for %s", pdf_path)
            errors.append(message)

    return processed, potential_match_rows, errors


def ensure_output_directories(settings: RunSettings) -> None:
    for directory in (
        settings.risk_output_dir,
        settings.attestation_output_dir,
        settings.pubmed_output_dir,
        settings.manual_review_output_dir,
    ):
        directory.mkdir(parents=True, exist_ok=True)


def run(settings: RunSettings) -> int:
    """Execute the complete workflow and return a process exit code."""

    ensure_output_directories(settings)

    if settings.skip_pubmed:
        nro_entries: list[NROEntry] = []
    else:
        if not settings.entrez_email:
            LOGGER.error(
                "NCBI email is required for PubMed searches. Use --email, set NCBI_EMAIL, or use --skip-pubmed."
            )
            return 2
        configure_entrez(settings.entrez_email, settings.entrez_api_key)
        try:
            nro_entries = load_nro_list(settings.nro_list_path)
        except Exception as exc:  # noqa: BLE001 - convert reference input failures to a CLI exit code
            LOGGER.error("Could not load NRO list: %s", exc)
            return 2
        LOGGER.info("Loaded %s NRO names and aliases", len(nro_entries))

    risk_count, risk_errors = process_risk_assessments(settings)
    attestation_count, potential_match_rows, attestation_errors = process_attestations(
        settings,
        nro_entries,
    )

    if not settings.skip_pubmed:
        manual_review_path = settings.manual_review_output_dir / (
            f"Potential Match Review {daily_stamp()}.xlsx"
        )
        written_review = write_manual_review_workbook(
            potential_match_rows,
            manual_review_path,
        )
        LOGGER.info("Potential Match Review saved: %s", written_review)

    all_errors = [*risk_errors, *attestation_errors]
    LOGGER.info(
        "Run complete. Risk Assessments: %s | Attestations: %s | Potential matches for manual review: %s | Errors: %s",
        risk_count,
        attestation_count,
        len(potential_match_rows),
        len(all_errors),
    )

    if all_errors:
        for error in all_errors:
            LOGGER.error("Processing error: %s", error)
        return 1
    return 0


# ---------------------------------------------------------------------------
# Command-line interface
# ---------------------------------------------------------------------------


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Extract research-security PDF answers, create Excel review files, "
            "search PubMed, and screen affiliations against an NRO list."
        )
    )
    parser.add_argument(
        "--base-dir",
        type=Path,
        default=Path.cwd(),
        help=(
            "Project root used to resolve the ignored .runtime directory. "
            "Default: current directory."
        ),
    )
    parser.add_argument("--risk-input", type=Path, help="Override the Risk Assessment PDF input directory.")
    parser.add_argument("--attestation-input", type=Path, help="Override the Attestation PDF input directory.")
    parser.add_argument("--nro-list", type=Path, help="Override the Named Research Organizations workbook path.")
    parser.add_argument("--output-root", type=Path, help="Override the root directory used for all output folders.")
    parser.add_argument(
        "--email",
        default=os.getenv("NCBI_EMAIL"),
        help="Email sent with NCBI E-utilities requests. May also be set as NCBI_EMAIL.",
    )
    parser.add_argument("--years", type=int, default=5, help="Publication lookback window in years. Default: 5.")
    parser.add_argument("--max-results", type=int, default=100, help="Maximum PubMed IDs per researcher. Default: 100.")
    parser.add_argument(
        "--skip-pubmed",
        action="store_true",
        help="Create form outputs without calling PubMed or creating PubMed-related files.",
    )
    parser.add_argument(
        "--log-level",
        choices=("DEBUG", "INFO", "WARNING", "ERROR"),
        default="INFO",
        help="Console logging level. Default: INFO.",
    )
    return parser


def resolve_settings(args: argparse.Namespace) -> RunSettings:
    base_dir = args.base_dir.expanduser().resolve()
    runtime_root = base_dir / ".runtime"
    output_root = (args.output_root or runtime_root / "outputs").expanduser().resolve()

    settings = RunSettings(
        risk_input_dir=(
            args.risk_input or runtime_root / "inputs" / "risk-assessments"
        ).expanduser().resolve(),
        attestation_input_dir=(
            args.attestation_input or runtime_root / "inputs" / "attestations"
        ).expanduser().resolve(),
        nro_list_path=(
            args.nro_list
            or runtime_root / "reference" / "named-research-organizations.xlsx"
        ).expanduser().resolve(),
        risk_output_dir=output_root / "risk-assessment-review",
        attestation_output_dir=output_root / "attestation-review",
        pubmed_output_dir=output_root / "pubmed-review",
        manual_review_output_dir=output_root / "potential-match-review",
        entrez_email=clean_display_text(args.email) or None,
        entrez_api_key=clean_display_text(os.getenv("NCBI_API_KEY")) or None,
        years=args.years,
        max_results=args.max_results,
        skip_pubmed=args.skip_pubmed,
    )

    if settings.years < 1:
        raise ValueError("--years must be at least 1.")
    if settings.max_results < 1:
        raise ValueError("--max-results must be at least 1.")
    return settings


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    configure_logging(args.log_level)

    try:
        settings = resolve_settings(args)
    except ValueError as exc:
        parser.error(str(exc))
        return 2

    return run(settings)


if __name__ == "__main__":
    sys.exit(main())
