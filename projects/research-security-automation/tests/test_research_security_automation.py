from __future__ import annotations

import importlib.util
import json
import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

MODULE_PATH = Path(__file__).resolve().parents[1] / "research_security_automation.py"
PROJECT_ROOT = MODULE_PATH.parent
SAMPLE_DATA_DIR = PROJECT_ROOT / "sample-data"
SYNTHETIC_RISK_PDF = SAMPLE_DATA_DIR / "synthetic-risk-assessment-portfolio-fixture.pdf"
SYNTHETIC_ATTESTATION_PDF = (
    SAMPLE_DATA_DIR / "synthetic-attestation-portfolio-fixture.pdf"
)
SYNTHETIC_NRO_WORKBOOK = (
    SAMPLE_DATA_DIR / "synthetic-named-research-organizations-portfolio-fixture.xlsx"
)
SYNTHETIC_PUBMED_FIXTURE = (
    SAMPLE_DATA_DIR / "synthetic-pubmed-records-portfolio-fixture.json"
)
spec = importlib.util.spec_from_file_location("research_security_automation", MODULE_PATH)
assert spec and spec.loader
rsa = importlib.util.module_from_spec(spec)
sys.modules[spec.name] = rsa
spec.loader.exec_module(rsa)


def load_synthetic_publications(
    nro_entries: list[rsa.NROEntry],
) -> list[rsa.PublicationRecord]:
    payload = json.loads(SYNTHETIC_PUBMED_FIXTURE.read_text(encoding="utf-8"))
    publications: list[rsa.PublicationRecord] = []
    for item in payload["records"]:
        matches = rsa.exact_match_affiliations(item["affiliations"], nro_entries)
        publications.append(
            rsa.PublicationRecord(
                title=item["title"],
                publication_date=item["publication_date"],
                doi=item["doi"],
                all_affiliations="; ".join(item["affiliations"]),
                all_authors="; ".join(item["authors"]),
                matched_nro_affiliations="; ".join(matches) if matches else "None",
                review_status=(
                    rsa.POTENTIAL_MATCH_STATUS
                    if matches
                    else rsa.NO_EXACT_MATCH_STATUS
                ),
            )
        )
    return publications


class ResearchSecurityAutomationTests(unittest.TestCase):
    def test_synthetic_risk_fixture_extracts_and_reports_missing_answer(self) -> None:
        records = rsa.extract_answers(SYNTHETIC_RISK_PDF, rsa.RISK_FIELDS)
        self.assertEqual(rsa.answer_value(records, "FamilyName[0]"), "Example")
        self.assertEqual(rsa.answer_value(records, "GivenName[0]"), "Alex")
        self.assertEqual(
            rsa.answer_value(records, "institution[0]"),
            "Northstar Research Institute",
        )
        self.assertEqual(rsa.answer_value(records, "Datasets[0]"), "Not Answered")
        completion, missing = rsa.completion_rows(records)
        self.assertEqual(completion, "Incomplete: Unanswered questions.")
        self.assertIn("1.4", missing)

    def test_synthetic_attestation_fixture_extracts_successfully(self) -> None:
        records = rsa.extract_answers(SYNTHETIC_ATTESTATION_PDF, rsa.ATTESTATION_FIELDS)
        self.assertEqual(
            rsa.answer_value(records, "First name of researcher"),
            "Alex",
        )
        self.assertEqual(
            rsa.answer_value(records, "Last name of researcher"),
            "Example",
        )
        self.assertEqual(
            rsa.answer_value(records, "Email address"),
            "alex.example@example.com",
        )
        completion, missing = rsa.completion_rows(records)
        self.assertEqual(completion, "Complete: All required questions answered.")
        self.assertEqual(missing, "None")

    def test_synthetic_fixture_rejects_missing_required_field(self) -> None:
        required_fields = (
            *rsa.RISK_FIELDS,
            rsa.FieldSpec(
                "SyntheticMissingRequiredField",
                "Synthetic missing required field",
                True,
                "text",
            ),
        )
        with self.assertRaisesRegex(ValueError, "SyntheticMissingRequiredField"):
            rsa.extract_answers(SYNTHETIC_RISK_PDF, required_fields)

    def test_synthetic_nro_workbook_canonical_alias_and_no_match(self) -> None:
        entries = rsa.load_nro_list(SYNTHETIC_NRO_WORKBOOK)
        canonical = [
            "Division of Fictional Analytics, Northstar Research Institute, Example City"
        ]
        alias = ["Department of Demonstration Science, LHL, Example City"]
        no_match = ["Open Meadow Learning Centre, Sample Town, Fictionland"]

        self.assertEqual(
            rsa.exact_match_affiliations(canonical, entries),
            ["Northstar Research Institute"],
        )
        self.assertEqual(
            rsa.exact_match_affiliations(alias, entries),
            ["Lumen Harbor Laboratory"],
        )
        self.assertEqual(rsa.exact_match_affiliations(no_match, entries), [])

    def test_complete_synthetic_workflow_uses_local_pubmed_fixture(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_root = Path(temp_dir)
            risk_input_dir = temp_root / "risk-input"
            attestation_input_dir = temp_root / "attestation-input"
            risk_input_dir.mkdir()
            attestation_input_dir.mkdir()
            shutil.copy2(SYNTHETIC_RISK_PDF, risk_input_dir / SYNTHETIC_RISK_PDF.name)
            shutil.copy2(
                SYNTHETIC_ATTESTATION_PDF,
                attestation_input_dir / SYNTHETIC_ATTESTATION_PDF.name,
            )
            output_root = temp_root / "outputs"
            settings = rsa.RunSettings(
                risk_input_dir=risk_input_dir,
                attestation_input_dir=attestation_input_dir,
                nro_list_path=SYNTHETIC_NRO_WORKBOOK,
                risk_output_dir=output_root / "risk-assessment-review",
                attestation_output_dir=output_root / "attestation-review",
                pubmed_output_dir=output_root / "pubmed-review",
                manual_review_output_dir=output_root / "potential-match-review",
                entrez_email="synthetic.portfolio@example.com",
                entrez_api_key=None,
                years=5,
                max_results=10,
                skip_pubmed=False,
            )

            with (
                patch.object(
                    rsa,
                    "search_pubmed",
                    return_value=["SYN-001", "SYN-002", "SYN-003"],
                ),
                patch.object(
                    rsa,
                    "fetch_pubmed_details",
                    side_effect=lambda _ids, _first, _last, entries: (
                        load_synthetic_publications(list(entries))
                    ),
                ),
            ):
                exit_code = rsa.run(settings)

            self.assertEqual(exit_code, 0)
            self.assertEqual(
                len(list(settings.risk_output_dir.glob("*.xlsx"))),
                1,
            )
            self.assertEqual(
                len(list(settings.attestation_output_dir.glob("*.xlsx"))),
                1,
            )
            self.assertEqual(
                len(list(settings.pubmed_output_dir.glob("*.xlsx"))),
                1,
            )
            self.assertEqual(
                len(list(settings.manual_review_output_dir.glob("*.xlsx"))),
                1,
            )

            pubmed_path = next(settings.pubmed_output_dir.glob("*.xlsx"))
            workbook = rsa.load_workbook(pubmed_path, data_only=False)
            worksheet = workbook["PubMed Review"]
            self.assertEqual(worksheet["I2"].value, rsa.POTENTIAL_MATCH_STATUS)
            self.assertEqual(worksheet["I3"].value, rsa.POTENTIAL_MATCH_STATUS)
            self.assertEqual(worksheet["I4"].value, rsa.NO_EXACT_MATCH_STATUS)
            self.assertTrue(str(worksheet["C3"].value).startswith("'="))
            workbook.close()

    def test_safe_filename_preserves_accents(self) -> None:
        self.assertEqual(rsa.safe_filename_component("García"), "García")
        self.assertEqual(rsa.safe_filename_component('A/B:C*D?'), "A_B_C_D_")

    def test_build_pubmed_query_uses_full_author_and_initial_fallback(self) -> None:
        query = rsa.build_pubmed_author_query("Jane", "García")
        self.assertIn('"García Jane"[fau]', query)
        self.assertIn('"Garcia J"[au]', query)

    def test_author_matching_preserves_output_but_compares_accents(self) -> None:
        author = {"LastName": "Garcia", "ForeName": "Jane", "Initials": "J"}
        self.assertTrue(rsa.author_matches_researcher(author, "Jane", "García"))
        other = {"LastName": "Garcia", "ForeName": "Brigitte", "Initials": "B"}
        self.assertFalse(rsa.author_matches_researcher(other, "Jane", "García"))
        wrong_surname = {"LastName": "Jane", "ForeName": "García", "Initials": "G"}
        self.assertFalse(rsa.author_matches_researcher(wrong_surname, "Jane", "García"))

    def test_exact_match_affiliations_is_not_fuzzy(self) -> None:
        entries = [
            rsa.NROEntry(
                canonical_name="Northstar Institute of Applied Sciences",
                match_name="Northstar Institute of Applied Sciences",
                country="Exampleland",
            ),
            rsa.NROEntry(
                canonical_name="Northstar Institute of Applied Sciences",
                match_name="NIAS",
                country="Exampleland",
            ),
        ]
        exact = ["Department of Biology, Northstar Institute of Applied Sciences, Example City"]
        near = ["Department of Biology, Northstar Institute for Applied Science, Example City"]
        acronym = ["Department of Biology, NIAS, Example City"]

        self.assertEqual(
            rsa.exact_match_affiliations(exact, entries),
            ["Northstar Institute of Applied Sciences"],
        )
        self.assertEqual(rsa.exact_match_affiliations(near, entries), [])
        self.assertEqual(
            rsa.exact_match_affiliations(acronym, entries),
            ["Northstar Institute of Applied Sciences"],
        )

    def test_excel_safe_string_blocks_formula_prefixes(self) -> None:
        for prefix in ("=", "+", "-", "@"):
            with self.subTest(prefix=prefix):
                self.assertEqual(
                    rsa.excel_safe_string(f"{prefix}external-value"),
                    f"'{prefix}external-value",
                )
        self.assertEqual(rsa.excel_safe_string("Ordinary text"), "Ordinary text")

    def test_extract_answers_rejects_missing_required_form_fields(self) -> None:
        required = rsa.FieldSpec("required-field", "Required field", True, "text")
        with (
            patch.object(rsa, "extract_form_values", return_value={}),
            self.assertRaisesRegex(ValueError, "unsupported or incompatible"),
        ):
            rsa.extract_answers(Path("unsupported.pdf"), [required])

    def test_translate_choice_rejects_incompatible_value(self) -> None:
        with self.assertRaisesRegex(ValueError, "Unsupported PDF choice value"):
            rsa.translate_choice("/UnexpectedValue")

    def test_completion_rows(self) -> None:
        required = rsa.FieldSpec("required", "Required question", True, "text")
        optional = rsa.FieldSpec("optional", "Optional question", False, "text")
        records = [
            rsa.AnswerRecord(required, "Not Answered", False),
            rsa.AnswerRecord(optional, "", False),
        ]
        status, missing = rsa.completion_rows(records)
        self.assertEqual(status, "Incomplete: Unanswered questions.")
        self.assertEqual(missing, "Required question")

    def test_pubmed_workbook_layout(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            output = Path(temp_dir) / "pubmed.xlsx"
            field = rsa.FieldSpec("name", "Last name", True, "text")
            records = [rsa.AnswerRecord(field, "@García", True)]
            publications = [
                rsa.PublicationRecord(
                    title='=HYPERLINK("https://invalid.example", "Example")',
                    publication_date="2025",
                    doi="10.1000/example",
                    all_affiliations="Example University",
                    all_authors="García, Jane",
                    matched_nro_affiliations="None",
                    review_status=rsa.NO_EXACT_MATCH_STATUS,
                )
            ]
            rsa.write_pubmed_workbook(records, publications, "Publications found: 1", output)
            self.assertTrue(output.exists())

            workbook = rsa.load_workbook(output, data_only=False)
            worksheet = workbook["PubMed Review"]
            self.assertEqual(worksheet["B2"].value, "'@García")
            self.assertTrue(str(worksheet["C2"].value).startswith("'="))
            self.assertEqual(worksheet["I1"].value, "Review Status")
            self.assertEqual(worksheet["I2"].value, rsa.NO_EXACT_MATCH_STATUS)
            workbook.close()

    def test_manual_review_workbook_uses_unique_paths(self) -> None:
        publication = rsa.PublicationRecord(
            title="Example publication",
            publication_date="2025",
            doi="10.1000/example",
            all_affiliations="Northstar Institute of Applied Sciences",
            all_authors="García, Jane",
            matched_nro_affiliations="Northstar Institute of Applied Sciences",
            review_status=rsa.POTENTIAL_MATCH_STATUS,
        )
        with tempfile.TemporaryDirectory() as temp_dir:
            output = Path(temp_dir) / "potential-match-review.xlsx"
            first = rsa.write_manual_review_workbook(
                [("García", "Jane", publication)],
                output,
            )
            second = rsa.write_manual_review_workbook(
                [("García", "Jane", publication)],
                output,
            )
            self.assertNotEqual(first, second)
            self.assertTrue(first.exists())
            self.assertTrue(second.exists())

            workbook = rsa.load_workbook(first, data_only=False)
            worksheet = workbook["Potential Match Review"]
            self.assertEqual(worksheet["I1"].value, "Review Status")
            self.assertEqual(worksheet["I2"].value, rsa.POTENTIAL_MATCH_STATUS)
            workbook.close()

    def test_runtime_defaults_and_environment_only_api_key(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            with patch.dict(os.environ, {"NCBI_API_KEY": "example-api-key"}):
                parser = rsa.build_parser()
                args = parser.parse_args(["--base-dir", temp_dir, "--skip-pubmed"])
                settings = rsa.resolve_settings(args)

            self.assertEqual(settings.entrez_api_key, "example-api-key")
            self.assertIn(".runtime", settings.risk_input_dir.parts)
            self.assertIn(".runtime", settings.risk_output_dir.parts)
            parser_options = {
                option
                for action in parser._actions
                for option in action.option_strings
            }
            self.assertNotIn("--api-key", parser_options)


if __name__ == "__main__":
    unittest.main()
