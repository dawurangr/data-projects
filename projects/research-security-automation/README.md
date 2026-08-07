# Research Security Review Support Automation

## Project overview

This Python portfolio project demonstrates a reproducible workflow for reviewing
public research-security forms and public publication metadata. It extracts
answers from supported PDF forms, checks whether required fields are complete,
creates structured Excel review workbooks, queries NCBI/PubMed, and identifies
conservative exact affiliation matches that require human review.

The project is designed to demonstrate practical data-engineering and analytics
skills: document ingestion, validation, normalization, API integration,
record matching, exception handling, privacy-aware output design, automated
testing, and reviewer-friendly reporting.

## Provenance and independence

This portfolio project is an independently recreated demonstration of a
generalized research-security review workflow using public Government of Canada
and NCBI/PubMed resources. It contains no former-employer data, code, schemas,
mappings, configuration, applicant records, or internal documents. Features
shown here describe this portfolio implementation and should not be interpreted
as features of any previous workplace system.

## Synthetic demonstration package

The repository includes a small, independently designed demonstration package
under `sample-data/` and sanitized example results under `sample-output/`.
Every included person, institution, country, organization, alias, publication,
identifier, and answer is fictional.

The two fillable PDFs are synthetic portfolio fixtures. They are **not**
Government of Canada forms and do not reproduce official branding, visual
identity, layout, or substantive form wording. The reference workbook contains
only invented organizations and aliases. The local PubMed JSON contains mocked
publication records and keeps automated tests and the demonstration run off the
network.

Included synthetic inputs:

- `synthetic-risk-assessment-portfolio-fixture.pdf`
- `synthetic-attestation-portfolio-fixture.pdf`
- `synthetic-named-research-organizations-portfolio-fixture.xlsx`
- `synthetic-pubmed-records-portfolio-fixture.json`

Included sanitized outputs:

- `synthetic-risk-assessment-review.xlsx`
- `synthetic-attestation-review.xlsx`
- `synthetic-pubmed-review.xlsx`
- `synthetic-potential-match-review.xlsx`

See [`docs/workflow.md`](docs/workflow.md) for the demonstration flow.

## Decision and human-review boundary

This application is a review aid, not a decision system:

- Researcher identification is name-based and may produce false positives or
  false negatives.
- Affiliation matching uses conservative exact matching after limited text
  normalization; it is not fuzzy entity resolution.
- Every potential match requires human verification against the underlying
  publication and authoritative public sources.
- `No exact match detected` means only that this implementation found no exact
  match in the supplied reference list. It is not a clearance or assurance.
- The program does not make legal, compliance, national-security, funding,
  eligibility, or other final decisions.

## Problem being demonstrated

Research review workflows can involve repetitive extraction from fillable PDF
forms, completeness checks, publication searches, affiliation comparisons, and
manual spreadsheet preparation. This project demonstrates how those mechanical
steps can be automated while preserving source text and keeping judgment with a
human reviewer.

The implementation deliberately favors transparent rules and traceable outputs
over opaque scoring. Potential matches are surfaced for review rather than
classified as final outcomes.

## Workflow

1. Discover supported risk-assessment and attestation PDFs in ignored runtime
   input directories.
2. Extract configured form fields with `pypdf`.
3. Reject forms that are missing required fields or contain incompatible choice
   values.
4. Evaluate completion of required questions.
5. Generate formatted Excel review workbooks with formula-safe external text.
6. Load an independently prepared Named Research Organizations reference
   workbook.
7. Search PubMed for recent publications using researcher names.
8. Confirm author-name compatibility and parse publication metadata.
9. Compare complete affiliation segments against canonical names and aliases.
10. Label records as either:
    - `Potential match - manual review required`
    - `No exact match detected`
11. Produce individual review workbooks and a collision-safe consolidated
    potential-match workbook.

## Technologies and dependencies

- Python 3.10 or newer; Python 3.11 or 3.12 is recommended
- `biopython` for NCBI Entrez/PubMed requests
- `openpyxl` for reference-workbook ingestion and Excel report generation
- `pypdf` for fillable PDF field extraction
- `unittest` and `unittest.mock` for automated tests

Compatible dependency ranges are recorded in `requirements.txt`.

## PDF extraction and validation

The application reads AcroForm fields from supported public form versions. It
preserves names, spelling, and accents in display values. Normalization is
restricted to comparison helpers.

A blank field that exists in a supported form is reported as unanswered. If a
required field is absent entirely, or a choice field contains an unknown value,
the application raises a clear incompatibility error instead of silently
treating the form as valid.

PDF field identifiers can change when source forms are revised. A production
deployment would need an explicit version-review process before accepting a new
form version.

## Excel review generation

The generated workbooks provide question-and-answer review tables, completion
information, publication metadata, matched affiliations, and human-review
statuses.

All external text from PDFs, PubMed, and reference workbooks is routed through a
central Excel-safety function before it is written. Values beginning with `=`,
`+`, `-`, or `@` are forced to text so Excel does not interpret them as formulas.

Normal generated workbooks are written under the ignored `.runtime/outputs/`
directory. Repeated consolidated-review runs use unique paths and do not
silently overwrite an earlier workbook.

## PubMed and NCBI integration

The application uses Biopython's Entrez client to search and fetch PubMed XML.
An email address is required for NCBI requests. An NCBI API key is optional and
is read only from the `NCBI_API_KEY` environment variable; it cannot be supplied
as a command-line argument.

NCBI/PubMed is an external public service and is not bundled with this project.
For live use, consult [About PubMed](https://pubmed.ncbi.nlm.nih.gov/about/) and
the authoritative [NCBI E-utilities documentation](https://www.ncbi.nlm.nih.gov/books/NBK25501/).
The automated suite never makes live PubMed calls; it injects the local synthetic
response fixture instead.

The default search examines a five-year calendar window and returns at most 100
PubMed identifiers per researcher. Both values can be adjusted with command-line
options.

## Researcher-name matching limitations

The search uses full-author-name terms with an initial-based fallback and an
accent-insensitive comparison. It does not use ORCID, institutional identifiers,
or a probabilistic identity model. Common names, name changes, initials, missing
metadata, transliteration, and inconsistent indexing can all affect results.

Consequently, a publication returned by the workflow must not be treated as
confirmed authorship without human verification.

## Affiliation screening

PubMed affiliations are divided into complete comma- and semicolon-delimited
segments and small adjacent segment windows. Canonical organization names and
aliases are compared for normalized equality. There is no fuzzy score and no
unrestricted substring matching.

This conservative design makes the rule understandable, but it can miss spelling
variants or changed organization names. A potential match is a prompt for human
review, not an adverse finding.

## Installation

From this project directory, create and activate a virtual environment:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

On Windows PowerShell, activate with:

```powershell
.venv\Scripts\Activate.ps1
```

## Configuration

Set the email sent with NCBI requests:

```bash
export NCBI_EMAIL="your-address@example.com"
```

Optionally set an NCBI API key in the environment:

```bash
export NCBI_API_KEY="your-api-key"
```

Do not commit either value. By default, runtime files are resolved under:

```text
.runtime/
├── inputs/
│   ├── risk-assessments/
│   └── attestations/
├── reference/
│   └── named-research-organizations.xlsx
└── outputs/
    ├── risk-assessment-review/
    ├── attestation-review/
    ├── pubmed-review/
    └── potential-match-review/
```

The reference workbook must contain a `Research Organization` column. Optional
`Known alias(es)` and `Country` columns are supported. Build this workbook only
from appropriate public or synthetic sources; do not reuse private mappings.

## Running the application

From the project directory:

```bash
python research_security_automation.py
```

To generate form-review outputs without calling PubMed:

```bash
python research_security_automation.py --skip-pubmed
```

Useful overrides include:

```bash
python research_security_automation.py \
  --risk-input /path/to/risk-pdfs \
  --attestation-input /path/to/attestation-pdfs \
  --nro-list /path/to/public-reference.xlsx \
  --output-root /path/to/private-output \
  --years 5 \
  --max-results 100
```

Run `python research_security_automation.py --help` for all options.

## Running the tests

From the project directory:

```bash
python -m unittest discover -s tests -v
```

The tests use fictional people and organizations. They do not require or
reconstruct real applicant records, production forms, private mappings, or
former-employer materials, and they do not make live PubMed calls.

## Repository privacy and confidentiality boundary

The public repository may contain source code, documentation, tests, and
deliberately synthetic examples only. Do not commit:

- completed research-security or attestation forms;
- real names, email addresses, profile links, affiliations, or application data;
- risk-identification or mitigation text;
- real review outputs, logs, or consolidated potential-match workbooks;
- NCBI API keys, `.env` files, credentials, or private configuration;
- non-public organization mappings or aliases;
- former-employer code, schemas, screenshots, documentation, metrics, or
  workflow details.

`sample-data/` and `sample-output/` are reserved for deliberately created,
privacy-reviewed synthetic portfolio examples. They remain deny-by-default in
`.gitignore`; only the exact approved filenames listed above are allow-listed.
Arbitrary PDFs, Excel workbooks, `.runtime/`, credentials, logs, environment
files, and real inputs or outputs remain ignored.

Official research-security forms, guidance, and current requirements are not
distributed here. Obtain them directly from the Government of Canada's
[Safeguarding Your Research guidelines and tools](https://science.gc.ca/site/science/en/safeguarding-your-research/guidelines-and-tools-implement-research-security).
