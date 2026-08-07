# Synthetic Portfolio Workflow

This demonstration uses independently designed synthetic fixtures only. The
PDFs are not Government of Canada forms, and the examples contain no real
individuals, institutions, organizations, aliases, publications, or workplace
data.

```text
synthetic form input
        ↓
field extraction
        ↓
completion validation
        ↓
PubMed lookup (local mock for the demonstration and tests)
        ↓
affiliation comparison
        ↓
review workbook
```

1. The program reads only the minimum supported fields from the synthetic
   fillable risk-assessment and attestation fixtures.
2. It verifies that required fields exist and distinguishes a present-but-blank
   answer from an unsupported form structure.
3. The automated demonstration supplies local fictional publication records in
   place of a live PubMed request.
4. Publication affiliation segments are compared with fictional canonical
   organization names and aliases from the synthetic reference workbook.
5. Formula-like external text is escaped before Excel output is written.
6. The resulting workbooks preserve extracted details and flag potential exact
   matches for manual review; they do not make eligibility or security
   decisions.

For live integrations, PubMed is an external public NCBI service; consult
[About PubMed](https://pubmed.ncbi.nlm.nih.gov/about/) and the
[NCBI E-utilities documentation](https://www.ncbi.nlm.nih.gov/books/NBK25501/).
Obtain current official research-security resources only from the Government of
Canada's [Safeguarding Your Research guidelines and tools](https://science.gc.ca/site/science/en/safeguarding-your-research/guidelines-and-tools-implement-research-security).
