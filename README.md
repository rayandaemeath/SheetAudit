# SheetAudit (v0.1.0)

A local command-line checker for spreadsheet data quality before reconciliation.
Blank is not zero, and duplicated keys should not silently pass through lookups.
SheetAudit checks structured CSV and Excel tables without editing them or sending
their contents to a service. This is a data-quality aid, not an accounting audit.

## Install and run

Python 3.10+ is required. From the project folder:

```sh
python -m pip install .
sheetaudit examples/invoices.csv --rules examples/rules.json
sheetaudit workbook.xlsx --sheet Invoices --rules examples/rules.json
```

Without installing the project itself (with openpyxl already installed):
```sh
python -m sheetaudit examples/invoices.csv --rules examples/rules.json
```

Example files contain invented data. The demo intentionally fails checks.
Exit codes: 0 = clean, 1 = findings, 2 = invalid input. JSON output goes to stdout;
redirect to a **new** report file if needed. Never redirect to the source file.
Only rule-defined column names and row locations appear in the result, not actual
cell values. Reports can still be sensitive.

### Rules

The JSON config declares:
- required: columns that may not contain blank cells. Numeric zero is valid.
- numeric: nonblank cells must be finite decimal numbers; use required as well if blanks are invalid.
- unique: one composite key; missing components and repeat keys are flagged, with the first row number.
- products: quantities times unit prices must match totals within an absolute decimal tolerance.
  For a product rule, missing or nonnumeric operands produce an unverified finding.

The first row is the header. Blank rows are skipped; row numbers start at 1, where
1 is the header (CSV numbers refer to logical records, not physical lines).
Header matching and key comparison are case-sensitive after trimming whitespace.
Multiple sheets require an explicit sheet name. No automatic header detection.
Formulas in checked cells are reported as unverified rather than evaluated;
formula recalculation, currency conversion, merged-cell interpretation and
locale-specific numeric formatting are not supported. Input files are read-only.

## Development

```sh
python -m pip install -e .
python -m unittest discover -s tests -v
```

Bug reports and proposed checks are welcome. Use synthetic files only.
Do not submit confidential workbooks, credentials, or real financial data.
See CONTRIBUTING.md for development and privacy expectations.

## License

MIT, subject to maintainer review before public release.

Initial prototype developed with AI assistance. Public release, maintainership, and ongoing review are the responsibility of the repository owner; adoption and community use are not yet established.
