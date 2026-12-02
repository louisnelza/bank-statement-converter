# Security

Please report vulnerabilities privately through GitHub's
[private vulnerability reporting](https://github.com/louisnelza/bank-statement-converter/security/advisories/new)
rather than a public issue.

This tool handles bank statements, which are personal financial data:

- Never commit real statements or converted CSVs. `.gitignore` excludes `*.csv`, `*.xls*` and `*.pdf`.
- Use made-up data in examples, issues and tests.
- Give PDF passwords with `--ask-password` or `STATEMENT_PASSWORD`, not on the command line.
