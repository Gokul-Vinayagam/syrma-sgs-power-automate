# Contributing

Contributions, bug fixes for Power Automate expression edge cases, and additional workflow templates are welcome.

## Guidelines

1. **No confidential data:** Never commit internal corporate workbook filenames, employee directories, supplier scores, tenant IDs, or personal email addresses. Use placeholder values (`@example.com`, `Table1`, `YOUR_FILE_ID`).
2. **Preserve schema compatibility:** Keep workflow definitions aligned with Microsoft Logic Apps / Power Automate WDL syntax and verify changes locally before opening a pull request.
3. **Run local checks:**

```bash
python -m unittest discover -s tests -v
```
