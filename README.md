# Galvin-Rowley Shortlist Report Formatter

Turns a raw shortlist summary document into a polished, branded Galvin-Rowley shortlist report — preserving the template's fonts, colours, table shading, headers, footers, and page setup. Built for non-technical users: extract the ZIP, double-click one file, get the report.

## Quick start (no coding needed)

1. Right-click the ZIP and choose **Extract All**, then open the extracted folder.
2. Make sure the two input documents are named exactly:
   - `gre-shortlist-full-report.docx` — the source information document
   - `galvin-rowley-shortlist-report-template-edit.docx` — the template/style document
3. Double-click **`START HERE - Generate Report - V6.cmd`**.
4. The output appears as `galvin-rowley-shortlist-report-final.docx` (or `...-final-new.docx` if that already exists).

If nothing appears, open `formatter_run_log.txt` in the same folder — every run is logged there. See also `IF NO OUTPUT - READ THIS.txt`.

## How it works

`run_formatter.py` is a friendly launcher: it finds the input files (tolerating common Windows/OneDrive renamed copies), checks Python and the `python-docx` dependency, and logs everything. It then calls `shortlist_reformatter.py`, which opens the Galvin-Rowley template itself and replaces its placeholders in-place — that's what keeps the styling pixel-close to the original template rather than rebuilding the document from scratch.

## Running manually (optional)

```bash
py shortlist_reformatter.py --source "gre-shortlist-full-report.docx" --template "galvin-rowley-shortlist-report-template-edit.docx" --output "galvin-rowley-shortlist-report-final.docx"
```

Requires Python 3 and `python-docx` (`pip install python-docx`).

## Files

| File | Purpose |
|---|---|
| `START HERE - Generate Report - V6.cmd` | One-click launcher for Windows |
| `run_formatter.py` | User-friendly wrapper: file discovery, checks, logging |
| `shortlist_reformatter.py` | The actual style-preserving formatter |
| `galvin-rowley-shortlist-report-template-edit.docx` | Branded template with placeholders |
| `gre-shortlist-full-report.docx` | Example source document |
| `formatter_run_log.txt` | Run log for troubleshooting |
