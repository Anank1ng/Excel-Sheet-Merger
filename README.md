# Excel Sheet Tools v3.1.4

Run with `pip install -r requirements.txt` and `streamlit run app.py`. Test with `python -m unittest discover -s tests`.

## Excel Naming Convention

Upload .xlsx, .xlsm, .xlsb or .xls files. Check the server file count. If the list is visible but the next step does not appear, click **Proses unggahan** to resubmit widget state without clearing the session. Files are sorted by original filename by default, with Report.xlsx before Report (1).xlsx, (2) and (10). The editor and preview show matching row numbers. Upload and manual order remain available. Changing the file list restores natural order. Use Urutkan ulang berdasarkan nama above the editor to reapply it. Each position in a Sequential List maps to one file in that order. Paste a column or separate values with commas. Missing, blank or extra entries block ZIP generation.

By default the source filename is omitted and only the original extension is kept. Choose **Nama asli** to include the original stem. Empty output names block ZIP generation.

Use the five initial Free Text suffix columns for per-file edits. Add, move or remove prefixes and suffixes and choose Fixed Text, Sequential List or Auto Numbering where needed. Empty components are skipped. Base name overrides replace only the stem. Final overrides replace the entire pattern. The original extension is retained.

Check the preview for duplicate and invalid names, then generate the ZIP. Workbook contents are copied byte-for-byte. The tool does not validate workbook structure or update external links that refer to old filenames. Reset Naming clears only this tab.

## Excel Merger

Upload standard XLSX workbooks (50 MB combined, 200 MB expanded). Choose all sheets, the first in each workbook, a shared name or individual sheets. Sort by upload order, alphabetically or manually. Review the output and download a named XLSX.

- **Separate Sheets** uses filenames by default. Edit each tab name or apply a prefix, suffix or numbering. The merger copies common cell styles, dimensions, merged ranges and standard A1 formulas. Select referenced tabs from the same file so their formulas can be remapped. Table names are regenerated.
- **Single Sheet** stacks flat tables under one header. Set header, first data row and trailing rows to skip per sheet. Choose matching by unique header or column position. Optional duplicate removal compares cell contents including formula text before source columns are added. Values-only uses Excel's last cached results. Recalculate in Excel first. Column widths follow the first sheet. Excel Tables become ordinary ranges.

The merger uses openpyxl. Review the output in Excel before sharing. Formulas are recalculated by Excel. A workbook uses a single theme. Advanced objects, named ranges, print settings, cached values and other extensions may be lost or altered. Separate Sheets carries over standard drawing parts, images and charts and remaps chart references. Single Sheet omits drawing objects and warns when present. Standard conditional formatting, data validation and sheet protection are copied. Single Sheet maps rules to retained rows and requires compatible protection. Unsupported objects, pivots and complex formula references can block merging. Use a simplified copy if necessary. Removing all uploads clears the corresponding tool's processing state independently.

## Excel Splitter

Upload one .xlsx, choose sheets, download one .xlsx per selected sheet, individually or in a ZIP. Original worksheet names and order remain unchanged; if all selected sheets are hidden, the first is made visible.

The engine edits the XLSX Open Packaging Convention directly, preserving the original style/theme parts, worksheet content, rich text, formulas and cached values, table and drawing relationships. Shared string indices and workbook metadata are adjusted, other worksheet relationships and unreachable parts removed. No Excel desktop or openpyxl save operation is required.

Limitations: references to removed sheets (formulas, named ranges, validation, charts, hyperlinks) may stop working or recalculate differently. Some complex formats (pivot, query, external link, macros, dynamic array metadata, embedded objects, chart sheets) are rejected. Workbook-level caches and metadata can contain other information: not a data redaction tool. Not a guarantee of identical rendering. Input limit 50 MiB, expanded limit 200 MiB, combined output limit 150 MiB. Only standard .xlsx. Do not upload confidential data to an unapproved public hosting service.

Deploy using the existing Streamlit Community Cloud app: repository Anank1ng/Excel-Sheet-Merger, main branch, app.py. Local: pip install -r requirements.txt; streamlit run app.py.

## Group with fixed sheets

Select one or more fixed sheets, then select target sheets. Each output contains all fixed sheets plus exactly one target sheet in original workbook order. Fixed sheets are excluded from the target list; filenames follow the target name. Original split mode remains available. Shared strings are remapped collectively per output; simple defined names pointing directly to removed sheets are removed and local names are reindexed. References to excluded sheets may no longer work.

## Custom Excel filenames

Each selected target has its own clearly labeled text input for the output .xlsx filename. The exact validated filename appears in the preview, individual downloads, and ZIP entries. The .xlsx extension is added automatically. Empty, invalid, reserved or duplicate names are rejected. ZIP archive names are automatic. Worksheet names and the workbook processing engine are unchanged.

## Full session reset

Removing the uploaded workbook with X or replacing it clears Splitter processing state (previous output bytes, processing mode, fixed and target selections, filename inputs and prefix). The uploader widget itself is left under Streamlit's control. A subsequent upload, including the same workbook, starts with defaults. Normal reruns and download actions retain processing state while the source and output plan stay unchanged. This is a per-session reset, not a browser refresh or a server-wide cache purge.

Run the reset unit tests with `python -m unittest discover -s tests -p test_session_reset.py`.

