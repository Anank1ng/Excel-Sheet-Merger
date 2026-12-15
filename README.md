# Excel Sheet Splitter v2.4

Replaces the original merger UI. Upload one .xlsx, choose sheets, download one .xlsx per selected sheet, individually or in a ZIP. Original worksheet names and order remain unchanged; if all selected sheets are hidden, the first is made visible.

The engine edits the XLSX Open Packaging Convention directly, preserving the original style/theme parts, worksheet content, rich text, formulas and cached values, table and drawing relationships. Shared string indices and workbook metadata are adjusted, other worksheet relationships and unreachable parts removed. No Excel desktop or openpyxl save operation is required.

Limitations: references to removed sheets (formulas, named ranges, validation, charts, hyperlinks) may stop working or recalculate differently. Some complex formats (pivot, query, external link, macros, dynamic array metadata, embedded objects, chart sheets) are rejected. Workbook-level caches and metadata can contain other information: not a data redaction tool. Not a guarantee of identical rendering. Input limit 50 MiB, expanded limit 200 MiB, combined output limit 150 MiB. Only standard .xlsx. Do not upload confidential data to an unapproved public hosting service.

Deploy using the existing Streamlit Community Cloud app: repository Anank1ng/Excel-Sheet-Merger, main branch, app.py. Local: pip install -r requirements.txt; streamlit run app.py.

## Group with fixed sheets

Select one or more fixed sheets, then select target sheets. Each output contains all fixed sheets plus exactly one target sheet in original workbook order. Fixed sheets are excluded from the target list; filenames follow the target name. Original split mode remains available. Shared strings are remapped collectively per output; simple defined names pointing directly to removed sheets are removed and local names are reindexed. References to excluded sheets may no longer work.

## Custom Excel filenames

Each selected target has its own clearly labeled text input for the output .xlsx filename. The exact validated filename appears in the preview, individual downloads, and ZIP entries. The .xlsx extension is added automatically. Empty, invalid, reserved or duplicate names are rejected. ZIP archive names are automatic. Worksheet names and the workbook processing engine are unchanged.

## Full session reset

Removing the uploaded workbook with X or replacing it clears all application processing state (previous output bytes, processing mode, fixed and target selections, filename inputs and prefix). The uploader widget itself is left under Streamlit's control. A subsequent upload, including the same workbook, starts with defaults. Normal reruns and download actions retain processing state while the source and output plan stay unchanged. This is a per-session reset, not a browser refresh or a server-wide cache purge.

Run the reset unit tests with `python -m unittest discover -s tests -p test_session_reset.py`.
