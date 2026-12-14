# Excel Sheet Splitter v2.2

Replaces the original merger UI. Upload one .xlsx, choose sheets, download one .xlsx per selected sheet, individually or in a ZIP. Original worksheet names and order remain unchanged; if all selected sheets are hidden, the first is made visible.

The engine edits the XLSX Open Packaging Convention directly, preserving the original style/theme parts, worksheet content, rich text, formulas and cached values, table and drawing relationships. Shared string indices and workbook metadata are adjusted, other worksheet relationships and unreachable parts removed. No Excel desktop or openpyxl save operation is required.

Limitations: references to removed sheets (formulas, named ranges, validation, charts, hyperlinks) may stop working or recalculate differently. Some complex formats (pivot, query, external link, macros, dynamic array metadata, embedded objects, chart sheets) are rejected. Workbook-level caches and metadata can contain other information: not a data redaction tool. Not a guarantee of identical rendering. Input limit 50 MiB, expanded limit 200 MiB, combined output limit 150 MiB. Only standard .xlsx. Do not upload confidential data to an unapproved public hosting service.

Deploy using the existing Streamlit Community Cloud app: repository Anank1ng/Excel-Sheet-Merger, main branch, app.py. Local: pip install -r requirements.txt; streamlit run app.py.

## Group with fixed sheets

Select one or more fixed sheets, then select target sheets. Each output contains all fixed sheets plus exactly one target sheet in original workbook order. Fixed sheets are excluded from the target list; filenames follow the target name. Original split mode remains available. Shared strings are remapped collectively per output; simple defined names pointing directly to removed sheets are removed and local names are reindexed. References to excluded sheets may no longer work.

## Custom output filenames

Edit the Output file column in the preview before generating. Custom names are used both for individual downloads and ZIP entries. The ZIP download name is independently editable. Extensions are added automatically. Empty, invalid, reserved or duplicate names are rejected. Worksheet tab names and workbook processing are unchanged. Changing the selection or default prefix may reset the editable preview.
