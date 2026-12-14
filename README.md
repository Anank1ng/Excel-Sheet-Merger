# Excel Sheet Splitter v2.0

Replaces the original merger UI. Upload one .xlsx, choose sheets, download one .xlsx per selected sheet, individually or in a ZIP. Original worksheet names remain unchanged; hidden sheets become visible in their standalone files.

The engine edits the XLSX Open Packaging Convention directly, preserving the original style/theme parts, worksheet content, rich text, formulas and cached values, table and drawing relationships. Shared string indices and workbook metadata are adjusted, other worksheet relationships and unreachable parts removed. No Excel desktop or openpyxl save operation is required.

Limitations: references to removed sheets (formulas, named ranges, validation, charts, hyperlinks) may stop working or recalculate differently. Some complex formats (pivot, query, external link, macros, dynamic array metadata, embedded objects, chart sheets) are rejected. Workbook-level caches and metadata can contain other information: not a data redaction tool. Not a guarantee of identical rendering. Input limit 50 MiB, expanded limit 200 MiB, combined output limit 150 MiB. Only standard .xlsx. Do not upload confidential data to an unapproved public hosting service.

Deploy using the existing Streamlit Community Cloud app: repository Anank1ng/Excel-Sheet-Merger, main branch, app.py. Local: pip install -r requirements.txt; streamlit run app.py.
