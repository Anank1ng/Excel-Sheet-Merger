# Excel Sheet Merger — Cloud

Bulk upload .xlsx workbooks, select individual worksheets, preview their output names, and download a single workbook with separate tabs. Duplicate sheet names are suffixed. No Excel desktop required.

## Deploy

Use Streamlit Community Cloud: repository `Anank1ng/Excel-Sheet-Merger`, branch `main`, main file `app.py`. Or locally: `pip install -r requirements.txt` then `streamlit run app.py`.

## Limitations

The cloud engine copies values, formula text, common cell formatting, merged cells, row/column dimensions, validation, standard conditional formatting, tables and print settings. It is not a byte-identical Excel copier. Excel recalculates formula caches. Workbooks with drawings, pivots, external links, connections, custom defined names, incompatible themes/date systems, duplicate table names or certain formula-reference risks are rejected conservatively. Formula dependencies through indirect references, conditional formatting, validations, or hyperlinks cannot be fully validated. Comments, named styles and other workbook-level settings may differ. Review the result before use. Use the Windows Excel COM edition when maximum fidelity is required. Files are processed in server memory; do not upload confidential workbooks to an unapproved public service.
