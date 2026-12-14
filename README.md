# Excel Sheet Merger — Cloud

Bulk upload .xlsx workbooks, select individual worksheets, preview their output names, and download a single workbook with separate tabs. Duplicate sheet names are suffixed. No Excel desktop required.

## Deploy

Use Streamlit Community Cloud: repository `Anank1ng/Excel-Sheet-Merger`, branch `main`, main file `app.py`. Or locally: `pip install -r requirements.txt` then `streamlit run app.py`.

## Limitations

The cloud engine copies values, formula text, common cell formatting, merged cells, row/column dimensions, validation, standard conditional formatting, tables and print settings. It is not a byte-identical Excel copier. Excel recalculates formula caches. Workbooks with drawings, pivots, external links, connections, custom defined names, duplicate table names or certain formula-reference risks are rejected conservatively. Formula dependencies through indirect references, conditional formatting, validations, or hyperlinks cannot be fully validated. Comments, named styles and other workbook-level settings may differ. Review the result before use. Use the Windows Excel COM edition when maximum fidelity is required. Files are processed in server memory; do not upload confidential workbooks to an unapproved public service.

## Version 1.1

Different workbook themes, indexed palettes and date systems no longer block merging. Common theme-based colors and Latin fonts are resolved to explicit source values, using the first selected workbook's theme and date system for output. Recognized date values are converted by openpyxl; raw date serials, date-dependent formulas, default blank-cell formatting and theme-dependent table styles may differ. Review output. Simple local formulas are allowed when duplicate sheet names are renamed; potentially cross-sheet or indirect formulas remain guarded.
