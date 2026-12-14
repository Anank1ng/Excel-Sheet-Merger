import hashlib
from pathlib import Path

import streamlit as st
from merger import read_workbook, plan_sheets, merge_workbooks

st.set_page_config(page_title='Excel Sheet Merger', page_icon='📗', layout='wide')
st.title('Excel Sheet Merger')
st.caption('Version 1.1')
st.caption('Upload multiple Excel workbooks, select worksheets, and download one combined workbook.')
files = st.file_uploader('Upload Excel files (.xlsx)', type=['xlsx'], accept_multiple_files=True)
if not files:
    st.info('Upload satu atau beberapa file Excel untuk memulai.')
    st.stop()
if sum(f.size for f in files) > 100 * 1024**2:
    st.error('Total ukuran upload maksimal 100 MB.')
    st.stop()
books = []
valid = []
for i, file in enumerate(files):
    raw = file.getvalue()
    key = f'{i}-{hashlib.sha256(raw).hexdigest()}'
    try:
        books.append(read_workbook(raw))
        valid.append((file.name, key))
    except Exception as exc:
        st.error(f'{file.name}: {exc}')
if not books:
    st.stop()
if len(books) != len(files):
    st.warning('File yang tidak dapat diproses tidak akan masuk hasil. Hapus file tersebut sebelum melanjutkan.')
    st.stop()

keys = [[f'sheet-{key}-{j}' for j in range(len(book.sheetnames))] for (_, key), book in zip(valid, books)]
for book, group in zip(books, keys):
    for ws, key in zip(book.worksheets, group):
        if key not in st.session_state:
            st.session_state[key] = ws.sheet_state == 'visible'


def select(group, value):
    for key in group:
        st.session_state[key] = value


left, right = st.columns(2)
left.button('Select all', on_click=select, args=([k for group in keys for k in group], True))
right.button('Deselect all', on_click=select, args=([k for group in keys for k in group], False))
selections = []
for (name, key), book, group in zip(valid, books, keys):
    with st.expander(f'{name} · {len(group)} sheets', expanded=True):
        a, b = st.columns(2)
        a.button('Select all', key=f'all-{key}', on_click=select, args=(group, True))
        b.button('Deselect all', key=f'none-{key}', on_click=select, args=(group, False))
        chosen = []
        for ws, widget in zip(book.worksheets, group):
            label = ws.title + (f' ({ws.sheet_state})' if ws.sheet_state != 'visible' else '')
            if st.checkbox(label, key=widget):
                chosen.append(ws.title)
        selections.append(chosen)
plan = plan_sheets(books, selections)
total = sum(len(b.sheetnames) for b in books)
a, b, c, d = st.columns(4)
a.metric('Files', len(books))
b.metric('Total sheets', total)
c.metric('Selected', len(plan))
d.metric('Excluded', total-len(plan))
st.subheader('Output workbook')
if plan:
    st.dataframe([{'Source file':valid[i][0], 'Source sheet':old, 'Output sheet':new} for i, old, new in plan], hide_index=True, use_container_width=True)
filename = st.text_input('Output file name', 'Merged_Workbook.xlsx')
filename = Path(filename.replace('\\', '/')).name.strip() or 'Merged_Workbook.xlsx'
if not filename.lower().endswith('.xlsx'):
    filename += '.xlsx'
st.caption('Mode cloud: format cell umum disalin. Formula cache dihitung ulang oleh Excel; fitur kompleks atau workbook yang tidak kompatibel ditolak. Kesetiaan format 100% tidak dijamin.')
active_books = [books[i] for i in dict.fromkeys(i for i, _, _ in plan)]
if active_books:
    first = active_books[0]
    if any(b.loaded_theme != first.loaded_theme or b._colors != first._colors for b in active_books):
        st.info('Tema atau palet warna berbeda terdeteksi. Warna dan font umum dikonversi dari tema sumber; tampilan tabel dan format berbasis tema tertentu mungkin berbeda.')
    if any(b.epoch != first.epoch for b in active_books):
        st.warning('Sistem tanggal berbeda. Nilai tanggal yang dikenali Excel disesuaikan; periksa angka serial tanggal dan formula tanggal pada hasil.')
signature = ('1.1', tuple(key for _, key in valid), tuple(tuple(s) for s in selections))
if st.button('Merge selected sheets', type='primary', disabled=not plan):
    st.session_state.pop('result', None)
    try:
        with st.spinner('Merging worksheets...'):
            output, _ = merge_workbooks(books, selections)
        st.session_state['result'] = (signature, output)
    except Exception as exc:
        st.error(f'Merge failed: {exc}')
result = st.session_state.get('result')
if result and result[0] == signature:
    st.success(f'Success! {len(plan)} sheets are ready to download.')
    st.download_button('Download Excel', data=result[1], file_name=filename, mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', type='primary')
for book in books:
    book.close()
