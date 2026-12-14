import hashlib
from pathlib import Path

import streamlit as st

from splitter import ExcelPackage, split_selected, safe_name

st.set_page_config(page_title='Excel Sheet Splitter', page_icon='📗', layout='wide')
st.title('Excel Sheet Splitter')
st.caption('Version 2.0 · One worksheet, one Excel file')
st.write('Pisahkan sheet dari satu workbook menjadi beberapa file Excel tanpa membangun ulang format cell.')

file = st.file_uploader('Upload Excel workbook (.xlsx)', type=['xlsx'], accept_multiple_files=False)
if file is None:
    st.session_state.pop('split_result', None)
    st.info('Upload satu file Excel untuk memulai.')
    st.stop()

raw = file.getvalue()
file_key = hashlib.sha256(raw).hexdigest()
if st.session_state.get('split_file') != file_key:
    st.session_state.pop('split_result', None)
    st.session_state['split_file'] = file_key
try:
    package = ExcelPackage(raw)
except Exception as exc:
    st.error(f'Workbook tidak dapat diproses: {exc}')
    st.stop()

keys = [f'split-{file_key}-{s["index"]}' for s in package.sheets]
for key in keys:
    if key not in st.session_state:
        st.session_state[key] = True

def select_all(value):
    for key in keys:
        st.session_state[key] = value

st.subheader('Select sheets')
a, b = st.columns(2)
a.button('Select all', on_click=select_all, args=(True,))
b.button('Deselect all', on_click=select_all, args=(False,))
selected = []
with st.container(border=True):
    for sheet, key in zip(package.sheets, keys):
        label = sheet['name']
        if sheet['state'] != 'visible':
            label += f' ({sheet["state"]} → visible)'
        if st.checkbox(label, key=key):
            selected.append(sheet['index'])

a, b, c = st.columns(3)
a.metric('Total sheets', len(package.sheets))
b.metric('Selected sheets', len(selected))
c.metric('Output Excel files', len(selected))
prefix = st.checkbox('Tambahkan nama workbook sebagai awalan nama file', value=False)
stem = safe_name(Path(file.name).stem)
plan = package.filenames(selected, stem + ' - ' if prefix else '')
st.subheader('Output preview')
if plan:
    st.dataframe([{'Sheet': package.sheets[i]['name'], 'Output file': name} for i, name in plan], hide_index=True, use_container_width=True)
st.info('Data, style, tema, tabel, gambar dan chart yang terhubung ke sheet dipertahankan melalui struktur asli XLSX. Sheet tersembunyi dibuat visible karena setiap file harus memiliki satu sheet yang terlihat.')
st.warning('Formula atau chart yang merujuk sheet lain mungkin tidak berfungsi setelah dipisah. Workbook kompleks tertentu ditolak. Hasil bukan sarana redaksi data rahasia: metadata dan cache workbook dapat tetap tersimpan. Periksa hasil sebelum dibagikan.')
signature = (file_key, tuple(plan))
result = st.session_state.get('split_result')
if result and result[0] != signature:
    st.session_state.pop('split_result', None)
if st.button('Split selected sheets', type='primary', disabled=not plan):
    st.session_state.pop('split_result', None)
    bar = st.progress(0, text='Splitting workbook...')
    try:
        files, archive = split_selected(package, plan, lambda done, total: bar.progress(done / total, text=f'Processed {done}/{total} sheets'))
        st.session_state['split_result'] = (signature, files, archive)
        bar.empty()
    except Exception as exc:
        bar.empty()
        st.error(f'Split failed: {exc}')

result = st.session_state.get('split_result')
if result and result[0] == signature:
    _, files, archive = result
    st.success(f'{len(files)} Excel files ready to download.')
    st.download_button('Download all (.zip)', archive, file_name=stem + '_Split.zip', mime='application/zip', type='primary')
    with st.expander('Download individual Excel files'):
        for i, (name, data) in enumerate(files):
            st.download_button(name, data, file_name=name, mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key=f'download-{file_key}-{i}')
