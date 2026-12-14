import hashlib
from pathlib import Path

import streamlit as st

from splitter import ExcelPackage, split_selected, safe_name
from naming import normalize_filename, rename_plan

st.set_page_config(page_title='Excel Sheet Splitter', page_icon='📗', layout='wide')
st.title('Excel Sheet Splitter')
st.caption('Version 2.2 · Split, Group & Rename')
st.write('Pisahkan atau kelompokkan sheet dari satu workbook tanpa membangun ulang format cell.')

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

mode = st.radio('Processing mode', ['Split individual sheets', 'Group with fixed sheets'], horizontal=True)
fixed = []
if mode == 'Group with fixed sheets':
    st.subheader('Fixed sheets')
    fixed = st.multiselect('Sheet yang selalu ikut di setiap file hasil', options=list(range(len(package.sheets))), default=[0], format_func=lambda i: package.sheets[i]['name'], key=f'fixed-{file_key}')
    st.caption('Contoh: pilih Sheet1 sebagai fixed, lalu Sheet2 dan Sheet3 sebagai target. Hasil: Sheet1 + Sheet2 dan Sheet1 + Sheet3.')

targets = [s for s in package.sheets if s['index'] not in fixed]
keys = [f'group-target-{file_key}-{mode}-{s["index"]}' for s in targets]
for key in keys:
    if key not in st.session_state:
        st.session_state[key] = True

def select_all(value):
    for key in keys:
        st.session_state[key] = value

st.subheader('Target sheets' if mode == 'Group with fixed sheets' else 'Select sheets')
a, b = st.columns(2)
a.button('Select all', on_click=select_all, args=(True,))
b.button('Deselect all', on_click=select_all, args=(False,))
selected = []
with st.container(border=True):
    for sheet, key in zip(targets, keys):
        label = sheet['name']
        if sheet['state'] != 'visible':
            label += f' ({sheet["state"]})'
        if st.checkbox(label, key=key):
            selected.append(sheet['index'])

a, b, c = st.columns(3)
a.metric('Total sheets', len(package.sheets))
b.metric('Fixed sheets' if mode == 'Group with fixed sheets' else 'Selected sheets', len(fixed) if mode == 'Group with fixed sheets' else len(selected))
c.metric('Output Excel files', len(selected))
prefix = st.checkbox('Tambahkan nama workbook sebagai awalan nama file', value=False)
stem = safe_name(Path(file.name).stem)
plan = package.filenames(selected, stem + ' - ' if prefix else '', fixed=fixed)
if mode == 'Group with fixed sheets' and not fixed:
    st.warning('Pilih minimal satu fixed sheet.')
    plan = []
if not selected:
    st.info('Pilih minimal satu target sheet.')
st.subheader('Output preview & file names')
zip_name = None
if plan:
    st.caption('Double-click kolom Output file untuk mengubah nama setiap Excel. Ekstensi .xlsx ditambahkan otomatis. Nama tab di dalam Excel tetap asli.')
    rows = [{'Sheets in output': ' + '.join(package.sheets[i]['name'] for i in (group if isinstance(group, tuple) else (group,))), 'Output file': name} for group, name in plan]
    editor_id = hashlib.sha256(repr((file_key, mode, tuple(plan))).encode()).hexdigest()
    edited = st.data_editor(rows, key=f'output-names-{editor_id}', hide_index=True, use_container_width=True, num_rows='fixed', disabled=['Sheets in output'], column_config={'Output file': st.column_config.TextColumn('Output file (editable)', required=True)})
    try:
        plan = rename_plan(plan, [row['Output file'] for row in edited])
    except ValueError as exc:
        st.error(str(exc))
        plan = []
    requested_zip = st.text_input('ZIP file name', value=stem + '_Split.zip', key=f'zip-name-{file_key}')
    try:
        zip_name = normalize_filename(requested_zip, '.zip')
    except ValueError as exc:
        st.error(str(exc))
    if plan:
        st.caption('Nama final: ' + ', '.join(name for _, name in plan[:3]) + (f' (+{len(plan)-3} file lainnya)' if len(plan) > 3 else ''))
st.info('Data, style, tema, tabel, gambar dan chart yang terhubung ke sheet dipertahankan melalui struktur asli XLSX. Urutan tab mengikuti workbook sumber. Jika semua sheet hasil tersembunyi, sheet pertama dibuat visible.')
st.warning('Formula, named range, atau chart yang merujuk sheet yang tidak ikut dalam file dapat berubah atau tidak berfungsi. Workbook kompleks tertentu ditolak. Hasil bukan sarana redaksi data rahasia: metadata dan cache workbook dapat tetap tersimpan. Periksa hasil sebelum dibagikan.')
signature = ('2.2', file_key, tuple(plan))
result = st.session_state.get('split_result')
if result and result[0] != signature:
    st.session_state.pop('split_result', None)
if st.button('Generate grouped files' if mode == 'Group with fixed sheets' else 'Split selected sheets', type='primary', disabled=not plan or not zip_name):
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
if result and result[0] == signature and zip_name:
    _, files, archive = result
    st.success(f'{len(files)} Excel files ready to download.')
    st.download_button('Download all (.zip)', archive, file_name=zip_name, mime='application/zip', type='primary')
    with st.expander('Download individual Excel files'):
        for i, (name, data) in enumerate(files):
            st.download_button(name, data, file_name=name, mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key=f'download-{file_key}-{i}')
