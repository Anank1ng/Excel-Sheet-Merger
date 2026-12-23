import hashlib
from pathlib import Path

import streamlit as st

from splitter import ExcelPackage, split_selected, safe_name
from naming import rename_plan
from session_reset import UPLOAD_KEY, reset_processing_state, sync_source

from merge_ui import render_merger
from naming_ui import render_naming

st.set_page_config(page_title="Excel Sheet Tools", page_icon="📗", layout="wide")
st.title("Excel Sheet Tools")
st.caption("v3.1.2 · Pisahkan, gabungkan, atau ubah nama file Excel")
split_tab, merge_tab, naming_tab = st.tabs(["✂️ Excel Splitter", "📗 Excel Merger", "📝 Excel Naming Convention"])


def render_splitter():
    st.write('Pisahkan atau kelompokkan sheet dari satu workbook tanpa membangun ulang format cell.')

    def on_source_change():
        reset_processing_state(st.session_state)


    file = st.file_uploader(
        'Upload Excel workbook (.xlsx)',
        type=['xlsx'],
        accept_multiple_files=False,
        key=UPLOAD_KEY,
        on_change=on_source_change,
    )
    if file is None:
        sync_source(st.session_state, None)
        st.info('Upload satu file Excel untuk memulai.')
        return

    raw = file.getvalue()
    file_key = hashlib.sha256(raw).hexdigest()
    sync_source(st.session_state, (file.name, file_key))
    try:
        package = ExcelPackage(raw)
    except Exception as exc:
        st.error(f'Workbook tidak dapat diproses: {exc}')
        return

    mode = st.radio('Processing mode', ['Split individual sheets', 'Group with fixed sheets'], horizontal=True, key='processing_mode')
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
    prefix = st.checkbox('Tambahkan nama workbook sebagai awalan nama file', value=False, key='output_prefix')
    stem = safe_name(Path(file.name).stem)
    plan = package.filenames(selected, stem + ' - ' if prefix else '', fixed=fixed)
    if mode == 'Group with fixed sheets' and not fixed:
        st.warning('Pilih minimal satu fixed sheet.')
        plan = []
    if not selected:
        st.info('Pilih minimal satu target sheet.')
    st.subheader('Nama file Excel hasil (.xlsx)')
    if plan:
        st.caption('Isi nama masing-masing file Excel sebelum generate. Nama tab sheet tetap asli.')
        names = []
        with st.container(border=True):
            for target, (group, default_name) in zip(selected, plan):
                indices = group if isinstance(group, tuple) else (group,)
                label = ' + '.join(package.sheets[i]['name'] for i in indices)
                left, right = st.columns([1, 2])
                with left:
                    st.caption('Isi workbook')
                    st.write(label)
                with right:
                    name = st.text_input(
                        f'Nama Excel untuk {package.sheets[target]["name"]}',
                        value=default_name[:-5],
                        key=f'excel-name-{file_key}-{mode}-{target}-{int(prefix)}',
                        max_chars=235,
                    )
                    names.append(name)
        try:
            plan = rename_plan(plan, names)
        except ValueError as exc:
            st.error(str(exc))
            plan = []
        if plan:
            st.subheader('Preview file Excel yang akan didownload')
            st.dataframe([{'Isi workbook': ' + '.join(package.sheets[i]['name'] for i in (group if isinstance(group, tuple) else (group,))), 'Nama file Excel': name} for group, name in plan], hide_index=True, width="stretch")
    st.info('Data, style, tema, tabel, gambar dan chart yang terhubung ke sheet dipertahankan melalui struktur asli XLSX. Urutan tab mengikuti workbook sumber. Jika semua sheet hasil tersembunyi, sheet pertama dibuat visible.')
    st.warning('Formula, named range, atau chart yang merujuk sheet yang tidak ikut dalam file dapat berubah atau tidak berfungsi. Workbook kompleks tertentu ditolak. Hasil bukan sarana redaksi data rahasia: metadata dan cache workbook dapat tetap tersimpan. Periksa hasil sebelum dibagikan.')
    signature = ('2.4', file_key, tuple(plan))
    result = st.session_state.get('split_result')
    if result and result[0] != signature:
        st.session_state.pop('split_result', None)
    if st.button('Generate grouped files' if mode == 'Group with fixed sheets' else 'Split selected sheets', type='primary', disabled=not plan):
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



with split_tab:
    render_splitter()
with merge_tab:
    render_merger()

with naming_tab:
    render_naming()
