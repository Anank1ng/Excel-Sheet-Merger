from hashlib import sha256
import streamlit as st
from merger import check_names, inspect_files, merge, suggest
from naming import normalize_filename


def clear_merge(full=False):
    state = st.session_state
    for k in list(state):
        if k.startswith("merge_") and (full or k not in ("merge_files", "merge_mode")):
            del state[k]


def source_changed():
    if not st.session_state.get("merge_files"):
        clear_merge()
    st.session_state.pop("merge_result", None)


def table_options():
    st.subheader("3 · Atur tabel")
    a, b, c = st.columns(3)
    header = a.number_input("Baris header", 1, 1048575, 1, key="merge_header")
    start = b.number_input(
        "Baris data pertama", 1, 1048576, header + 1, key="merge_start"
    )
    skip = c.number_input(
        "Lewati baris terakhir per sheet", 0, 1048575, 0, key="merge_skip"
    )
    by = st.radio(
        "Cocokkan kolom berdasarkan",
        ["Nama header", "Posisi kolom"],
        horizontal=True,
        key="merge_match",
    )
    st.caption(
        "Header hanya diambil dari sheet pertama. Lebar kolom mengikuti sheet pertama. Rumus A1 dipetakan ke posisi baru."
    )
    a, b = st.columns(2)
    blank = a.checkbox("Lewati baris kosong", True, key="merge_blank")
    dedup = a.checkbox(
        "Hapus baris duplikat",
        key="merge_dedup",
        help="Membandingkan isi sel termasuk teks rumus, sebelum kolom tambahan.",
    )
    uniform = a.checkbox(
        "Gunakan format baris data pertama untuk semua baris", key="merge_uniform"
    )
    values = a.checkbox(
        "Ganti rumus dengan nilai tersimpan",
        key="merge_values",
        help="Nilai mengikuti penghitungan terakhir di Excel. Pastikan file sudah dihitung ulang dan disimpan.",
    )
    file = b.checkbox("Tambah kolom Source File", key="merge_origin")
    sheet = b.checkbox("Tambah kolom Source Sheet", key="merge_sheet")
    number = b.checkbox("Tambah nomor urut", key="merge_number")
    name = st.text_input(
        "Nama sheet hasil", "All Data", max_chars=31, key="merge_title"
    )
    return dict(
        header=header,
        start=start,
        skip=skip,
        position=by == "Posisi kolom",
        blank=blank,
        dedup=dedup,
        uniform=uniform,
        values=values,
        file=file,
        sheet=sheet,
        number=number,
        name=name,
    )


def render_merger():
    state = st.session_state
    mode = st.radio(
        "Metode penggabungan",
        ["Separate Sheets", "Single Sheet"],
        horizontal=True,
        key="merge_mode",
    )
    single = mode == "Single Sheet"
    st.caption(
        "Susun tabel ke bawah dengan satu header."
        if single
        else "Setiap sheet terpilih menjadi tab tersendiri di satu workbook."
    )
    files = st.file_uploader(
        "1 · Upload satu atau beberapa file Excel",
        type=["xlsx"],
        accept_multiple_files=True,
        key="merge_files",
        on_change=source_changed,
    )
    if not files:
        return
    st.button("Reset Merger", on_click=clear_merge, args=(True,), key="merge_reset")
    ids = [sha256(f.getbuffer()).hexdigest() for f in files]
    if len(ids) != len(set(ids)):
        st.warning(
            "Ada file dengan isi identik. Hapus salinan duplikat untuk melanjutkan."
        )
        return
    try:
        if state.get("merge_ids") != ids:
            state.merge_catalog = inspect_files(files)
            state.merge_ids = ids
        catalog = state.merge_catalog
    except Exception as e:
        st.error(f"Gagal membaca Excel: {e}")
        return
    items = [(i, s) for i, sheets in enumerate(catalog) for s in sheets]
    st.subheader("2 · Pilih sheet")
    choice = st.radio(
        "Ambil dari setiap file",
        ["Semua", "Sheet pertama", "Nama tertentu", "Manual"],
        horizontal=True,
        key="merge_choice",
    )
    selected = items

    def label(x):
        i, s = x
        return f"{i+1}. {files[i].name}  /  {s}"

    if choice == "Sheet pertama":
        selected = [(i, s[0]) for i, s in enumerate(catalog)]
    if choice == "Nama tertentu":
        name = st.selectbox(
            "Nama sheet", list(dict.fromkeys(s for _, s in items)), key="merge_specific"
        )
        selected = [x for x in items if x[1].casefold() == name.casefold()]
        if len(selected) < len(files):
            st.warning(
                "Sheet tidak ditemukan di: "
                + ", ".join(
                    files[i].name
                    for i, s in enumerate(catalog)
                    if not any(j == i for j, _ in selected)
                )
            )
    if choice == "Manual":
        selected = []
        for i, s in items:
            if st.checkbox(label((i, s)), True, key=f"merge_pick_{ids[i]}_{s}"):
                selected.append((i, s))
    for col, title, value in zip(
        st.columns(4),
        ["File", "Total sheet", "Dipilih", "Ukuran"],
        [
            len(files),
            len(items),
            len(selected),
            f"{sum(f.size for f in files)/1048576:.1f} MB",
        ],
    ):
        col.metric(title, value)
    if not selected:
        st.info("Pilih minimal satu sheet.")
        return
    order = st.radio(
        "Urutan",
        ["Unggahan", "Alfabetis", "Kustom"],
        horizontal=True,
        key="merge_order",
    )
    if order == "Alfabetis":
        selected = sorted(
            selected, key=lambda x: (files[x[0]].name.casefold(), x[1].casefold())
        )
    if order == "Kustom":
        ranks = [
            st.number_input(
                label(x),
                1,
                len(selected),
                j,
                key=f"merge_order_{ids[x[0]]}_{x[1]}_{len(selected)}",
            )
            for j, x in enumerate(selected, 1)
        ]
        if len(set(ranks)) != len(ranks):
            st.warning("Gunakan nomor urut berbeda untuk setiap sheet.")
            return
        selected = [x for _, x in sorted(zip(ranks, selected))]
    if single:
        opt = table_options()
        names = [opt["name"]] * len(selected)
    else:
        opt = None
        st.subheader("3 · Nama tab hasil")
        methods = [
            "Nama file",
            "Nama sheet asli",
            "File + sheet",
            "Nomor otomatis",
            "Kustom",
        ]
        method = methods.index(
            st.selectbox("Pola penamaan", methods, key="merge_method")
        )
        a, b = st.columns(2)
        prefix = a.text_input("Awalan", key="merge_prefix")
        suffix = b.text_input("Akhiran", key="merge_suffix")
        if st.button("Reset nama tab", key="merge_restore"):
            for k in list(state):
                if k.startswith("merge_tab_"):
                    del state[k]
        defaults = suggest(
            [(files[i].name, s) for i, s in selected], method, prefix, suffix
        )
        names = []
        with st.container(border=True):
            for x, default in zip(selected, defaults):
                i, s = x
                a, b = st.columns(2)
                a.text(label(x))
                key = f"merge_tab_{ids[i]}_{s}_{method}_{default}"
                names.append(
                    b.text_input(
                        "Nama tab untuk " + label(x),
                        default,
                        max_chars=31,
                        key=key,
                        label_visibility="collapsed",
                    )
                )
    plan = [(*x, n) for x, n in zip(selected, names)]
    st.subheader("4 · Periksa hasil")
    filename = st.text_input(
        "Nama file Excel (.xlsx)",
        "Consolidated Report" if single else "Merged Workbook",
        key="merge_filename_" + mode,
    )
    st.dataframe(
        [
            {"File": files[i].name, "Sheet asal": s, "Sheet hasil": n}
            for i, s, n in plan
        ],
        hide_index=True,
        width="stretch",
    )
    try:
        filename = normalize_filename(filename, ".xlsx")
        check_names([names[0]] if single else names)
    except ValueError as e:
        st.error(str(e))
        return
    st.caption(
        "Separate Sheets menyalin gambar, bentuk dan grafik standar. Single Sheet hanya menggabungkan data tabel tanpa objek visual. Format bersyarat, validasi data dan proteksi standar ikut disalin. Gunakan Separate Sheets jika proteksi berbeda. Pivot dan referensi kompleks dapat menghalangi proses. Periksa kembali tampilan dan rumus setelah Excel menghitung ulang."
    )
    signature = (ids, plan, opt, filename)
    if state.get("merge_result", (None,))[0] != signature:
        state.pop("merge_result", None)
    if st.button("Gabungkan Excel", type="primary", key="merge_run"):
        state.pop("merge_result", None)
        bar = st.progress(0, text="Memeriksa data dan menyalin sheet…")
        try:
            state.merge_result = (signature, *merge(files, plan, opt, bar.progress))
        except Exception as e:
            st.error(f"Penggabungan dihentikan: {e}")
        finally:
            bar.empty()
    if "merge_result" in state:
        _, data, summary, notes, preview = state.merge_result
        for note in notes:
            st.warning(note)
        st.success(f"{filename} · {summary}")
        if preview:
            st.caption("Pratinjau · maksimal 10 baris data dan 30 kolom")
            st.dataframe(preview, hide_index=True, width="stretch")
        st.download_button(
            "Download Excel",
            data,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="merge_download",
            type="primary",
        )
