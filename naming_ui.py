import streamlit as st
from batch_naming import (
    BASE_METHODS,
    NO_ORIGINAL,
    EXTENSIONS,
    METHODS,
    archive,
    natural_key,
    plan_names,
)
from naming import normalize_filename


def reset(keep_upload=False):
    state = st.session_state
    for key in list(state):
        if key.startswith("rename_") and not (keep_upload and key == "rename_files"):
            del state[key]


NAME_ORDER = "Nama file (1, 2, 10)"


def sort_by_name():
    state = st.session_state
    state.rename_order = NAME_ORDER
    state.pop("rename_layout", None)
    state.pop("rename_result", None)


def changed():
    if not st.session_state.get("rename_files"):
        reset(True)
    st.session_state.pop("rename_result", None)


def change_parts(side, idx, action):
    state = st.session_state
    ids = state["rename_" + side]
    if action == "add":
        ids.append(str(state.rename_next))
        state.rename_next += 1
    elif action == "remove":
        ids.pop(idx)
    else:
        j = idx + action
        ids[idx], ids[j] = ids[j], ids[idx]


def parts(side):
    state = st.session_state
    ids = state["rename_" + side]
    settings = []
    with st.expander(f"{side} · {len(ids)} komponen"):
        for idx, uid in enumerate(ids):
            key = "rename_part_" + uid
            label = f"{side} {idx+1}"
            a, b, c, d, e = st.columns([3, 5, 1, 1, 1], vertical_alignment="bottom")
            method = a.selectbox(label, METHODS, key=key)
            item = dict(side=side, id=uid, label=label, method=method)
            if method == "Fixed Text":
                item["text"] = b.text_input("Teks seluruh file", key=key + "_text")
            elif method == "Sequential List":
                item["text"] = b.text_area(
                    "Pisahkan dengan koma atau baris baru",
                    placeholder="Jan, Feb, Mar, Apr",
                    height=90,
                    key=key + "_list",
                )
            elif method == "Auto Numbering":
                u, v = b.columns(2)
                item["start"] = u.number_input("Mulai", 0, value=1, key=key + "_start")
                item["digits"] = v.number_input(
                    "Digit minimum", 1, 12, 2, key=key + "_digits"
                )
            else:
                b.caption("Isi per file di tabel langkah 3.")
            for col, icon, action, disabled, help_text in [
                (c, "↑", -1, idx == 0, "Naik"),
                (d, "↓", 1, idx == len(ids) - 1, "Turun"),
                (e, "×", "remove", False, "Hapus"),
            ]:
                col.button(
                    icon,
                    key=key + icon,
                    on_click=change_parts,
                    args=(side, idx, action),
                    disabled=disabled,
                    help=f"{help_text} {label}",
                )
            settings.append(item)
        st.button(
            f"＋ Tambah {side}",
            key="rename_add_" + side,
            on_click=change_parts,
            args=(side, None, "add"),
        )
    return settings


def edit_table(files, items):
    state = st.session_state
    free = {s["id"]: s["label"] for s in items if s["method"] == "Free Text"}
    columns = {"base": "Nama dasar", **free, "final": "Nama akhir manual"}
    layout = ([f.file_id for f in files], list(columns.items()))
    if state.get("rename_layout") != layout:
        state.rename_layout = layout
        state.rename_rev = state.get("rename_rev", 0) + 1
        previous = state.get("rename_edits", {})
        state.rename_seed = [
            {
                "position": position,
                "source": f.name,
                **{k: previous.get(f.file_id, {}).get(k, "") for k in columns},
            }
            for position, f in enumerate(files, 1)
        ]
    config = {
        k: st.column_config.TextColumn(label, width="medium")
        for k, label in columns.items()
    }
    config["position"] = st.column_config.NumberColumn("No.", width="small", pinned=True)
    config["source"] = st.column_config.TextColumn(
        "File asli", width=380, pinned=True
    )
    edited = st.data_editor(
        state.rename_seed,
        column_config=config,
        disabled=["position", "source"],
        hide_index=True,
        num_rows="fixed",
        key=f"rename_grid_{state.rename_rev}",
        width="stretch",
    )
    saved = state.setdefault("rename_edits", {})
    for f, row in zip(files, edited):
        saved.setdefault(f.file_id, {}).update(row)
    return edited


def render_naming():
    state = st.session_state
    st.caption(
        "Ubah nama file sekaligus. Isi workbook disalin langsung ke ZIP tanpa dibuka atau disimpan ulang."
    )
    files = st.file_uploader(
        "1 · Upload file Excel",
        type=list(EXTENSIONS),
        accept_multiple_files=True,
        key="rename_files",
        on_change=changed,
    )
    # Keep the retry action outside the file gate. A click sends the current
    # uploader widget state again, even if automatic processing did not run.
    process, clear = st.columns(2)
    retry = process.button(
        "Proses unggahan", key="rename_process", type="primary", width="stretch"
    )
    clear.button("Reset Naming", on_click=reset, key="rename_reset", width="stretch")
    if not files:
        if retry:
            st.warning(
                "Server belum menerima file. Tunggu sampai unggahan selesai, lalu tekan Proses unggahan lagi. "
                "Jika masih 0, tekan Reset Naming dan unggah bertahap dengan tombol +."
            )
        else:
            st.info(
                "0 file diterima server. Jika file sudah tampil di atas dan langkah 2 belum muncul, tekan Proses unggahan."
            )
        return
    if retry:
        # Rebuild the editor using saved per-file values, not stale widget state.
        state.pop("rename_layout", None)
    st.success(
        f"{len(files)} file diterima server · {sum(f.size for f in files)/1048576:.2f} MB. "
        "Periksa jumlah dan urutannya sebelum memberi nama."
    )
    state.setdefault("rename_Prefix", [])
    state.setdefault("rename_Suffix", [str(i) for i in range(5)])
    state.setdefault("rename_next", 5)
    # Older sessions can retain upload order and editor rows with no position.
    batch = tuple(f.file_id for f in files)
    if state.get("rename_sorted_batch") != batch:
        sort_by_name()
        state.rename_sorted_batch = batch
    order = st.radio(
        "Urutan untuk daftar dan nomor",
        [NAME_ORDER, "Unggahan", "Manual"],
        horizontal=True,
        key="rename_order",
    )
    if order == NAME_ORDER:
        files = sorted(files, key=lambda f: natural_key(f.name))
        st.caption("Nama tanpa nomor muncul lebih dulu, lalu (1), (2), hingga (10) dan seterusnya. Periode mengikuti nomor baris di tabel.")
    elif order == "Manual":
        ranks = [
            st.number_input(
                f.name, 1, len(files), i, key=f"rename_rank_{f.file_id}_{len(files)}"
            )
            for i, f in enumerate(files, 1)
        ]
        if len(set(ranks)) != len(files):
            st.warning("Gunakan nomor urut berbeda untuk tiap file.")
            return
        files = [f for _, f in sorted(zip(ranks, files))]
    st.subheader("2 · Pola nama")
    a, b = st.columns(2)
    base = {"method": a.selectbox("Nama dasar", BASE_METHODS, key="rename_base")}
    if base["method"] == NO_ORIGINAL:
        a.caption("Nama asli hanya untuk referensi. Isi prefix, suffix, atau nama baru di tabel.")
    elif base["method"] == "Fixed Text":
        base["text"] = a.text_input(
            "Nama bersama", placeholder="TB", key="rename_fixed"
        )
    elif base["method"] == "Find & Replace":
        base["find"] = a.text_input("Cari", key="rename_find")
        base["replace"] = a.text_input("Ganti dengan", key="rename_replace")
    separators = {
        "Tanda hubung (-)": "-",
        "Garis bawah (_)": "_",
        "Spasi": " ",
        "Titik (.)": ".",
        "Tanpa pemisah": "",
        "Kustom": None,
    }
    sep = separators[b.selectbox("Pemisah", list(separators), key="rename_sep")]
    if sep is None:
        sep = b.text_input("Pemisah kustom", value=" - ", key="rename_custom")
    st.caption(
        "Untuk periode bulanan, buka Suffix lalu pilih Sequential List dan tempel Jan, Feb, Mar, Apr. Komponen kosong dilewati."
    )
    items = parts("Prefix") + parts("Suffix")
    title, action = st.columns([3, 2])
    title.subheader("3 · Edit per file")
    action.button(
        "Urutkan ulang berdasarkan nama",
        key="rename_sort_now",
        on_click=sort_by_name,
        width="stretch",
    )
    st.text(f"Baris 1 · {files[0].name}")

    st.caption(
        "Tempel kolom dari Excel dengan Ctrl+V. Nama dasar kosong mengikuti pola di atas. Nama akhir manual menggantikan seluruh pola. Ekstensi asli tetap dipakai."
    )
    edited = edit_table(files, items)
    originals = [f.name for f in files]
    names, issues, errors = plan_names(originals, edited, base, items, sep)
    st.subheader("4 · Pratinjau dan unduh")
    if not any(names) and not errors:
        st.info("Isi nama baru di langkah 2 atau 3 sebelum membuat ZIP.")
        state.pop("rename_result", None)
    for message in errors:
        st.error(message)
    st.dataframe(
        [
            {
                "No.": position,
                "File asli": src,
                "Nama di ZIP": dest,
                "Status": issue or ("Daftar belum lengkap" if errors else "Siap"),
            }
            for position, (src, dest, issue) in enumerate(zip(originals, names, issues), 1)
        ],
        hide_index=True,
        width="stretch",
    )
    st.caption(
        f"{len(files)} file · {sum(a!=b for a,b in zip(originals,names))} nama berubah · {sum(bool(i) for i in issues)} nama bermasalah"
    )
    zipname = st.text_input("Nama ZIP", "Renamed Excel", key="rename_zip")
    try:
        zipname = normalize_filename(zipname, ".zip")
    except ValueError as e:
        st.error(str(e))
        zipname = None
    sig = ([(f.file_id, n) for f, n in zip(files, names)], zipname)
    blocked = bool(errors or any(issues) or not zipname)
    if blocked or state.get("rename_result", (None,))[0] != sig:
        state.pop("rename_result", None)
    if st.button("Buat ZIP", type="primary", disabled=blocked, key="rename_run"):
        with st.spinner("Menyiapkan ZIP…"):
            state.rename_result = (sig, archive(files, names))
    if "rename_result" in state:
        st.download_button(
            f"Download {zipname}",
            state.rename_result[1],
            file_name=zipname,
            mime="application/zip",
            key="rename_download",
            on_click="ignore",
        )
