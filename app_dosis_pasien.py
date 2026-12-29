# -*- coding: utf-8 -*-
"""Dosis radiasi pasien: baca TECHNOTE_REMARKS -> Excel Radiografi Umum (kV, mAs, BB) dan CT (CTDIvol, DLP)."""
import io, re, itertools
import pandas as pd
import streamlit as st
import bapeten

GENDER = {"f": "F", "p": "F", "m": "M", "l": "M"}
LABELS = {"kv": "kV", "kvp": "kV", "mas": "mAs", "kg": "BB", "bb": "BB", "ctdi": "CTDIvol", "ctdivol": "CTDIvol", "dlp": "DLP"}
NUM = re.compile(r"\d+(?:[.,]\d+)?")

def tokens(text):
    """Pecah remark dengan '/', kembalikan (gender, nama, [(label, angka)])."""
    gender, names, nums = None, [], []
    for part in re.sub(r"_x000D_", " ", str(text), flags=re.I).split("/"):
        part = part.strip()
        if part.lower() in GENDER:
            gender = GENDER[part.lower()]; continue
        found = NUM.findall(part)
        words = re.findall(r"[A-Za-z]+", part)
        label = next((LABELS[w.lower()] for w in words if w.lower() in LABELS), None)
        names += [w for w in words if w.lower() not in LABELS and len(w) > 1]
        for i, n in enumerate(found):
            nums.append((label if i == 0 else None, float(n.replace(",", "."))))
    return gender, " ".join(names), nums

def is_kv(x): return 40 <= x <= 120 and x == int(x)
def is_mas(x): return 0.1 <= x <= 200
def is_bb(x): return 2 <= x <= 200
RULES = {"kV": is_kv, "mAs": is_mas, "BB": is_bb}

def parse_gr(text):
    gender, name, nums = tokens(text)
    out = {"Gender": gender, "Nama di remark": name, "kV": None, "mAs": None, "Berat badan (kg)": None}
    col = {"kV": "kV", "mAs": "mAs", "BB": "Berat badan (kg)"}
    got, free = {}, []
    for lab, x in nums:
        if lab in RULES and lab not in got and RULES[lab](x): got[lab] = x
        else: free.append(x)
    need = [k for k in col if k not in got]
    status, note = "OK", ""
    if len(free) == len(need) and need:
        valid = [dict(zip(need, p)) for p in itertools.permutations(free) if all(RULES[k](v) for k, v in zip(need, p))]
        standard = dict(zip(need, free))
        swapped = standard.get("BB", 99) < 10 <= standard.get("mAs", 0)
        if standard in valid and standard.get("mAs", 0) <= 50 and not swapped:
            got.update(standard)
        else:
            clear = [v for v in valid if v.get("mAs", 0) < 40]
            # hanya isi nilai yang sama di semua kemungkinan
            pool = clear or valid
            for k in need:
                vals = {v[k] for v in pool}
                if len(vals) == 1: got[k] = vals.pop()
            if len(pool) == 1: note = "Urutan diperbaiki"
            else: status, note = "Cek", "Urutan tidak pasti"
    elif len(free) != len(need):
        status, note = "Cek", f"Jumlah angka tidak sesuai ({len(nums)})"
        small = [x for x in free if x < 40 and x != int(x)]
        if "mAs" in need and len(small) == 1: got["mAs"] = small[0]
    for k, v in got.items(): out[col[k]] = v
    if any(out[c] is None for c in col.values()): status = "Cek"
    out.update({"Status": status, "Catatan": note})
    return out

CT5 = re.compile(r"/\s*".join([r"(?<![\d.,])(\d+(?:[.,]\d+)?)[^\d/]{0,6}?"] + [r"(\d+(?:[.,]\d+)?)\s*"] * 4).replace(r"/\s*(", r"/+\s*("))

def parse_ct(text):
    text = re.sub(r"(?<![\d.,])(\d{1,2})[.,](\d{3})(?![\d.,])", r"\1\2", str(text))
    gender, name, nums = tokens(text)
    five = CT5.search(re.sub(r"_x000D_", " ", text, flags=re.I))
    if five: nums = [(None, float(x.replace(",", "."))) for x in five.groups()]
    out = {"Gender": gender, "Nama di remark": name, "CTDIvol (mGy)": None, "DLP (mGy.cm)": None}
    lab = {k: v for k, v in nums if k in ("CTDIvol", "DLP")}
    vals = [v for _, v in nums]
    out["Berat badan (kg)"] = None
    if len(vals) == 5:  # format: inisial/kV/mAs/CTDIvol/DLP/BB (kV dan mAs diabaikan)
        _, _, first, second, bb = vals
        ctdi, dlp = sorted((first, second))  # yang kecil CTDIvol, yang besar DLP
        if 0.5 <= ctdi <= 100 and 10 <= dlp <= 10000 and dlp > ctdi and is_bb(bb):
            out.update({"CTDIvol (mGy)": ctdi, "DLP (mGy.cm)": dlp, "Berat badan (kg)": bb,
                        "Status": "OK", "Catatan": ""})
        else:
            out.update({"Status": "Cek", "Catatan": "Urutan tidak sesuai kV/mAs/CTDI/DLP/BB"})
        return out
    if len(lab) == 2: ctdi, dlp = lab["CTDIvol"], lab["DLP"]
    elif len(vals) == 2: ctdi, dlp = sorted(vals)
    else:
        out.update({"Status": "Cek", "Catatan": f"Jumlah angka tidak sesuai ({len(vals)})"}); return out
    out.update({"CTDIvol (mGy)": ctdi, "DLP (mGy.cm)": dlp})
    ok = 0.5 <= ctdi <= 100 and 10 <= dlp <= 10000 and dlp > ctdi
    note = "" if ok else "Di luar rentang"
    if ok and (ctdi < 10 or dlp < 100): note = "Nilai rendah, pastikan (anak / dosis rendah)"
    out.update({"Status": "OK" if ok else "Cek", "Catatan": note})
    return out

def find_remark_column(df):
    cols = [c for c in df.columns if "TECHNOTE" in str(c).upper()]
    exact = [c for c in cols if "REMARK" in str(c).upper()]
    if exact: return exact[0]
    if not cols: return None
    best = max(cols, key=lambda c: df[c].astype(str).str.count("/").sum())
    return best if df[best].astype(str).str.contains("/").any() else None

def guess_modality(row, mod_col, remark):
    if mod_col:
        m = str(row[mod_col]).strip().upper()
        if m.startswith("CT"): return "CT"
        if m in ("CR", "DX", "DR", "XR") or "GENERAL" in m: return "GR"
        return None
    if CT5.search(re.sub(r"_x000D_", " ", str(remark), flags=re.I)): return "CT"
    gender, _, nums = tokens(remark)
    if len(nums) >= 5: return "CT"
    if len(nums) == 2 and max(v for _, v in nums) > 120 and gender is None: return "CT"
    return "GR"

def to_excel(sheets):
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as w:
        for name, df in sheets.items():
            df.to_excel(w, sheet_name=name, index=False)
            ws = w.sheets[name]; ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(40, max(len(str(c.value or "")) for c in col) + 2)
    return bio.getvalue()

st.set_page_config(page_title="Dosis Radiasi Pasien", layout="wide")
hospital = st.sidebar.text_input("Nama rumah sakit", "Rumah Sakit")
choice = st.sidebar.radio("Jenis pemeriksaan di file", ["Otomatis", "Radiografi Umum", "CT Scan"])
st.title("Dosis radiasi pasien")
st.sidebar.caption("Versi aplikasi: 8")
st.caption(f"{hospital}. Unggah ekspor RIS, periksa hasil baca, lalu unduh Excel.")

ups = st.file_uploader("File Excel / CSV (boleh lebih dari satu)", type=["xlsx", "xls", "csv"], accept_multiple_files=True)
if not ups: st.stop()
frames = []
for f in ups:
    try:
        df_f = pd.read_csv(f) if f.name.lower().endswith(".csv") else pd.read_excel(f)
    except Exception as e:
        st.error(f"{f.name} tidak dapat dibaca: {e}"); continue
    col = find_remark_column(df_f)
    if col is None:
        st.error(f"{f.name}: kolom TECHNOTE_REMARKS tidak ditemukan. File ini dilewati."); continue
    df_f = df_f.rename(columns={col: "TECHNOTE_REMARKS"})
    df_f["File sumber"] = f.name
    frames.append(df_f)
if not frames: st.stop()
src = pd.concat(frames, ignore_index=True)
remark_col = "TECHNOTE_REMARKS"
files_key = "_".join(f"{f.name}{f.size}" for f in ups)
same = src.drop(columns="File sumber").astype(str).duplicated()
if same.any() and st.checkbox(f"Buang {int(same.sum())} baris ganda (semua kolom sama persis)"):
    src = src[~same].reset_index(drop=True); files_key += "_unik"
st.caption(f"{len(frames)} file digabung, {len(src):,} baris.")
mod_col = next((c for c in src.columns if "MODAL" in str(c).upper()), None)

rows = {"GR": [], "CT": []}
empty = skipped = 0
for _, r in src.iterrows():
    remark = r[remark_col]
    if pd.isna(remark) or not str(remark).strip():
        empty += 1; continue
    mod = {"Radiografi Umum": "GR", "CT Scan": "CT"}.get(choice) or guess_modality(r, mod_col, remark)
    if mod is None:
        skipped += 1; continue
    parsed = (parse_gr if mod == "GR" else parse_ct)(remark)
    rows[mod].append({**r.to_dict(), **parsed})

c = st.columns(4)
c[0].metric("Radiografi Umum", len(rows["GR"])); c[1].metric("CT Scan", len(rows["CT"]))
c[2].metric("Remark kosong", empty); c[3].metric("Modalitas lain", skipped)

sheets = {}
tab_read, tab_bapeten = st.tabs(["Hasil baca", "Download BAPETEN"])
with tab_read:
    for key, title in (("GR", "Radiografi Umum"), ("CT", "CT Scan")):
        if not rows[key]: continue
        df = pd.DataFrame(rows[key])
        for col in ("kV", "mAs", "Berat badan (kg)", "CTDIvol (mGy)", "DLP (mGy.cm)"):
            if col in df and col not in src.columns: df[col] = df[col].astype(float)
        st.subheader(title)
        n_check = int((df["Status"] == "Cek").sum())
        if n_check: st.warning(f"{n_check} baris perlu dicek. Isi atau perbaiki nilainya, lalu ubah Status menjadi OK.")
        df = df.sort_values("Status", kind="stable")  # 'Cek' tampil paling atas
        sheets[title] = st.data_editor(df, hide_index=True, key=f"{key}_{files_key}_{choice}")
    if sheets:
        st.download_button("Unduh hasil baca (Excel)", to_excel(sheets), file_name="Dosis_Pasien.xlsx")
    else:
        st.info("Tidak ada baris yang bisa dibaca.")
with tab_bapeten:
    bapeten.menu(src, sheets)
