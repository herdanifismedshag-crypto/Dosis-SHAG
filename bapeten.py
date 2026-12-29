"""Menu Download BAPETEN: filter lalu isi template asli (template_gr.xlsx / template_ct.xlsx)."""
import io, os, re, zipfile
from copy import copy
import openpyxl, pandas as pd, streamlit as st

HERE = os.path.dirname(os.path.abspath(__file__))
NONE = "(tidak ada)"
FIELDS = {
    "Kode Pasien": ["PATIENT_ID", "PAT_ID", "PID", "MRN", "NO_RM", "RM", "PATIENT_NO"],
    "Nama Pasien": ["PATIENT_NAME", "PAT_NAME", "PATIENT_NM", "NAMA"],
    "Jenis pemeriksaan": ["STUDY_DESC", "EXAM_DESC", "DESCRIPTION", "EXAM_NAME", "REQUEST_NAME", "PEMERIKSAAN", "BODYPART"],
    "Body part": ["BODYPART", "BODY_PART", "ANATOMI"],
    "Tanggal": ["SCAN_DTTM", "ARRIVE_DTTM", "STUDY_DATE", "STUDY_DTTM", "EXAM_DATE", "TANGGAL"],
    "Gender": ["SEX", "GENDER", "JENIS_KELAMIN"],
    "Umur": ["AGE", "UMUR", "USIA"],
    "Tanggal lahir": ["BIRTH", "DOB", "LAHIR"],
    "Berat badan": ["WEIGHT", "BERAT", "BB"],
}

def guess(columns, keys):
    for k in keys:
        for c in columns:
            name = "_" + re.sub(r"[^A-Z0-9]+", "_", str(c).upper()) + "_"
            if f"_{k}_" in name or (len(k) > 4 and k in name): return c
    return NONE

def age_years(v):
    m = re.search(r"\d+(?:[.,]\d+)?", str(v))
    if not m: return None
    x, s = float(m.group().replace(",", ".")), str(v).upper()
    if re.search(r"\d\s*(M|BL|BULAN)", s): x /= 12
    elif re.search(r"\d\s*(D|HR|HARI)", s): x /= 365
    return int(x)

def to_date(v):
    """Tanggal ISO (2026-03-04) dibaca tahun-bulan-hari, selain itu hari-bulan-tahun."""
    if pd.isna(v): return pd.NaT
    if isinstance(v, str):
        v = v.strip()
        return pd.to_datetime(v, errors="coerce", dayfirst=not re.match(r"\d{4}", v))
    return pd.to_datetime(v, errors="coerce")

def gender(v):
    s = str(v).strip().upper()
    if s in ("F", "P", "FEMALE", "PEREMPUAN", "WANITA"): return "Female"
    if s in ("M", "L", "MALE", "LAKI-LAKI", "PRIA"): return "Male"
    return None

CHEST_KV = "Chest (PA/AP menurut kV)"
OTHER = "Lainnya (tidak dilaporkan)"
ANATOMY = [  # (kata kunci, proyeksi yang ada di daftar, nama dasar)
    (r"CHEST|THORAX|TORAKS", ("AP", "PA"), "Chest"), (r"ABDOMEN", ("AP",), "Abdomen"),
    (r"ANKLE", ("AP",), "Ankle joint"), (r"ANTEBRACHI|FOREARM", ("AP",), "Antebrachia"),
    (r"BNO|KUB", ("AP",), "BNO"), (r"CERVICAL|SERVIKAL|C[- ]SPINE", ("AP", "LAT"), "Cervical"),
    (r"FEMUR", ("AP",), "Femur"), (r"GENU|KNEE", ("AP", "LAT"), "Genu"),
    (r"LUMB|L[- ]SPINE", ("AP", "LAT"), "Lumbar Spine"), (r"MANUS|HAND", ("AP",), "Manus"),
    (r"PEDIS|FOOT", ("AP",), "Pedis"), (r"PELVI", ("AP",), "Pelvis"), (r"SHOULDER", (), "Shoulder"),
    (r"SKULL|CRANIUM|SCHEDEL|KEPALA", ("AP", "LAT"), "Skull"),
    (r"CRURIS|TIBIA|FIBULA", (), "GR-Cruris/Tibia Fibula"), (r"WRIST", ("AP",), "Wrist joint"),
    (r"WATER", (), "Waters"),
]
STANDARD = ["Abdomen AP", "Ankle joint AP", "Antebrachia AP", "BNO AP", "Chest AP", "Chest PA",
            "Cervical LAT", "Cervical AP", "Femur AP", "Genu AP", "Genu LAT", "Lumbar Spine AP",
            "Lumbar Spine LAT", "Manus AP", "Pedis AP", "Pelvis AP", "Shoulder", "Skull AP",
            "Skull LAT", "GR-Cruris/Tibia Fibula", "Wrist joint AP", "Waters"]

def categorize(desc, part):
    """Nama baku dari deskripsi (atau body part). None bila tidak pasti."""
    desc, part = str(desc).upper().replace("_", " "), str(part).upper().replace("_", " ")
    for text in (desc, part):
        hits = [a for a in ANATOMY if re.search(r"\b(?:" + a[0] + ")", text)]
        if hits: break
    if len(hits) != 1: return None
    _, projections, base = hits[0]
    if not projections: return base
    found = {x[:3] for x in re.findall(r"\b(AP|PA|LAT(?:ERAL)?)\b", desc)}
    if not found: return f"{base} {projections[0]}" if len(projections) == 1 else None
    match = [x for x in projections if x in found]
    return f"{base} {match[0]}" if len(match) == 1 and len(found) == 1 else None

CT_STANDARD = ["CT Abdomen Kontras", "CT Abdomen Nonkontras", "CT Abdo Pelvis Kontras",
               "CT Abdo Pelvis Nonkontras", "CT Cardiac Studies Kontras", "CT Chest Kontras",
               "CT Chest Nonkontras", "CT Head Kontras", "CT Head Nonkontras", "CT Neck Kontras",
               "CT Urologi Nonkontras"]
CT_ANATOMY = [(r"ABDO", "Abdomen"), (r"CARDIAC|CORONAR|JANTUNG|CTCA", "Cardiac Studies"),
              (r"CHEST|THORAX|TORAKS", "Chest"), (r"HEAD|BRAIN|KEPALA", "Head"), (r"NECK|LEHER", "Neck"),
              (r"UROLOG|UROGRA|STONOGRA|KUB", "Urologi")]
NO_CONTRAST = r"\b(?:NON[- ]?(?:KONTRAS|CONTRAST)|TANPA KONTRAS|WITHOUT CONTRAST|W/O CONTRAST|PLAIN|POLOS)\b"
CONTRAST = r"\b(?:KONTRAS|CONTRAST|CE)\b|\+ ?C\b"

def categorize_ct(desc, part):
    """Nama baku CT. None bila anatomi atau status kontras tidak jelas."""
    desc, part = str(desc).upper().replace("_", " "), str(part).upper().replace("_", " ")
    for text in (desc, part):
        hits = [base for key, base in CT_ANATOMY if re.search(r"\b(?:" + key + ")", text)]
        if "Urologi" in hits: hits = ["Urologi"]
        if "Abdomen" in hits and re.search(r"PELVI", text):
            hits[hits.index("Abdomen")] = "Abdo Pelvis"
        if hits: break
    if len(hits) != 1: return None
    plain = bool(re.search(NO_CONTRAST, desc))
    contrast = bool(re.search(CONTRAST, re.sub(NO_CONTRAST, " ", desc)))
    if plain == contrast: return None
    name = f"CT {hits[0]} {'Kontras' if contrast else 'Nonkontras'}"
    return name if name in CT_STANDARD else None

def fill(template, records, columns):
    wb = openpyxl.load_workbook(os.path.join(HERE, template))
    ws = wb["Sheet1"]
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= 5: ws.unmerge_cells(str(rng))
    styles = [copy(ws.cell(5, j)._style) for j in range(1, len(columns) + 2)]
    for i, rec in enumerate(records):
        values = [i + 1] + [rec.get(c) for c in columns]
        for j, v in enumerate(values, 1):
            cell = ws.cell(5 + i, j)
            cell._style = copy(styles[j - 1])
            cell.value = None if v is None or pd.isna(v) else v
    bio = io.BytesIO(); wb.save(bio)
    return bio.getvalue()

def menu(src, sheets):
    if not sheets:
        st.info("Belum ada data terbaca."); return
    mod = st.radio("Modalitas", list(sheets), horizontal=True)
    ct = mod == "CT Scan"
    df = sheets[mod].copy()

    with st.expander("Kolom di file Anda (periksa sekali)", expanded=True):
        cols, grid, pick = list(src.columns), st.columns(4), {}
        for i, (field, keys) in enumerate(FIELDS.items()):
            options = [NONE] + cols
            pick[field] = grid[i % 4].selectbox(field, options, index=options.index(guess(cols, keys)), key=f"map_{field}")
    get = lambda f: df[pick[f]] if pick[f] != NONE and pick[f] in df.columns else pd.Series(None, index=df.index, dtype=object)

    c1, c2 = st.columns(2)
    bayi_max = c1.number_input("Bayi: usia maksimal (tahun)", 0, 10, 4)
    adult_min = c2.number_input("Dewasa: usia minimal (tahun)", 10, 25, 15)

    out = pd.DataFrame(index=df.index)
    out["code"], out["name"] = get("Kode Pasien"), get("Nama Pasien")
    out["exam"] = get("Jenis pemeriksaan").fillna("TANPA NAMA").astype(str).str.strip().str.upper()
    date = pd.to_datetime(get("Tanggal").map(to_date))
    out["date"] = date
    out["gender"] = df["Gender"].map(gender).fillna(get("Gender").map(gender))
    age = get("Umur").map(age_years)
    if pick["Tanggal lahir"] != NONE:
        born = pd.to_datetime(get("Tanggal lahir").map(to_date))
        age = age.fillna((date - born).dt.days // 365.25)
    out["age"] = pd.to_numeric(age, errors="coerce")
    out["weight"] = pd.to_numeric(get("Berat badan"), errors="coerce")
    if "Berat badan (kg)" in df:
        out["weight"] = pd.to_numeric(df["Berat badan (kg)"], errors="coerce").fillna(out["weight"])
    out.loc[out["weight"] <= 0, "weight"] = None
    doses = ["CTDIvol (mGy)", "DLP (mGy.cm)"] if ct else ["kV", "mAs"]
    for c in doses: out[c] = pd.to_numeric(df[c], errors="coerce")
    out["category"] = out["age"].map(lambda a: None if pd.isna(a) else "Bayi" if a <= bayi_max else "Dewasa" if a >= adult_min else "Anak")
    standard, classify = (CT_STANDARD, categorize_ct) if ct else (STANDARD, categorize)
    text = lambda f: get(f).fillna("").astype(str).str.strip()
    pairs = list(zip(text("Jenis pemeriksaan"), text("Body part")))
    table = pd.DataFrame(sorted(set(pairs)), columns=["Deskripsi di file", "Body part"])
    table["Jumlah"] = [pairs.count((a, b)) for a, b in zip(table["Deskripsi di file"], table["Body part"])]
    table["Jenis pemeriksaan"] = [classify(a, b) for a, b in zip(table["Deskripsi di file"], table["Body part"])]
    if not ct:
        for i, (a, b) in enumerate(zip(table["Deskripsi di file"], table["Body part"])):
            view_free = re.sub(r"\b(?:AP|PA)\b", " ", a.upper().replace("_", " "))
            if categorize(f"{view_free} PA", b) == "Chest PA":
                table.at[i, "Jenis pemeriksaan"] = CHEST_KV
        standard_options = [CHEST_KV] + standard
    else:
        standard_options = standard
    st.markdown("**Kategori per anatomi** (lengkapi yang kosong)")
    table = st.data_editor(table, hide_index=True, key=f"anat_{mod}_{hash(tuple(pairs))}",
                           disabled=["Deskripsi di file", "Body part", "Jumlah"],
                           column_config={"Jenis pemeriksaan": st.column_config.SelectboxColumn(options=standard_options + [OTHER])})
    chosen = {(r["Deskripsi di file"], r["Body part"]): r["Jenis pemeriksaan"] for _, r in table.iterrows()}
    out["exam"] = [chosen[x] if pd.notna(chosen[x]) else "" for x in pairs]
    if not ct:  # aturan chest: kV > 100 = PA, kV < 100 = AP, tepat 100 tidak ditentukan
        is_chest = out["exam"].isin([CHEST_KV, "Chest PA", "Chest AP"])
        out.loc[is_chest, "exam"] = out.loc[is_chest, "kV"].map(
            lambda kv: "Chest PA" if kv > 100 else "Chest AP" if kv < 100 else "")
        out["view"] = out["exam"].map({"Chest PA": "PA", "Chest AP": "AP"})
        out["position"] = out["exam"].map({"Chest PA": "Standing", "Chest AP": "Supine"})
        out["fdd"] = 150
    bad = (df["Status"] != "OK") | out[doses].isna().any(axis=1)

    f1, f2 = st.columns([2, 1])
    exams = f1.multiselect("Jenis pemeriksaan", sorted(set(out["exam"]) - {"", OTHER}, key=lambda x: standard.index(x) if x in standard else 99), placeholder="Semua jenis pemeriksaan", key=f"ex_{mod}")
    cat = f2.selectbox("Kategori usia", ["Dewasa", "Anak", "Bayi", "Semua kategori"], key=f"cat_{mod}")
    g1, g2, g3 = st.columns(3)
    start = g1.date_input("Dari tanggal", value=None, format="DD/MM/YYYY", key=f"d1_{mod}")
    end = g2.date_input("Sampai tanggal", value=None, format="DD/MM/YYYY", key=f"d2_{mod}")
    with_name = g3.checkbox("Sertakan nama pasien", True)
    no_weight = g3.checkbox("Sertakan data tanpa berat badan", False)
    phase = st.selectbox("No of Phase untuk semua baris CT yang diunduh", ["", "0", "1", "2", "3", ">=4"]) if ct else None

    reason = pd.Series("", index=out.index)
    def drop(mask, text):
        reason.loc[mask & (reason == "")] = text
    drop(bad, "Status Cek atau dosis kosong")
    drop(out["exam"].isin(["", OTHER]), "Jenis pemeriksaan belum dikategorikan / tidak dilaporkan")
    if exams: drop(~out["exam"].isin(exams), "Di luar filter jenis pemeriksaan")
    if start or end: drop(out["date"].isna(), "Tanggal kosong / tidak terbaca")
    if start: drop(out["date"] < pd.Timestamp(start), "Di luar rentang tanggal")
    if end: drop(out["date"] >= pd.Timestamp(end) + pd.Timedelta(days=1), "Di luar rentang tanggal")
    drop(out["gender"].isna(), "Gender kosong")
    drop(out["age"].isna(), "Umur kosong")
    if not no_weight: drop(out["weight"].isna(), "Berat badan kosong")
    if cat != "Semua kategori": drop(out["category"] != cat, "Kategori usia lain")

    m1, m2, m3 = st.columns(3)
    m1.metric("Total baris", len(out)); m2.metric("Ikut diunduh", int((reason == "").sum())); m3.metric("Tidak ikut", int((reason != "").sum()))
    if (reason != "").any():
        with st.expander("Kenapa ada baris yang tidak ikut?", expanded=True):
            st.dataframe(reason[reason != ""].value_counts().rename_axis("Alasan").reset_index(name="Jumlah"), hide_index=True)
            excluded = df.loc[reason != ""].assign(Alasan=reason[reason != ""])
            st.download_button("Unduh daftar baris yang tidak ikut (CSV)", excluded.to_csv(index=False).encode("utf-8-sig"),
                               file_name="Tidak_ikut.csv", key=f"ex_csv_{mod}")
    out = out[reason == ""]
    if out.empty:
        st.info("Tidak ada data yang memenuhi filter."); return
    if ct and not phase:
        st.warning("No of Phase wajib di template BAPETEN. Pilih nilainya, atau isi di Excel setelah diunduh.")

    out = out.assign(phase=phase or None, name=out["name"] if with_name else None)
    template = "template_ct.xlsx" if ct else "template_gr.xlsx"
    if ct:
        columns = ["code", "name", "gender", "age", "weight", "phase"] + doses
    else:  # kolom None sengaja dikosongkan: Posisi, Proyeksi, FDD, mA, s, Skin Dose, DAP
        columns = ["code", "name", "gender", "age", "weight", "position", "view", "fdd", "kV", None, None, "mAs", None, None]
    files, summary = {}, []
    for (exam, category), g in out.groupby(["exam", "category"]):
        safe = re.sub(r"[^A-Za-z0-9]+", "_", exam).strip("_")
        files[f"BAPETEN_{'CT' if ct else 'GR'}_{safe}_{category}.xlsx"] = fill(template, g.to_dict("records"), columns)
        summary.append({"Jenis pemeriksaan": exam, "Kategori": category, "Jumlah data": len(g),
                        "Keterangan": "OK" if len(g) >= 10 else "Kurang dari 10 data"})
    st.dataframe(pd.DataFrame(summary), hide_index=True)
    if len(files) == 1:
        name, data = next(iter(files.items()))
        st.download_button("Unduh Excel BAPETEN", data, file_name=name, type="primary")
    else:
        bio = io.BytesIO()
        with zipfile.ZipFile(bio, "w") as z:
            for name, data in files.items(): z.writestr(name, data)
        st.download_button(f"Unduh {len(files)} file BAPETEN (ZIP)", bio.getvalue(), file_name="BAPETEN.zip", type="primary")
