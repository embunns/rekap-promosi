import streamlit as st
import json
import io
import re
import pdfplumber
from groq import Groq
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime

# ─── Page config ─────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Rekap Formulir Usulan Promosi",
    page_icon="📋",
    layout="wide",
)

# ─── Styling ──────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(135deg, #1a3a5c 0%, #2d6a9f 100%);
        padding: 1.5rem 2rem;
        border-radius: 12px;
        margin-bottom: 1.5rem;
        color: white;
    }
    .main-header h1 { margin: 0; font-size: 1.8rem; font-weight: 700; }
    .main-header p  { margin: 0.3rem 0 0; opacity: 0.85; font-size: 0.95rem; }
    .stat-card {
        background: white;
        border: 1px solid #e0e7ef;
        border-radius: 10px;
        padding: 1rem 1.2rem;
        text-align: center;
        box-shadow: 0 1px 4px rgba(0,0,0,0.06);
    }
    .stat-number { font-size: 2rem; font-weight: 700; color: #2d6a9f; }
    .stat-label  { font-size: 0.8rem; color: #666; margin-top: 2px; }
    div[data-testid="stFileUploader"] {
        border: 2px dashed #2d6a9f;
        border-radius: 10px;
        padding: 0.5rem;
    }
    .stButton > button {
        background: linear-gradient(135deg, #1a3a5c, #2d6a9f);
        color: white; border: none; border-radius: 8px;
        padding: 0.6rem 1.8rem; font-weight: 600; font-size: 1rem;
    }
    .stButton > button:hover { opacity: 0.9; }
</style>
""", unsafe_allow_html=True)

# ─── Header ───────────────────────────────────────────────────────────────────
st.markdown("""
<div class="main-header">
    <h1>📋 Rekap Formulir Usulan Promosi</h1>
    <p>Upload satu atau banyak file PDF · Ekstraksi otomatis dengan Groq AI (Gratis) · Export ke Excel</p>
</div>
""", unsafe_allow_html=True)

# ─── Groq API Key (gratis di console.groq.com) ───────────────────────────────
GROQ_API_KEY = st.secrets["GROQ_API_KEY"]

# ─── Prompt ───────────────────────────────────────────────────────────────────
SYSTEM_PROMPT = """Kamu adalah asisten ekstraksi data dari formulir Usulan Promosi karyawan.
Ekstrak semua data dari teks formulir dan kembalikan HANYA JSON valid (tanpa markdown, tanpa komentar).

Format JSON yang diharapkan:
{
  "divisi": "",
  "tanggal": "",
  "nama_kandidat": "",
  "nomor_pokok": "",
  "unit_kerja": "",
  "jabatan_saat_ini": "",
  "job_grade_saat_ini": "",
  "unit_kerja_usulan": "",
  "jabatan_usulan": "",
  "job_grade_usulan": "",
  "kompetensi": {
    "technical_functional_acumen": {"skala": null, "bukti": ""},
    "strategic_problem_solving": {"skala": null, "bukti": ""},
    "communication_influence": {"skala": null, "bukti": ""},
    "adaptability_agility": {"skala": null, "bukti": ""},
    "execution_delivery": {"skala": null, "bukti": ""},
    "skor_rata_rata_kompetensi": null
  },
  "core_values": {
    "integritas_etika_kerja": {"skala": null, "observasi": ""},
    "kolaborasi_teamwork": {"skala": null, "observasi": ""},
    "orientasi_pelanggan": {"skala": null, "observasi": ""},
    "pengembangan_tim": {"skala": null, "observasi": ""},
    "skor_rata_rata_core_values": null
  },
  "sertifikasi": "",
  "kekuatan_utama": "",
  "kesenjangan_area_pengembangan": "",
  "tingkat_kesiapan_promosi": "",
  "pengusul_nama": "",
  "pengusul_nomor_pokok": "",
  "pengusul_jabatan": ""
}

Untuk skala, gunakan nilai numerik (bisa desimal seperti 3.5). Jika tidak ada data, gunakan null atau string kosong."""


def pdf_to_text(pdf_bytes: bytes) -> str:
    """Extract text from PDF using pdfplumber."""
    text_parts = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                text_parts.append(t)
    return "\n\n".join(text_parts)


def extract_from_pdf(pdf_bytes: bytes, filename: str) -> dict:
    """Extract text then send to Groq LLM."""
    pdf_text = pdf_to_text(pdf_bytes)
    if not pdf_text.strip():
        raise ValueError("Tidak ada teks yang bisa diekstrak dari PDF ini (mungkin PDF scan/gambar).")

    client = Groq(api_key=GROQ_API_KEY)
    response = client.chat.completions.create(
        model="llama-3.3-70b-versatile",
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user",   "content": f"Ekstrak data dari formulir berikut:\n\n{pdf_text}"},
        ],
        temperature=0,
        max_tokens=4096,
    )

    raw = response.choices[0].message.content.strip()
    raw = re.sub(r"^```[a-zA-Z]*\n?", "", raw)
    raw = re.sub(r"\n?```$", "", raw)
    return json.loads(raw)


# ─── Excel builder ────────────────────────────────────────────────────────────
HEADER_FILL  = PatternFill("solid", fgColor="1A3A5C")
ALT_ROW_FILL = PatternFill("solid", fgColor="EBF3FB")
WHITE_FILL   = PatternFill("solid", fgColor="FFFFFF")
HEADER_FONT  = Font(name="Calibri", bold=True, color="FFFFFF", size=10)
BODY_FONT    = Font(name="Calibri", size=9)
CENTER       = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT         = Alignment(horizontal="left",   vertical="center", wrap_text=True)
THIN         = Side(style="thin", color="BFD7ED")
BORDER       = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _cell(ws, row, col, value, font=None, fill=None, align=None):
    c = ws.cell(row=row, column=col, value=value)
    if font:  c.font  = font
    if fill:  c.fill  = fill
    if align: c.alignment = align
    c.border = BORDER
    return c


def build_excel(records: list) -> bytes:
    wb = openpyxl.Workbook()

    # ── Sheet 1: Ringkasan ────────────────────────────────────────────────────
    ws = wb.active
    ws.title = "Ringkasan"
    ws.freeze_panes = "A3"

    ws.merge_cells("A1:W1")
    c = ws["A1"]
    c.value = f"REKAP USULAN PROMOSI  –  Dibuat: {datetime.now().strftime('%d %B %Y %H:%M')}"
    c.font  = Font(name="Calibri", bold=True, size=13, color="1A3A5C")
    c.alignment = CENTER

    headers = [
        ("No", 5), ("Nama Kandidat", 22), ("Nomor Pokok", 12),
        ("Divisi", 22), ("Unit Kerja", 22), ("Jabatan Saat Ini", 20),
        ("Job Grade", 9), ("Jabatan Usulan", 20), ("Job Grade Usulan", 12),
        ("Tanggal", 12),
        ("Tech\nAcumen", 9), ("Strategic\nProblem", 9), ("Comm &\nInfluence", 9),
        ("Adapt &\nAgility", 9), ("Exec &\nDelivery", 9), ("Avg\nKomp.", 9),
        ("Integritas", 9), ("Kolaborasi", 9), ("Cust\nFocus", 9),
        ("People\nDev", 9), ("Avg\nCV", 9),
        ("Kesiapan\nPromosi", 16), ("Pengusul", 20),
    ]
    for col_idx, (label, width) in enumerate(headers, 1):
        _cell(ws, 2, col_idx, label, font=HEADER_FONT, fill=HEADER_FILL, align=CENTER)
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 36

    for i, rec in enumerate(records, 1):
        row  = i + 2
        fill = ALT_ROW_FILL if i % 2 == 0 else WHITE_FILL
        k    = rec.get("kompetensi", {})
        cv   = rec.get("core_values", {})

        def s(key):
            v = k.get(key, {})
            return v.get("skala") if isinstance(v, dict) else None

        def cvs(key):
            v = cv.get(key, {})
            return v.get("skala") if isinstance(v, dict) else None

        vals = [
            i, rec.get("nama_kandidat",""), rec.get("nomor_pokok",""),
            rec.get("divisi",""), rec.get("unit_kerja",""), rec.get("jabatan_saat_ini",""),
            rec.get("job_grade_saat_ini",""), rec.get("jabatan_usulan",""),
            rec.get("job_grade_usulan",""), rec.get("tanggal",""),
            s("technical_functional_acumen"), s("strategic_problem_solving"),
            s("communication_influence"), s("adaptability_agility"), s("execution_delivery"),
            k.get("skor_rata_rata_kompetensi"),
            cvs("integritas_etika_kerja"), cvs("kolaborasi_teamwork"),
            cvs("orientasi_pelanggan"), cvs("pengembangan_tim"),
            cv.get("skor_rata_rata_core_values"),
            rec.get("tingkat_kesiapan_promosi",""), rec.get("pengusul_nama",""),
        ]
        center_cols = {1,7,9,11,12,13,14,15,16,17,18,19,20,21}
        for col_idx, val in enumerate(vals, 1):
            _cell(ws, row, col_idx, val, font=BODY_FONT, fill=fill,
                  align=CENTER if col_idx in center_cols else LEFT)

    # ── Sheet 2: Detail Kompetensi ────────────────────────────────────────────
    ws2 = wb.create_sheet("Detail Kompetensi")
    ws2.freeze_panes = "A2"
    det_headers = [("No",5),("Nama Kandidat",22),("Nomor Pokok",12),
                   ("Kompetensi",28),("Skala",8),("Bukti / Contoh Kasus",60)]
    for col_idx, (label, width) in enumerate(det_headers, 1):
        _cell(ws2, 1, col_idx, label, font=HEADER_FONT, fill=HEADER_FILL, align=CENTER)
        ws2.column_dimensions[get_column_letter(col_idx)].width = width
    ws2.row_dimensions[1].height = 28

    KOMP_LABELS = {
        "technical_functional_acumen": "Technical / Functional Acumen",
        "strategic_problem_solving":   "Strategic Problem Solving",
        "communication_influence":     "Communication & Influence",
        "adaptability_agility":        "Adaptability & Agility",
        "execution_delivery":          "Execution & Delivery",
    }
    CV_LABELS = {
        "integritas_etika_kerja": "Integritas & Etika Kerja",
        "kolaborasi_teamwork":    "Kolaborasi (Teamwork)",
        "orientasi_pelanggan":    "Orientasi Pelanggan",
        "pengembangan_tim":       "Pengembangan Tim",
    }
    row2 = 2
    for i, rec in enumerate(records, 1):
        k  = rec.get("kompetensi", {})
        cv = rec.get("core_values", {})
        nama  = rec.get("nama_kandidat","")
        nopok = rec.get("nomor_pokok","")
        for j, (key, label) in enumerate(list(KOMP_LABELS.items()) + list(CV_LABELS.items())):
            fill = ALT_ROW_FILL if i % 2 == 0 else WHITE_FILL
            src  = k if key in KOMP_LABELS else cv
            item = src.get(key, {})
            skala = item.get("skala") if isinstance(item, dict) else None
            bukti = (item.get("bukti") or item.get("observasi","")) if isinstance(item, dict) else ""
            _cell(ws2, row2, 1, i if j==0 else "",  font=BODY_FONT, fill=fill, align=CENTER)
            _cell(ws2, row2, 2, nama  if j==0 else "", font=BODY_FONT, fill=fill, align=LEFT)
            _cell(ws2, row2, 3, nopok if j==0 else "", font=BODY_FONT, fill=fill, align=CENTER)
            _cell(ws2, row2, 4, label,  font=BODY_FONT, fill=fill, align=LEFT)
            _cell(ws2, row2, 5, skala,  font=BODY_FONT, fill=fill, align=CENTER)
            _cell(ws2, row2, 6, bukti,  font=BODY_FONT, fill=fill, align=LEFT)
            ws2.row_dimensions[row2].height = 60
            row2 += 1

    # ── Sheet 3: Justifikasi ──────────────────────────────────────────────────
    ws3 = wb.create_sheet("Justifikasi")
    ws3.freeze_panes = "A2"
    just_headers = [("No",5),("Nama Kandidat",22),("Nomor Pokok",12),
                    ("Kekuatan Utama",55),("Kesenjangan / Area Pengembangan",55),
                    ("Sertifikasi",45),("Kesiapan Promosi",18),("Pengusul",22)]
    for col_idx, (label, width) in enumerate(just_headers, 1):
        _cell(ws3, 1, col_idx, label, font=HEADER_FONT, fill=HEADER_FILL, align=CENTER)
        ws3.column_dimensions[get_column_letter(col_idx)].width = width
    ws3.row_dimensions[1].height = 28

    for i, rec in enumerate(records, 1):
        fill = ALT_ROW_FILL if i % 2 == 0 else WHITE_FILL
        vals3 = [
            i, rec.get("nama_kandidat",""), rec.get("nomor_pokok",""),
            rec.get("kekuatan_utama",""), rec.get("kesenjangan_area_pengembangan",""),
            rec.get("sertifikasi",""), rec.get("tingkat_kesiapan_promosi",""),
            f"{rec.get('pengusul_nama','')} ({rec.get('pengusul_jabatan','')})",
        ]
        for col_idx, val in enumerate(vals3, 1):
            _cell(ws3, i+1, col_idx, val, font=BODY_FONT, fill=fill,
                  align=CENTER if col_idx in (1,7) else LEFT)
        ws3.row_dimensions[i+1].height = 75

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ─── Session state ────────────────────────────────────────────────────────────
if "results" not in st.session_state:
    st.session_state.results = {}

# ─── Upload ───────────────────────────────────────────────────────────────────
uploaded = st.file_uploader(
    "Upload satu atau lebih PDF Formulir Usulan Promosi",
    type=["pdf"],
    accept_multiple_files=True,
)

col1, col2, _ = st.columns([1, 1, 2])
with col1:
    run_btn   = st.button("▶  Proses Semua PDF", use_container_width=True, disabled=not uploaded)
with col2:
    clear_btn = st.button("🗑  Reset", use_container_width=True)

if clear_btn:
    st.session_state.results = {}
    st.rerun()

# ─── Processing ───────────────────────────────────────────────────────────────
if run_btn and uploaded:
    progress_bar = st.progress(0, text="Memulai ekstraksi…")
    status_box   = st.empty()

    for idx, f in enumerate(uploaded):
        progress_bar.progress(idx / len(uploaded), text=f"Memproses: {f.name}  ({idx+1}/{len(uploaded)})")
        status_box.info(f"🔍 Mengekstrak data dari **{f.name}**…")
        try:
            data = extract_from_pdf(f.read(), f.name)
            data["_filename"] = f.name
            st.session_state.results[f.name] = data
        except Exception as e:
            st.session_state.results[f.name] = {"_error": str(e), "_filename": f.name}

    progress_bar.progress(1.0, text="Selesai!")
    status_box.success(f"✅ Selesai memproses {len(uploaded)} file.")

# ─── Stats & Preview ──────────────────────────────────────────────────────────
if st.session_state.results:
    results_list = list(st.session_state.results.values())
    success = [r for r in results_list if "_error" not in r]
    errors  = [r for r in results_list if "_error" in r]

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(f'<div class="stat-card"><div class="stat-number">{len(results_list)}</div><div class="stat-label">Total Diproses</div></div>', unsafe_allow_html=True)
    with c2:
        st.markdown(f'<div class="stat-card"><div class="stat-number" style="color:#16a34a">{len(success)}</div><div class="stat-label">Berhasil</div></div>', unsafe_allow_html=True)
    with c3:
        st.markdown(f'<div class="stat-card"><div class="stat-number" style="color:#dc2626">{len(errors)}</div><div class="stat-label">Gagal</div></div>', unsafe_allow_html=True)
    with c4:
        ready = sum(1 for r in success if "ready now" in str(r.get("tingkat_kesiapan_promosi","")).lower())
        st.markdown(f'<div class="stat-card"><div class="stat-number">{ready}</div><div class="stat-label">Ready Now</div></div>', unsafe_allow_html=True)

    st.markdown("---")
    st.subheader("📊 Pratinjau Data")

    if success:
        import pandas as pd
        rows = []
        for r in success:
            k  = r.get("kompetensi", {})
            cv = r.get("core_values", {})
            rows.append({
                "Nama Kandidat":    r.get("nama_kandidat",""),
                "Nomor Pokok":      r.get("nomor_pokok",""),
                "Jabatan Saat Ini": r.get("jabatan_saat_ini",""),
                "Jabatan Usulan":   r.get("jabatan_usulan",""),
                "JG Usulan":        r.get("job_grade_usulan",""),
                "Avg Kompetensi":   k.get("skor_rata_rata_kompetensi"),
                "Avg Core Values":  cv.get("skor_rata_rata_core_values"),
                "Kesiapan":         r.get("tingkat_kesiapan_promosi",""),
            })
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    if errors:
        with st.expander(f"⚠️  {len(errors)} file gagal"):
            for r in errors:
                st.error(f"**{r['_filename']}**: {r['_error']}")

    st.markdown("---")
    if success:
        excel_bytes = build_excel(success)
        ts = datetime.now().strftime("%Y%m%d_%H%M")
        st.download_button(
            label="⬇️  Download Excel Rekap Gabungan",
            data=excel_bytes,
            file_name=f"Rekap_Usulan_Promosi_{ts}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        st.caption("Excel berisi 3 sheet: **Ringkasan**, **Detail Kompetensi**, dan **Justifikasi**.")
else:
    st.info("⬆️  Upload file PDF di atas, lalu klik **Proses Semua PDF** untuk memulai.")
    with st.expander("ℹ️  Cara pakai"):
        st.markdown("""
1. Isi `GROQ_API_KEY` di dalam file `app.py` (daftar gratis di [console.groq.com](https://console.groq.com))
2. **Upload** satu atau lebih PDF Formulir Usulan Promosi
3. Klik **Proses Semua PDF**
4. **Download Excel** rekap gabungan (3 sheet: Ringkasan, Detail Kompetensi, Justifikasi)
        """)