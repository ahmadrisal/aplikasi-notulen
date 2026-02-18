from fastapi import FastAPI, UploadFile, File, Form
from fastapi.responses import Response, JSONResponse
from fastapi.middleware.cors import CORSMiddleware

from openpyxl import load_workbook
from jinja2 import Environment, FileSystemLoader
from weasyprint import HTML, CSS
from weasyprint.text.fonts import FontConfiguration

import io
import json
import re
import base64
from pathlib import Path

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# --- KONFIGURASI PATH ---
BASE_DIR = Path(__file__).resolve().parent
TEMPLATES_DIR = BASE_DIR / "templates"
FONTS_DIR = TEMPLATES_DIR / "fonts"

env = Environment(loader=FileSystemLoader(str(TEMPLATES_DIR)))
font_config = FontConfiguration()


# --- FUNGSI CSS GENERATOR ---
def get_font_css():
    """
    Membaca file font .ttf, mengubahnya menjadi Base64,
    lalu merakit string CSS @font-face lengkap.
    """
    css_string = ""
    # Mapping: (Nama File, font-weight, font-style)
    font_mapping = [
        ("Tinos-Regular.ttf", "normal", "normal"),
        ("Tinos-Bold.ttf", "bold", "normal"),
        ("Tinos-Italic.ttf", "normal", "italic"),
        ("Tinos-BoldItalic.ttf", "bold", "italic"),
    ]

    print("\n--- MEMUAT FONT (Metode Stylesheet) ---")
    for filename, weight, style in font_mapping:
        file_path = FONTS_DIR / filename
        if file_path.exists():
            try:
                with open(file_path, "rb") as f:
                    # Baca binary -> encode base64 -> decode ke utf-8 string
                    b64_data = base64.b64encode(f.read()).decode("utf-8")
                    
                    # Rakit CSS @font-face
                    css_string += f"""
                        @font-face {{
                            font-family: 'NotulensiSerif';
                            src: url(data:font/ttf;charset=utf-8;base64,{b64_data}) format('truetype');
                            font-weight: {weight};
                            font-style: {style};
                        }}
                    """
                    print(f"✅ Loaded: {filename} ({len(b64_data)} bytes)")
            except Exception as e:
                print(f"❌ Error reading {filename}: {e}")
        else:
            print(f"❌ File Not Found: {file_path}")
    print("---------------------------------------\n")
    
    return css_string


# --- LOGIC EXCEL (Helper Functions) ---

def _find_sasaran_header(ws, start_row: int):
    r = start_row
    while r > 1:
        b = ws.cell(row=r, column=2).value
        c = ws.cell(row=r, column=3).value
        if b not in (None, "") and c not in (None, ""):
            return b, c, r
        r -= 1
    return None, None, None

def _tw_colmap(tw: str):
    tw = (tw or "").strip().upper()
    m = {
        "I":   {"target_tw": "M", "realisasi_tw": "Q", "capaian_tw": "U", "capaian_pk": "Y"},
        "II":  {"target_tw": "N", "realisasi_tw": "R", "capaian_tw": "V", "capaian_pk": "Z"},
        "III": {"target_tw": "O", "realisasi_tw": "S", "capaian_tw": "W", "capaian_pk": "AA"},
        "IV":  {"target_tw": "P", "realisasi_tw": "T", "capaian_tw": "X", "capaian_pk": "AB"},
    }
    return m.get(tw, m["IV"])

def _find_related_proksi_row(ws, iku_row: int, iku_code: str, max_scan: int = 30):
    if not iku_code: return None
    iku_code = str(iku_code).strip()
    prefix = iku_code + "."
    for r in range(iku_row + 1, min(ws.max_row, iku_row + max_scan) + 1):
        kind = ws.cell(row=r, column=8).value
        if kind == "IKU": return None
        if kind == "Proksi":
            proksi_code = ws.cell(row=r, column=6).value
            if proksi_code is None: continue
            proksi_code = str(proksi_code).strip()
            if proksi_code.startswith(prefix): return r
    return None

def _select_fra_sheet(wb):
    if "FRA_all_new" in wb.sheetnames: return wb["FRA_all_new"]
    if "LK_Prov" in wb.sheetnames: return wb["LK_Prov"]
    raise ValueError("Sheet tidak ditemukan. Harus ada 'FRA_all_new' atau 'LK_Prov'.")

def read_ikus_from_fra(file_bytes: bytes, tw: str = "IV"):
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = _select_fra_sheet(wb)
    colmap = _tw_colmap(tw)
    iku_rows = []
    for r in range(1, ws.max_row + 1):
        if ws.cell(row=r, column=8).value == "IKU": iku_rows.append(r)
    ikus = []
    for r in iku_rows:
        sas_code, sas_name, _ = _find_sasaran_header(ws, r)
        iku_code = ws[f"D{r}"].value; iku_name = ws[f"E{r}"].value
        tw_norm = (tw or "").strip().upper(); source_row = r
        if tw_norm in ("I", "II", "III"):
            pr = _find_related_proksi_row(ws, r, str(iku_code or ""))
            if pr is not None: source_row = pr
        ikus.append({
            "sasaran_code": sas_code, "sasaran_nama": sas_name,
            "iku_kode": iku_code, "iku_nama": iku_name,
            "satuan": ws[f"L{source_row}"].value,
            "target_pk": ws[f"K{source_row}"].value,
            "target_tw": ws[f"{colmap['target_tw']}{source_row}"].value,
            "realisasi_tw": ws[f"{colmap['realisasi_tw']}{source_row}"].value,
            "capaian_tw": ws[f"{colmap['capaian_tw']}{source_row}"].value,
            "capaian_pk": ws[f"{colmap['capaian_pk']}{source_row}"].value,
            "kendala": ws[f"AC{r}"].value, "solusi": ws[f"AD{r}"].value,
            "rtl": ws[f"AE{r}"].value, "pic": ws[f"AF{r}"].value,
            "batas_waktu": ws[f"AG{r}"].value,
            "link_bukti": ws[f"AH{r}"].value, "link_bukti_rtl_prev": ws[f"AI{r}"].value,
        })
    return ikus

def parse_rupiah(value: str) -> int:
    if value is None: return 0
    s = str(value).replace("Rp", "").replace("rp", "")
    s = re.sub(r"[^\d]", "", s)
    return int(s) if s else 0

def format_rupiah(n) -> str:
    try: n_int = int(n)
    except: n_int = 0
    return f"Rp {n_int:,}".replace(",", ".")
env.filters["rupiah"] = format_rupiah

def format_two_dp(value):
    if value is None or value == "": return ""
    try:
        if isinstance(value, str):
            v = value.strip().replace(",", ".")
            if "%" in v: return v
            value = v
        f = float(value)
        return f"{f:.2f}"
    except: return str(value)
env.filters["two_dp"] = format_two_dp

def format_num_max2(value):
    if value is None or value == "": return ""
    if isinstance(value, str):
        v = value.strip()
        if v.endswith("%"): return v
        try: value = float(v.replace(",", "."))
        except: return v
    try:
        f = float(value)
        if abs(f - round(f)) < 1e-9: return str(int(round(f)))
        return f"{f:.2f}"
    except: return str(value)
env.filters["fmt_num"] = format_num_max2

def parse_code_tuple(code: str):
    try: return tuple([int(x) for x in str(code).strip().split(".")])
    except: return None

def dh_type_for_code(code: str) -> str | None:
    c = str(code or "").strip(); t = parse_code_tuple(c)
    if t and len(t) == 4 and (1, 1, 1, 1) <= t <= (1, 4, 1, 3): return "RATIO_LIST"
    if c == "2.5.1.1": return "TPSS"
    if c == "2.6.1.1": return "EDU_PROMO"
    if c == "2.7.1.1": return "IPP"
    if c == "3.2.4.1": return "SAKIP"
    if c == "3.2.4.2": return "BERAKHLAK"
    if c == "3.2.5.1": return "ZI_WBK"
    return None

def is_dasar_range(code: str) -> bool:
    return dh_type_for_code(code) is not None

@app.post("/iku-options")
async def iku_options(fra_excel: UploadFile = File(...)):
    try:
        file_bytes = await fra_excel.read()
        ikus = read_ikus_from_fra(file_bytes, tw="IV")
        out = []
        seen = set()
        for iku in ikus:
            kode = str(iku.get("iku_kode") or "").strip()
            nama = str(iku.get("iku_nama") or "").strip()
            if not kode or not nama: continue
            if not is_dasar_range(kode): continue
            if kode in seen: continue
            seen.add(kode)
            out.append({"kode": kode, "nama": nama})
        out.sort(key=lambda x: parse_code_tuple(x["kode"]) or (999, 999, 999, 999))
        return JSONResponse(out)
    except Exception as e:
        return JSONResponse({"error": f"Gagal membaca IKU: {str(e)}"}, status_code=400)

# ... import dan setup lainnya ...

def _build_dasar_fields(ikus, dasar_hitung_json: str):
    dasar_map = {}
    if dasar_hitung_json and dasar_hitung_json.strip():
        try:
            dasar_map = json.loads(dasar_hitung_json)
        except Exception:
            dasar_map = {}

    for iku in ikus:
        kode = str(iku.get("iku_kode") or "").strip()
        nama = str(iku.get("iku_nama") or "").strip()

        dh_type = dh_type_for_code(kode)
        iku["dh_type"] = dh_type
        iku["show_dasar_hitung"] = dh_type is not None

        # Defaults
        iku.setdefault("dh_n", "")
        iku.setdefault("dh_N", "")
        iku.setdefault("dh_items_n", [])
        iku.setdefault("dh_items_N", [])
        iku.setdefault("dh_pct", "")
        iku.setdefault("dh_value_tw", "")
        iku.setdefault("dh_note", "")
        
        # Default target manual (akan diisi dari input form jika ada)
        iku.setdefault("dh_target_value", "") 

        d = dasar_map.get(kode, {}) if isinstance(dasar_map, dict) else {}

        # Ambil nilai target manual jika ada
        if "target_thn" in d and d["target_thn"]:
             iku["dh_target_value"] = d["target_thn"]

        # ==========================================
        # 1. RATIO_LIST (1.1.1.1 s.d 1.4.1.3)
        # ==========================================
        if dh_type == "RATIO_LIST":
            base = nama
            if base.lower().startswith("persentase "):
                base = base[len("persentase "):].strip()

            iku["y_desc"] = nama
            iku["n_desc"] = f"Jumlah {base}"
            iku["N_desc"] = f"Jumlah seluruh {base}"

            iku["dh_n"] = d.get("n", "")
            iku["dh_N"] = d.get("N", "")
            iku["dh_items_n"] = d.get("items_n", []) or []
            iku["dh_items_N"] = d.get("items_N", []) or []

            try:
                n_val = float(str(iku["dh_n"]).replace(",", "."))
                N_val = float(str(iku["dh_N"]).replace(",", "."))
                iku["dh_pct"] = (n_val / N_val) * 100 if N_val != 0 else ""
            except Exception:
                iku["dh_pct"] = ""

        # ==========================================
        # 2. TPSS (2.5.1.1)
        # ==========================================
        elif dh_type == "TPSS":
            iku["dh_value_tw"] = d.get("tpss_tw", d.get("value_tw", ""))
            # Deskripsi diperbarui sesuai screenshot
            iku["dh_note"] = (
                "TPSS: Tingkat Penyelenggaraan Pembinaan Statistik Sektoral sesuai Standar"
            )

        # ==========================================
        # 3. EDU_PROMO (2.6.1.1)
        # ==========================================
        elif dh_type == "EDU_PROMO":
            # Deskripsi diperbarui sesuai screenshot
            iku["y_desc"] = "Persentase Kegiatan Edukasi dan Promosi Statistik yang terselenggara dengan baik"
            iku["n_desc"] = "Jumlah kegiatan edukasi dan promosi yang telah dilaksanakan tepat sasaran dan tepat waktu"
            iku["N_desc"] = "Jumlah kegiatan edukasi dan promosi statistik yang dirancang di awal tahun berjalan"

            iku["dh_n"] = d.get("n", "")
            iku["dh_N"] = d.get("N", "")

            try:
                n_val = float(str(iku["dh_n"]).replace(",", "."))
                N_val = float(str(iku["dh_N"]).replace(",", "."))
                iku["dh_pct"] = (n_val / N_val) * 100 if N_val != 0 else ""
            except Exception:
                iku["dh_pct"] = ""

        # ==========================================
        # 4. IPP (2.7.1.1)
        # ==========================================
        elif dh_type == "IPP":
            iku["dh_value_tw"] = d.get("ipp_tw", d.get("value_tw", ""))
            iku["dh_note"] = "Indeks Pembangunan Statistik (IPP) dihitung berdasarkan aplikasi PEKPPP."

        # ==========================================
        # 5. SAKIP (3.2.4.1)
        # ==========================================
        elif dh_type == "SAKIP":
            iku["dh_value_tw"] = d.get("sakip_tw", d.get("value_tw", ""))
            iku["dh_note"] = "Nilai SAKIP berdasarkan laporan hasil evaluasi oleh Inspektorat."

        # ==========================================
        # 6. BERAKHLAK (3.2.4.2)
        # ==========================================
        elif dh_type == "BERAKHLAK":
            iku["dh_value_tw"] = d.get("sbo_tw", d.get("value_tw", ""))
            iku["dh_note"] = (
                "Indeks Implementasi BerAKHLAK berdasarkan Hasil Survei Budaya Organisasi (SBO)."
            )

        # ==========================================
        # 7. ZI_WBK (3.2.5.1)
        # ==========================================
        elif dh_type == "ZI_WBK":
            # Deskripsi diperbarui sesuai screenshot
            iku["y_desc"] = "Tingkat Kesuksesan Pencapaian Zona Integritas WBK/WBBM"
            iku["n_desc"] = "Jumlah satuan kerja yang mencapai Zona Integritas WBK/WBBM"
            iku["N_desc"] = "Jumlah satuan kerja yang diusulkan kepada Tim Penilai Pembangunan Zona Integritas Menuju WBK/WBBM Tingkat Lembaga"

            iku["dh_n"] = d.get("n", "")
            iku["dh_N"] = d.get("N", "")
            # Logic sama seperti Ratio List (ada list item)
            iku["dh_items_n"] = d.get("items_n", []) or []
            iku["dh_items_N"] = d.get("items_N", []) or []

            try:
                n_val = float(str(iku["dh_n"]).replace(",", "."))
                N_val = float(str(iku["dh_N"]).replace(",", "."))
                iku["dh_pct"] = (n_val / N_val) * 100 if N_val != 0 else ""
            except Exception:
                iku["dh_pct"] = ""

        else:
            iku["y_desc"] = nama
            iku["n_desc"] = ""
            iku["N_desc"] = ""

    return ikus

def _process_anggaran_rows(anggaran_rows_json: str):
    try: rows = json.loads(anggaran_rows_json)
    except: rows = []
    tp, tr = 0, 0
    proc = []
    for r in rows:
        p = parse_rupiah(r.get("pagu", "0")); rl = parse_rupiah(r.get("realisasi", "0"))
        r["pagu_int"] = p; r["realisasi_int"] = rl
        tp += p; tr += rl
        if p == 0 and rl == 0: continue
        proc.append(r)
    return proc, tp, tr

def _render_notulensi_html(ikus, tw, tahun, unit_kerja, agenda, hari_tanggal, waktu, tempat, pimpinan,
                           anggaran_rows, total_pagu_int, total_realisasi_int, upaya_efisiensi,
                           kota_ttd, tanggal_ttd, nama_kasatker, nama_notulis):
    template = env.get_template("notulensi.html")
    return template.render(
        ikus=ikus, tw=tw, tahun=tahun, unit_kerja=unit_kerja,
        agenda=agenda, hari_tanggal=hari_tanggal, waktu=waktu, tempat=tempat, pimpinan=pimpinan,
        anggaran_rows=anggaran_rows, total_pagu_int=total_pagu_int, total_realisasi_int=total_realisasi_int,
        upaya_efisiensi=upaya_efisiensi, kota_ttd=kota_ttd, tanggal_ttd=tanggal_ttd,
        nama_kasatker=nama_kasatker, nama_notulis=nama_notulis
    )

@app.post("/generate-pdf")
async def generate_pdf(
    fra_excel: UploadFile = File(...), dasar_hitung_json: str = Form(""),
    tw: str = Form(...), tahun: str = Form(...), unit_kerja: str = Form(...),
    agenda: str = Form(...), hari_tanggal: str = Form(...), waktu: str = Form(...),
    tempat: str = Form(...), pimpinan: str = Form(...),
    anggaran_rows_json: str = Form(...), upaya_efisiensi: str = Form(""),
    kota_ttd: str = Form(...), tanggal_ttd: str = Form(...),
    nama_kasatker: str = Form(...), nama_notulis: str = Form(...),
):
    try:
        file_bytes = await fra_excel.read()
        ikus = read_ikus_from_fra(file_bytes, tw=tw)
    except Exception as e: return JSONResponse({"error": str(e)}, status_code=400)

    ikus = _build_dasar_fields(ikus, dasar_hitung_json)
    anggaran_rows, tp, tr = _process_anggaran_rows(anggaran_rows_json)

    # 1. Render HTML standar (TANPA CSS FONT di dalamnya)
    html_str = _render_notulensi_html(
        ikus, tw, tahun, unit_kerja, agenda, hari_tanggal, waktu, tempat, pimpinan,
        anggaran_rows, tp, tr, upaya_efisiensi, kota_ttd, tanggal_ttd, nama_kasatker, nama_notulis
    )

    # 2. Buat CSS Object dari Python
    font_css_str = get_font_css()
    font_stylesheet = CSS(string=font_css_str)

    # 3. Inject CSS Object ke WeasyPrint via stylesheets param
    pdf_bytes = HTML(string=html_str, base_url=str(TEMPLATES_DIR)).write_pdf(
        stylesheets=[font_stylesheet],
        font_config=font_config
    )

    return Response(content=pdf_bytes, media_type="application/pdf", headers={"Content-Disposition": 'attachment; filename="notulensi.pdf"'})

@app.post("/generate-doc")
async def generate_doc(
    fra_excel: UploadFile = File(...), dasar_hitung_json: str = Form(""),
    tw: str = Form(...), tahun: str = Form(...), unit_kerja: str = Form(...),
    agenda: str = Form(...), hari_tanggal: str = Form(...), waktu: str = Form(...),
    tempat: str = Form(...), pimpinan: str = Form(...),
    anggaran_rows_json: str = Form(...), upaya_efisiensi: str = Form(""),
    kota_ttd: str = Form(...), tanggal_ttd: str = Form(...),
    nama_kasatker: str = Form(...), nama_notulis: str = Form(...),
):
    try:
        file_bytes = await fra_excel.read()
        ikus = read_ikus_from_fra(file_bytes, tw=tw)
    except Exception as e: return JSONResponse({"error": str(e)}, status_code=400)

    ikus = _build_dasar_fields(ikus, dasar_hitung_json)
    anggaran_rows, tp, tr = _process_anggaran_rows(anggaran_rows_json)

    # Untuk DOC, kita inject manual string CSS ke dalam HTML karena Word tidak baca CSS Object WeasyPrint
    font_css_str = get_font_css()
    
    html_str = _render_notulensi_html(
        ikus, tw, tahun, unit_kerja, agenda, hari_tanggal, waktu, tempat, pimpinan,
        anggaran_rows, tp, tr, upaya_efisiensi, kota_ttd, tanggal_ttd, nama_kasatker, nama_notulis
    )

    # Inject CSS string ke tag <head> atau sebelum </style>
    if "</style>" in html_str:
        html_str = html_str.replace("</style>", f"{font_css_str}</style>")
    else:
        html_str = html_str.replace("</head>", f"<style>{font_css_str}</style></head>")

    return Response(content=html_str.encode("utf-8"), media_type="application/msword", headers={"Content-Disposition": 'attachment; filename="notulensi.doc"'})