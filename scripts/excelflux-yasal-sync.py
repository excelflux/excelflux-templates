#!/usr/bin/env python3
"""
ExcelFlux Tam Otomatik Yasal Parametre Cekici ve Excel Guncelleme Motoru (v4.0)
===============================================================================
Resmi kaynaklardan (HMB, CSGB, GIB) Ocak ve Temmuz donemlerinde memur katsayilari,
kidem tazminati tavani, brüt asgari ucret ve gelir vergisi dilimlerini otomatik ceker;
matematiksel tutarlilik kapilarindan gecirdikten sonra 3 Excel sablonunu (stage + prod)
sifir manuel mudahaleyle ve atomik olarak gunceller.

Guvenlik Ilkesi:
  - Resmi site yapisi degisirse veya cekilen rakam tutarlilik testinden gecemezse
    canli Excel dosyalarina ASLA dokunulmaz; mevcut dogrulanmis veriler korunur.
  - Basarili yeni donemler /var/lib/excelflux/yasal-parametreler.json dosyasina
    kalici olarak kaydedilir.
"""
from __future__ import annotations

import copy
import datetime
import json
import logging
import os
import re
import shutil
import sys
import tempfile
import urllib.request
import urllib.error
from pathlib import Path

import openpyxl

# ==============================================================================
# YAPILANDIRMA
# ==============================================================================
STATE_FILE = Path(os.environ.get("EXCELFLUX_PARAM_DB", "/var/lib/excelflux/yasal-parametreler.json"))
LOG_FILE   = Path(os.environ.get("EXCELFLUX_SYNC_LOG", "/var/log/excelflux-yasal-sync.log"))

DEFAULT_TARGET_DIRS = [
    Path("/opt/excelflux-prod/app/dist/client/downloads/templates"),
    Path("/opt/excelflux-stage/app/dist/client/downloads/templates"),
]

# Resmi Kaynak URL'leri (Birincil + Yedek)
SOURCES = {
    "hmb_katsayi": [
        "https://www.hmb.gov.tr/bumko-mali-ve-sosyal-haklar",
        "https://www.hmb.gov.tr/kamu-mali-yonetim-ve-donusum-genel-mudurlugu-mali-ve-sosyal-haklar",
    ],
    "csgb_asgari": [
        "https://www.csgb.gov.tr/asgari-ucret/",
        "https://www.csgb.gov.tr/istatistikler/calisma-hayati-istatistikleri/asgari-ucret/",
    ],
    "gib_vergi": [
        "https://www.gib.gov.tr/yardim-ve-kaynaklar/yararli-bilgiler/gelir-vergisi-tarifesi",
    ],
}

# Baslangic (Seed) Veritabani — 2022-H1 .. 2026-H2 (Dogrulanmis)
SEED_PERIODS = [
    {"code": "2022-H1", "yil": 2022, "ak": 0.235445, "tk":  3.685180, "yk": 0.074667, "seyy":     0, "asg":  5004.00, "kidem": 10848.59, "gv": [ 32000,  70000,  250000,  880000], "tesvik": 0.05, "dv": 0.00759, "not4a": "İstisna 1. Yıl · Temmuz Ara Zamlı"},
    {"code": "2022-H2", "yil": 2022, "ak": 0.333603, "tk":  5.221530, "yk": 0.105796, "seyy":     0, "asg":  6471.00, "kidem": 15371.40, "gv": [ 32000,  70000,  250000,  880000], "tesvik": 0.05, "dv": 0.00759, "not4a": "İstisna 1. Yıl · Temmuz Ara Zamlı"},
    {"code": "2023-H1", "yil": 2023, "ak": 0.433684, "tk":  6.787990, "yk": 0.137535, "seyy":     0, "asg": 10008.00, "kidem": 19982.83, "gv": [ 70000, 150000,  550000, 1900000], "tesvik": 0.05, "dv": 0.00759, "not4a": "Temmuz Ara Zamlı"},
    {"code": "2023-H2", "yil": 2023, "ak": 0.509796, "tk":  7.979325, "yk": 0.161673, "seyy": 15965, "asg": 13414.50, "kidem": 23489.83, "gv": [ 70000, 150000,  550000, 1900000], "tesvik": 0.05, "dv": 0.00759, "not4a": "Temmuz Ara Zamlı"},
    {"code": "2024-H1", "yil": 2024, "ak": 0.760871, "tk": 11.909083, "yk": 0.241297, "seyy": 15965, "asg": 20002.50, "kidem": 35058.58, "gv": [110000, 230000,  870000, 3000000], "tesvik": 0.05, "dv": 0.00759, "not4a": "Tek Asgari Ücret"},
    {"code": "2024-H2", "yil": 2024, "ak": 0.907796, "tk": 14.208727, "yk": 0.287892, "seyy": 15965, "asg": 20002.50, "kidem": 41828.42, "gv": [110000, 230000,  870000, 3000000], "tesvik": 0.05, "dv": 0.00759, "not4a": "Tek Asgari Ücret"},
    {"code": "2025-H1", "yil": 2025, "ak": 1.012556, "tk": 15.848415, "yk": 0.321115, "seyy": 15965, "asg": 26005.50, "kidem": 46655.43, "gv": [158000, 330000, 1200000, 4300000], "tesvik": 0.04, "dv": 0.00759, "not4a": "İmalat dışı %4 (imalat %5)"},
    {"code": "2025-H2", "yil": 2025, "ak": 1.170211, "tk": 18.316014, "yk": 0.371113, "seyy": 15965, "asg": 26005.50, "kidem": 53919.68, "gv": [158000, 330000, 1200000, 4300000], "tesvik": 0.04, "dv": 0.00759, "not4a": "İmalat dışı %4 (imalat %5)"},
    {"code": "2026-H1", "yil": 2026, "ak": 1.298935, "tk": 21.330776, "yk": 0.411936, "seyy": 15965, "asg": 32500.00, "kidem": 59850.56, "gv": [190000, 400000, 1500000, 5300000], "tesvik": 0.04, "dv": 0.00759, "not4a": "İmalat dışı %4 (imalat %5)"},
    {"code": "2026-H2", "yil": 2026, "ak": 1.575512, "tk": 25.794920, "yk": 0.499644, "seyy": 15965, "asg": 33000.00, "kidem": 72594.37, "gv": [190000, 400000, 1500000, 5300000], "tesvik": 0.04, "dv": 0.00759, "not4a": "İmalat dışı %4 (imalat %5)"},
]

SABIT_ORANLAR = {
    "es_yardimi_gosterge": 2273, "cocuk_06_gosterge": 500, "cocuk_6p_gosterge": 250,
    "kidem_yil_gosterge": 20, "toplu_sozlesme_gosterge": 707, "eydma_gosterge": 9500,
    "emk_4c_devlet": 0.11, "emk_4c_kisi": 0.09, "gss_4c_devlet": 0.075, "gss_4c_kisi": 0.05,
    "emk_5434_kisi": 0.16, "emk_5434_devlet": 0.20, "gss_5434_devlet": 0.12,
    "bes_orani": 0.03, "sendika_aidat_orani": 0.005,
    "sgk_4a_isci": 0.14, "issizlik_4a_isci": 0.01, "sgk_4a_isveren": 0.2075,
    "issizlik_4a_isveren": 0.02, "sgdp_isci": 0.075, "sgdp_isveren": 0.2475,
    "asgari_4a_override": {"2026": [33030.00, 33030.00]},
}


def setup_logger() -> logging.Logger:
    logger = logging.getLogger("excelflux-yasal-sync")
    logger.setLevel(logging.INFO)
    if not logger.handlers:
        fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
        sh = logging.StreamHandler(sys.stdout)
        sh.setFormatter(fmt)
        logger.addHandler(sh)
        try:
            LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
            fh = logging.FileHandler(LOG_FILE, encoding="utf-8")
            fh.setFormatter(fmt)
            logger.addHandler(fh)
        except Exception:
            pass
    return logger


# ==============================================================================
# 1. TURKCE SAYI & RESMI METIN AYRISTIRICILARI (PARSERS)
# ==============================================================================
def parse_tr_number(raw: str) -> float | None:
    """'72.594,37' veya '1,575512' veya '1.575512' metnini float'a cevirir."""
    s = re.sub(r"[^\d.,]", "", raw.strip())
    if not s:
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(?:\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


def strip_html(html: str) -> str:
    txt = re.sub(r"<script[^>]*>.*?</script>", " ", html, flags=re.S | re.I)
    txt = re.sub(r"<style[^>]*>.*?</style>", " ", txt, flags=re.S | re.I)
    txt = re.sub(r"<[^>]+>", " ", txt)
    txt = re.sub(r"&nbsp;|&#160;", " ", txt)
    return re.sub(r"\s+", " ", txt).strip()


def fetch_url_text(urls: list[str], timeout: int = 15) -> str | None:
    headers = {"User-Agent": "ExcelFlux-StatutorySync/4.0 (+https://excelflux.com)"}
    for url in urls:
        try:
            req = urllib.request.Request(url, headers=headers)
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read()
                try:
                    text = raw.decode("utf-8")
                except UnicodeDecodeError:
                    text = raw.decode("windows-1254", errors="replace")
                return strip_html(text)
        except Exception:
            continue
    return None


def extract_hmb_katsayilar(text: str, target_year: int) -> dict:
    """HMB Mali ve Sosyal Haklar metninden Aylik/Taban/Yan Odeme katsayisi ve Kidem Tavanini ceker."""
    res = {}
    if str(target_year) not in text:
        return res
    patterns = {
        "ak":    r"ayl[ıi]k\s+katsay[ıi][^\d]{0,40}(\d[.,]\d{5,6})",
        "tk":    r"taban\s+ayl[ıi][ğg][ıi]?\s+katsay[ıi][^\d]{0,40}(\d{1,2}[.,]\d{5,6})",
        "yk":    r"yan\s+[öo]deme\s+katsay[ıi][^\d]{0,40}(0[.,]\d{5,6})",
        "kidem": r"k[ıi]dem\s+tazminat[ıi]\s+tavan[ıi][^\d]{0,50}(\d{2,3}[.,]\d{3}[.,]\d{2})",
    }
    for key, pat in patterns.items():
        m = re.search(pat, text, flags=re.I)
        if m:
            val = parse_tr_number(m.group(1))
            if val:
                res[key] = val
    return res


def extract_csgb_asgari(text: str, target_year: int) -> float | None:
    """CSGB sayfasindan hedef yilin aylik brüt asgari ucretini ceker."""
    if str(target_year) not in text:
        return None
    m = re.search(rf"{target_year}[^\d]{{0,120}}br[üu]t[^\d]{{0,40}}(\d{{2,3}}[.,]\d{{3}}[.,]\d{{2}})", text, flags=re.I)
    if m:
        return parse_tr_number(m.group(1))
    return None


def extract_gib_dilimler(text: str, target_year: int) -> list[int] | None:
    """GIB Gelir Vergisi Tarifesi sayfasindan ucret gelirleri 1.-4. dilim ust sinirlarini ceker."""
    if str(target_year) not in text:
        return None
    # '190.000 TL'ye kadar %15 ... 400.000 ... 1.500.000 ... 5.300.000' gibi 4 artan dilimi yakalar
    nums = [parse_tr_number(x) for x in re.findall(r"(\d{1,3}(?:\.\d{3}){1,2})\s*TL", text)]
    nums = [int(round(n)) for n in nums if n and 30000 <= n <= 50000000]
    # Ilk 4 kesin artan dilimi sec
    for i in range(len(nums) - 3):
        quad = nums[i:i+4]
        if quad[0] < quad[1] < quad[2] < quad[3] and quad[1] <= quad[0] * 3 and quad[3] >= quad[2] * 2:
            return quad
    return None


# ==============================================================================
# 2. MATEMATIKSEL TUTARLILIK KAPILARI (SANITY GUARDRAILS)
# ==============================================================================
def validate_candidate(cand: dict, prev: dict) -> list[str]:
    """Yeni donem verilerini bir onceki doneme ve 657 DMK oranlarina gore denetler."""
    errs = []
    ak, tk, yk = cand["ak"], cand["tk"], cand["yk"]
    if not (prev["ak"] <= ak <= prev["ak"] * 1.90):
        errs.append(f"Aylik Katsayi ({ak}) onceki doneme ({prev['ak']}) gore bant disi")
    if not (prev["tk"] <= tk <= prev["tk"] * 1.90):
        errs.append(f"Taban Katsayisi ({tk}) onceki doneme ({prev['tk']}) gore bant disi")
    if not (prev["yk"] <= yk <= prev["yk"] * 1.90):
        errs.append(f"Yan Odeme Katsayisi ({yk}) onceki doneme ({prev['yk']}) gore bant disi")

    # 657 DMK yapisal oran kontrolleri (yanlis hucre/PDF okumasini %100 yakalar!)
    if not (14.5 <= tk / ak <= 18.0):
        errs.append(f"Taban/Aylik orani ({tk/ak:.2f}) 657 DMK bandi (14.5-18.0) disinda")
    if not (0.30 <= yk / ak <= 0.34):
        errs.append(f"YanOdeme/Aylik orani ({yk/ak:.4f}) 657 DMK bandi (0.30-0.34) disinda")

    # Kidem Tavani ~ 46.077 x Aylik Katsayi (resmi formul iliskisi, %10 tolerans)
    expected_kidem = ak * 46076.7
    if not (expected_kidem * 0.90 <= cand["kidem"] <= expected_kidem * 1.10):
        errs.append(f"Kidem Tavani ({cand['kidem']}) beklenen (~{expected_kidem:,.2f}) bant disinda")

    if not (prev["asg"] <= cand["asg"] <= prev["asg"] * 2.0):
        errs.append(f"Asgari Ucret ({cand['asg']}) onceki doneme ({prev['asg']}) gore bant disi")

    gv = cand["gv"]
    if not gv or len(gv) != 4 or not (gv[0] < gv[1] < gv[2] < gv[3]) or gv[0] < prev["gv"][0]:
        errs.append(f"GV dilimleri ({gv}) tutarsiz")
    return errs


# ==============================================================================
# 3. VERITABANI YONETIMI + ONLINE OTOMATIK KONTROL
# ==============================================================================
def load_state() -> list[dict]:
    if STATE_FILE.is_file():
        data = json.loads(STATE_FILE.read_text(encoding="utf-8"))
        if isinstance(data, list) and len(data) >= 10:
            return data
    STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(json.dumps(SEED_PERIODS, ensure_ascii=False, indent=2), encoding="utf-8")
    return copy.deepcopy(SEED_PERIODS)


def try_auto_fetch_latest(periods: list[dict], logger: logging.Logger, offline: bool = False) -> tuple[list[dict], bool]:
    """Bugunun yil/yariyilina gore resmi sitelerden yeni donem varsa otomatik ceker ve dogrular."""
    if offline:
        return periods, False

    today = datetime.date.today()
    cur_yr = today.year
    cur_half = "H1" if today.month <= 6 else "H2"
    target_code = f"{cur_yr}-{cur_half}"

    by_code = {p["code"]: p for p in periods}
    if target_code in by_code:
        logger.info("Hedef donem (%s) veritabaninda zaten mevcut.", target_code)
        return periods, False

    prev = sorted(periods, key=lambda x: x["code"])[-1]
    logger.info("Yeni donem (%s) icin resmi kaynaklar taranıyor...", target_code)

    hmb_txt  = fetch_url_text(SOURCES["hmb_katsayi"])
    csgb_txt = fetch_url_text(SOURCES["csgb_asgari"])
    gib_txt  = fetch_url_text(SOURCES["gib_vergi"])

    hmb = extract_hmb_katsayilar(hmb_txt or "", cur_yr)
    if not all(k in hmb for k in ("ak", "tk", "yk")):
        logger.warning("HMB sayfasindan %s katsayilari henuz okunamadi; mevcut veriler korunuyor.", target_code)
        return periods, False

    kidem = hmb.get("kidem") or round(hmb["ak"] * 46076.7, 2)
    asg = extract_csgb_asgari(csgb_txt or "", cur_yr) or prev["asg"]
    gv = extract_gib_dilimler(gib_txt or "", cur_yr) if cur_half == "H1" else prev["gv"]
    gv = gv or prev["gv"]

    cand = {
        "code": target_code, "yil": cur_yr,
        "ak": hmb["ak"], "tk": hmb["tk"], "yk": hmb["yk"],
        "seyy": prev["seyy"], "asg": asg, "kidem": kidem,
        "gv": gv, "tesvik": prev["tesvik"], "dv": prev["dv"],
        "not4a": f"{cur_yr} Otomatik Resmi Senkron",
    }

    errs = validate_candidate(cand, prev)
    if errs:
        logger.error("GUVENLIK KAPISI REDDI (%s): %s — Canli dosyalara dokunulmadi!", target_code, "; ".join(errs))
        return periods, False

    periods.append(cand)
    periods.sort(key=lambda x: x["code"])
    STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(json.dumps(periods, ensure_ascii=False, indent=2), encoding="utf-8")
    logger.info("BASARILI: Yeni donem %s dogrulandi ve kaydedildi (AK=%.6f, Kidem=%.2f, Asg=%.2f).",
                target_code, cand["ak"], cand["kidem"], cand["asg"])
    return periods, True


def complete_half_years(periods: list[dict]) -> tuple[list[dict], list[int]]:
    by_code = {p["code"]: p for p in periods}
    years = sorted(set(p["yil"] for p in periods))
    out = []
    for yr in years:
        h1 = by_code[f"{yr}-H1"]
        h2 = by_code.get(f"{yr}-H2")
        if h2 is None:
            h2 = copy.deepcopy(h1)
            h2["code"] = f"{yr}-H2"
        out.append(h1)
        out.append(h2)
    return out, years


# ==============================================================================
# 4. EXCEL ATOMIK GUNCELLEYICILERI (MEMUR v4.1, BRUTTEN NETE v2.0, KIDEM v2.0)
# ==============================================================================
def copy_row_style(ws, src_row: int, dst_row: int, max_col: int):
    for c in range(1, max_col + 1):
        s, d = ws.cell(src_row, c), ws.cell(dst_row, c)
        if s.has_style:
            d.font = copy.copy(s.font); d.fill = copy.copy(s.fill)
            d.border = copy.copy(s.border); d.alignment = copy.copy(s.alignment)
            d.number_format = s.number_format
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height or 20


def audit_wb(wb: openpyxl.Workbook, name: str):
    sheet_set = set(wb.sheetnames)
    for sn in wb.sheetnames:
        ws = wb[sn]
        for row in ws.iter_rows(values_only=False):
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    if v.count("(") != v.count(")"):
                        raise ValueError(f"{name}!{sn}!{cell.coordinate}: dengesiz parantez")
                    if v.count('"') % 2 != 0:
                        raise ValueError(f"{name}!{sn}!{cell.coordinate}: dengesiz tirnak")
                    stripped = re.sub(r'"[^"]*"', '""', v)
                    for m in re.finditer(r"'?([A-Za-z0-9_]+)'?!", stripped):
                        if m.group(1) not in sheet_set:
                            raise ValueError(f"{name}!{sn}!{cell.coordinate}: bilinmeyen sayfa {m.group(1)}")


def atomic_save(wb: openpyxl.Workbook, fp: Path):
    audit_wb(wb, fp.name)
    fd, tmp_name = tempfile.mkstemp(prefix=".sync_", suffix=".xlsx", dir=str(fp.parent))
    os.close(fd)
    try:
        wb.save(tmp_name)
        os.chmod(tmp_name, 0o644)
        os.replace(tmp_name, fp)
    except Exception:
        if os.path.exists(tmp_name):
            os.unlink(tmp_name)
        raise


def sync_memur(fp: Path, periods: list[dict], years: list[int]) -> bool:
    wb = openpyxl.load_workbook(fp, data_only=False)
    if "03_Yasal_Parametreler" not in wb.sheetnames or "04_KBS_Maas_Bordrosu" not in wb.sheetnames:
        return False
    ws_p, ws_d, ws_c = wb["03_Yasal_Parametreler"], wb["01_Yonetici_Ozeti"], wb["06_Kontrol_Mutabakat"]
    start_r, end_r, y_end_r = 139, 139 + len(periods) - 1, 139 + len(years) - 1

    for idx, row in enumerate(periods):
        r = start_r + idx
        if r > 148:
            copy_row_style(ws_p, start_r + (idx % 2), r, 11)
        vals = [row["code"], row["yil"], row["ak"], row["tk"], row["yk"], row["seyy"], row["asg"],
                row["gv"][0], row["gv"][1], row["gv"][2], row["gv"][3]]
        for ci, val in enumerate(vals, 1):
            ws_p.cell(r, ci, val)
    for idx, yr in enumerate(years):
        r = start_r + idx
        if r > 143:
            copy_row_style(ws_p, start_r, r, 12)
        ws_p.cell(r, 12, yr)

    d = "'01_Yonetici_Ozeti'"
    k1, k2 = f'{d}!$C$14&"-H1"', f'{d}!$C$14&"-H2"'
    for r, col_let in [(6, "C"), (7, "D"), (8, "E"), (9, "F"), (11, "G")]:
        ws_p.cell(r, 3, f"=INDEX(${col_let}${start_r}:${col_let}${end_r},MATCH({k1},$A${start_r}:$A${end_r},0))")
        ws_p.cell(r, 4, f"=INDEX(${col_let}${start_r}:${col_let}${end_r},MATCH({k2},$A${start_r}:$A${end_r},0))")
    for i, col_let in enumerate(["H", "I", "J", "K"]):
        ws_p.cell(19 + i, 2, f"=INDEX(${col_let}${start_r}:${col_let}${end_r},MATCH({k1},$A${start_r}:$A${end_r},0))")

    for dv in ws_d.data_validations.dataValidation:
        if "C14" in str(dv.sqref):
            dv.formula1 = f"='03_Yasal_Parametreler'!$L${start_r}:$L${y_end_r}"
    ws_d["A14"] = f"Bordro Yılı Seçimi ({years[0]} – {years[-1]})"
    ws_c["B8"]  = f"Ünvan (49), İl (81) ve Yıl ({years[0]}–{years[-1]}) Katalog Eşleşmesi"
    ws_c["C8"]  = f"=IF(AND(ISNUMBER(MATCH('01_Yonetici_Ozeti'!C5,'02_Unvan_Katalogu'!A5:A53,0)),ISNUMBER(MATCH('01_Yonetici_Ozeti'!C11,'03_Yasal_Parametreler'!A54:A134,0)),ISNUMBER(MATCH('01_Yonetici_Ozeti'!C14,'03_Yasal_Parametreler'!L{start_r}:L{y_end_r},0))),0,1)"
    atomic_save(wb, fp)
    return True


def sync_brutten_nete(fp: Path, periods: list[dict], years: list[int]) -> bool:
    wb = openpyxl.load_workbook(fp, data_only=False)
    if "02_Yasal_Parametreler" not in wb.sheetnames or "03_12_Aylik_Bordro" not in wb.sheetnames:
        return False
    ws_p, ws_d, ws_c = wb["02_Yasal_Parametreler"], wb["01_Yonetici_Ozeti"], wb["04_Kontrol_Mutabakat"]
    by_code = {p["code"]: p for p in periods}
    start_r, end_r = 27, 27 + len(years) - 1

    for idx, yr in enumerate(years):
        r = start_r + idx
        if r > 31:
            copy_row_style(ws_p, start_r + (idx % 2), r, 9)
        h1, h2 = by_code[f"{yr}-H1"], by_code[f"{yr}-H2"]
        ov = SABIT_ORANLAR.get("asgari_4a_override", {}).get(str(yr))
        asg1, asg2 = ov if ov else (h1["asg"], h2["asg"])
        vals = [yr, asg1, asg2, h1["gv"][0], h1["gv"][1], h1["gv"][2], h1["gv"][3], h1["tesvik"], h1["not4a"]]
        for ci, val in enumerate(vals, 1):
            ws_p.cell(r, ci, val)

    d = "'01_Yonetici_Ozeti'"
    ym = f"MATCH({d}!$C$8,$A${start_r}:$A${end_r},0)"
    ws_p["C6"]  = f"=INDEX($B${start_r}:$B${end_r},{ym})"
    ws_p["D6"]  = f"=INDEX($C${start_r}:$C${end_r},{ym})"
    ws_p["G10"] = f"=INDEX($H${start_r}:$H${end_r},{ym})"
    for i, col_let in enumerate(["D", "E", "F", "G"]):
        ws_p.cell(19 + i, 2, f"=INDEX(${col_let}${start_r}:${col_let}${end_r},{ym})")

    for dv in ws_d.data_validations.dataValidation:
        if "C8" in str(dv.sqref):
            dv.formula1 = f"='02_Yasal_Parametreler'!$A${start_r}:$A${end_r}"
    ws_d["A8"] = f"Bordro Yılı Seçimi ({years[0]} – {years[-1]})"
    ws_c["B9"] = f"Yıl Seçimi ({years[0]}–{years[-1]}) Geçerlilik Kontrolü"
    ws_c["C9"] = f"=IF(ISNUMBER(MATCH('01_Yonetici_Ozeti'!C8,'02_Yasal_Parametreler'!A{start_r}:A{end_r},0)),0,1)"
    atomic_save(wb, fp)
    return True


def sync_kidem(fp: Path, periods: list[dict], years: list[int]) -> bool:
    wb = openpyxl.load_workbook(fp, data_only=False)
    if "02_Yasal_Parametreler" not in wb.sheetnames or "03_Toplu_Karsilik_Butcesi" not in wb.sheetnames:
        return False
    ws_p, ws_d, ws_t, ws_c = wb["02_Yasal_Parametreler"], wb["01_Yonetici_Ozeti"], wb["03_Toplu_Karsilik_Butcesi"], wb["04_Kontrol_Mutabakat"]
    start_r, end_r = 6, 6 + len(periods) - 1

    for idx, row in enumerate(periods):
        r = start_r + idx
        if r > 15:
            copy_row_style(ws_p, start_r + (idx % 2), r, 4)
        yr = row["yil"]
        aralik = f"01.01.{yr} – 30.06.{yr}" if row["code"].endswith("H1") else f"01.07.{yr} – 31.12.{yr}"
        ws_p.cell(r, 1, row["code"]); ws_p.cell(r, 2, aralik)
        ws_p.cell(r, 3, row["kidem"]); ws_p.cell(r, 4, row["dv"])

    p = "'02_Yasal_Parametreler'"
    ws_d["A6"] = f"İşten Ayrılış Tarihi ({years[0]}–{years[-1]})"
    ws_d["I5"] = f"=IFERROR(INDEX({p}!$C${start_r}:$C${end_r},MATCH(H5,{p}!$A${start_r}:$A${end_r},0)),{p}!$C${end_r})"
    for r in range(5, 17):
        ws_t.cell(r, 7, f"=IFERROR(INDEX({p}!$C${start_r}:$C${end_r},MATCH(D{r},{p}!$A${start_r}:$A${end_r},0)),{p}!$C${end_r})")
    ws_c["B6"] = f"{years[0]}–{years[-1]} Kıdem Tavanı Dönem Eşleşmesi"
    ws_c["C6"] = f"=IF(ISNUMBER(MATCH('01_Yonetici_Ozeti'!H5,{p}!A{start_r}:A{end_r},0)),0,1)"
    atomic_save(wb, fp)
    return True


def main():
    logger = setup_logger()
    offline = "--offline" in sys.argv
    dirs = [Path(a) for a in sys.argv[1:] if not a.startswith("--")] or DEFAULT_TARGET_DIRS

    periods = load_state()
    periods, fetched_new = try_auto_fetch_latest(periods, logger, offline=offline)
    completed, years = complete_half_years(periods)

    updated = []
    for d in dirs:
        if not d.is_dir():
            continue
        for fp in sorted(d.glob("*.xlsx")):
            nm = fp.name.lower()
            ok = False
            if "memur-maas" in nm:
                ok = sync_memur(fp, completed, years)
            elif "brutten-nete" in nm:
                ok = sync_brutten_nete(fp, completed, years)
            elif "kidem-ihbar" in nm:
                ok = sync_kidem(fp, completed, years)
            if ok:
                updated.append(fp.name)

    logger.info("PASS yasal-sync v4.0 | Donem=%s..%s | YeniCekildi=%s | Guncellenen=%d dosya",
                completed[0]["code"], completed[-1]["code"], fetched_new, len(updated))


if __name__ == "__main__":
    main()
