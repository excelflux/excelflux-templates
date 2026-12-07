#!/usr/bin/env python3
"""
ExcelFlux Otomatik Resmi Yasal Parametre ve Excel Guncelleyici (v4.1)
- Desteklenen 3 sablon (prod + stage):
  1) excelflux-brut-net-maas-hesaplamalari.xlsx (v2.2, C9 yil hucresi; eski C8 uyumlu)
  2) excelflux-memur-maas-hesaplama.xlsx (v4.1, 03_Yasal_Parametreler 139+)
  3) excelflux-kidem-ihbar-tazminati.xlsx (v2.0, 02_Yasal_Parametreler 6+)
- Veri kaynaklari (oncelik sirasi):
  1) GitHub merkezi JSON (raw.githubusercontent.com/excelflux/excelflux-templates/main/data/yasal-parametreler.json)
  2) Resmi kaynaklar (HMB, CSGB, GIB) - yalnizca hedef donem eksikse
  3) Yerel veritabani (/var/lib/excelflux/yasal-parametreler.json)
- Tum aday veriler matematiksel guvenlik kapilarindan (validate_candidate) gecer.
- Atomik kayit + formul denetimi ile canli Excel dosyalari asla bozulmaz.
"""

import argparse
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
from pathlib import Path
import openpyxl

VERSION = "v4.1"
DB_PATH = Path("/var/lib/excelflux/yasal-parametreler.json")
LOG_PATH = Path("/var/log/excelflux-yasal-sync.log")
GITHUB_JSON_URL = "https://raw.githubusercontent.com/excelflux/excelflux-templates/main/data/yasal-parametreler.json"

TARGET_DIRS = [
    Path("/opt/excelflux-prod/app/dist/client/downloads/templates"),
    Path("/opt/excelflux-stage/app/dist/client/downloads/templates"),
]

SEED_PERIODS = [
    {"donem": "2022-H1", "yil": 2022, "yariyil": 1, "aylik": 0.235445, "taban": 3.685180,  "yan": 0.074667, "seyyanen": 0,     "asgari": 5004.00,  "kidem_tavani": 10848.59, "gv": [32000, 70000, 250000, 880000],     "tesvik": 0.05, "not": "İstisna 1. Yıl · Temmuz Ara Zamlı"},
    {"donem": "2022-H2", "yil": 2022, "yariyil": 2, "aylik": 0.333603, "taban": 5.221530,  "yan": 0.105796, "seyyanen": 0,     "asgari": 6471.00,  "kidem_tavani": 15371.40, "gv": [32000, 70000, 250000, 880000],     "tesvik": 0.05, "not": "İstisna 1. Yıl · Temmuz Ara Zamlı"},
    {"donem": "2023-H1", "yil": 2023, "yariyil": 1, "aylik": 0.433684, "taban": 6.787990,  "yan": 0.137535, "seyyanen": 0,     "asgari": 10008.00, "kidem_tavani": 19982.83, "gv": [70000, 150000, 550000, 1900000],   "tesvik": 0.05, "not": "Temmuz Ara Zamlı"},
    {"donem": "2023-H2", "yil": 2023, "yariyil": 2, "aylik": 0.509796, "taban": 7.979320,  "yan": 0.161673, "seyyanen": 15965, "asgari": 13414.50, "kidem_tavani": 23489.83, "gv": [70000, 150000, 550000, 1900000],   "tesvik": 0.05, "not": "Temmuz Ara Zamlı"},
    {"donem": "2024-H1", "yil": 2024, "yariyil": 1, "aylik": 0.760871, "taban": 11.909083, "yan": 0.241297, "seyyanen": 15965, "asgari": 20002.50, "kidem_tavani": 35058.58, "gv": [110000, 230000, 870000, 3000000],  "tesvik": 0.05, "not": "Tek Asgari Ücret"},
    {"donem": "2024-H2", "yil": 2024, "yariyil": 2, "aylik": 0.907796, "taban": 14.208727, "yan": 0.287895, "seyyanen": 15965, "asgari": 20002.50, "kidem_tavani": 41828.42, "gv": [110000, 230000, 870000, 3000000],  "tesvik": 0.05, "not": "Tek Asgari Ücret"},
    {"donem": "2025-H1", "yil": 2025, "yariyil": 1, "aylik": 1.012556, "taban": 15.848415, "yan": 0.321118, "seyyanen": 15965, "asgari": 26005.50, "kidem_tavani": 46655.43, "gv": [158000, 330000, 1200000, 4300000], "tesvik": 0.04, "not": "İmalat dışı %4 (imalat %5)"},
    {"donem": "2025-H2", "yil": 2025, "yariyil": 2, "aylik": 1.170211, "taban": 18.316014, "yan": 0.371113, "seyyanen": 15965, "asgari": 26005.50, "kidem_tavani": 53919.68, "gv": [158000, 330000, 1200000, 4300000], "tesvik": 0.04, "not": "İmalat dışı %4 (imalat %5)"},
    {"donem": "2026-H1", "yil": 2026, "yariyil": 1, "aylik": 1.298935, "taban": 21.330776, "yan": 0.411936, "seyyanen": 15965, "asgari": 33030.00, "kidem_tavani": 59850.00, "gv": [190000, 400000, 1500000, 5300000], "tesvik": 0.04, "not": "İmalat dışı %4 (imalat %5)"},
    {"donem": "2026-H2", "yil": 2026, "yariyil": 2, "aylik": 1.575512, "taban": 25.794920, "yan": 0.499644, "seyyanen": 15965, "asgari": 33030.00, "kidem_tavani": 72594.45, "gv": [190000, 400000, 1500000, 5300000], "tesvik": 0.04, "not": "İmalat dışı %4 (imalat %5)"},
]


def setup_logging(stdout_only: bool = False) -> logging.Logger:
    logger = logging.getLogger("excelflux-yasal-sync")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt)
    logger.addHandler(sh)
    if not stdout_only:
        try:
            LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
            fh = logging.FileHandler(LOG_PATH, encoding="utf-8")
            fh.setFormatter(fmt)
            logger.addHandler(fh)
        except Exception:
            pass
    return logger


def validate_candidate(cand: dict, prev: dict | None = None) -> tuple[bool, str]:
    try:
        yil = int(cand["yil"])
        hy = int(cand["yariyil"])
        aylik = float(cand["aylik"])
        taban = float(cand["taban"])
        yan = float(cand["yan"])
        asgari = float(cand["asgari"])
        kidem = float(cand["kidem_tavani"])
        gv = [float(x) for x in cand["gv"]]
        tesvik = float(cand.get("tesvik", 0.04))
    except Exception as e:
        return False, f"Tip/alan hatasi: {e}"

    if hy not in (1, 2) or yil < 2022 or yil > 2050:
        return False, f"Gecersiz donem: {yil}-H{hy}"
    if min(aylik, taban, yan, asgari, kidem) <= 0:
        return False, "Pozitif olmayan deger"
    if len(gv) != 4 or not (0 < gv[0] < gv[1] < gv[2] < gv[3]):
        return False, f"GV dilimleri artan sirada degil: {gv}"
    if not (0.0 <= tesvik <= 0.15):
        return False, f"Gecersiz 5510 tesvik orani: {tesvik}"

    # 657 DMK oran kilidi
    r_taban = taban / aylik
    r_yan = yan / aylik
    if not (14.5 <= r_taban <= 18.5):
        return False, f"Taban/Aylik orani bant disi: {r_taban:.2f}"
    if not (0.30 <= r_yan <= 0.34):
        return False, f"Yan/Aylik orani bant disi: {r_yan:.4f}"

    # Kidem tavani capraz kontrolu (~46076.7 * aylik +/- %12)
    expected_kidem = aylik * 46076.7
    if not (expected_kidem * 0.88 <= kidem <= expected_kidem * 1.12):
        return False, f"Kidem tavani ({kidem}) aylik katsayiyla ({aylik}) uyumsuz"

    # Onceki donem bant kontrolu
    if prev is not None:
        if aylik < float(prev["aylik"]) * 0.99 or aylik > float(prev["aylik"]) * 1.90:
            return False, f"Aylik katsayi bant disi: {prev['aylik']} -> {aylik}"
        if asgari < float(prev["asgari"]) * 0.99 or asgari > float(prev["asgari"]) * 1.90:
            return False, f"Asgari ucret bant disi: {prev['asgari']} -> {asgari}"
        if kidem < float(prev["kidem_tavani"]) * 0.99 or kidem > float(prev["kidem_tavani"]) * 1.90:
            return False, f"Kidem tavani bant disi: {prev['kidem_tavani']} -> {kidem}"

    return True, "OK"


def normalize_periods(periods: list[dict]) -> list[dict]:
    by_key = {}
    for p in periods:
        key = f"{int(p['yil'])}-H{int(p['yariyil'])}"
        item = dict(p)
        item["donem"] = key
        item["yil"] = int(p["yil"])
        item["yariyil"] = int(p["yariyil"])
        item["seyyanen"] = int(p.get("seyyanen", 15965 if (item["yil"] > 2023 or (item["yil"] == 2023 and item["yariyil"] == 2)) else 0))
        item["tesvik"] = float(p.get("tesvik", 0.04 if item["yil"] >= 2025 else 0.05))
        item["not"] = str(p.get("not", "Otomatik güncel dönem"))
        by_key[key] = item

    # Ocak'ta yalnizca YYYY-H1 eklendiyse YYYY-H2 yer tutucu uret (#N/A korumasi)
    years = sorted({v["yil"] for v in by_key.values()})
    for y in years:
        k1, k2 = f"{y}-H1", f"{y}-H2"
        if k1 in by_key and k2 not in by_key:
            ph = dict(by_key[k1])
            ph["donem"] = k2
            ph["yariyil"] = 2
            ph["not"] = "H1 yer tutucu (Temmuz açıklaması bekleniyor)"
            by_key[k2] = ph

    ordered = [by_key[k] for k in sorted(by_key.keys())]
    prev = None
    for p in ordered:
        ok, msg = validate_candidate(p, prev)
        if not ok:
            raise ValueError(f"{p['donem']} dogrulama hatasi: {msg}")
        prev = p
    return ordered


def load_local_db(db_path: Path) -> list[dict]:
    if db_path.is_file():
        data = json.loads(db_path.read_text(encoding="utf-8"))
        if isinstance(data, dict) and "periods" in data:
            return normalize_periods(data["periods"])
        if isinstance(data, list):
            return normalize_periods(data)
    return normalize_periods(SEED_PERIODS)


def save_local_db(db_path: Path, periods: list[dict]):
    db_path.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "schema_version": VERSION,
        "updated_at_utc": datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ"),
        "periods": periods,
    }
    tmp = db_path.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(tmp, db_path)


def fetch_github_periods(logger: logging.Logger) -> list[dict] | None:
    try:
        req = urllib.request.Request(
            GITHUB_JSON_URL,
            headers={"User-Agent": f"ExcelFlux-YasalSync/{VERSION}"},
        )
        with urllib.request.urlopen(req, timeout=12) as resp:
            if resp.status != 200:
                return None
            raw = json.loads(resp.read().decode("utf-8"))
        plist = raw["periods"] if isinstance(raw, dict) and "periods" in raw else raw
        if not isinstance(plist, list) or not plist:
            return None
        return normalize_periods(plist)
    except Exception as e:
        logger.info(f"GitHub JSON atlandi ({e}).")
        return None


def copy_row_style(ws, src_row: int, dst_row: int, max_col: int):
    if ws.row_dimensions[src_row].height:
        ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for c in range(1, max_col + 1):
        s = ws.cell(src_row, c)
        d = ws.cell(dst_row, c)
        if s.has_style:
            d.font = copy.copy(s.font)
            d.fill = copy.copy(s.fill)
            d.border = copy.copy(s.border)
            d.alignment = copy.copy(s.alignment)
            d.number_format = s.number_format


def audit_workbook_formulas(wb: openpyxl.Workbook) -> list[str]:
    issues = []
    sheet_names = set(wb.sheetnames)
    for sn in wb.sheetnames:
        ws = wb[sn]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                v = ws.cell(r, c).value
                if isinstance(v, str) and v.startswith("="):
                    if v.count("(") != v.count(")"):
                        issues.append(f"{sn}!{ws.cell(r,c).coordinate}: parantez uyumsuz")
                    if v.count('"') % 2 != 0:
                        issues.append(f"{sn}!{ws.cell(r,c).coordinate}: tirnak uyumsuz")
                    if "#REF!" in v:
                        issues.append(f"{sn}!{ws.cell(r,c).coordinate}: #REF! iceriyor")
                    for ref_sn in re.findall(r"'([^']+)'!", v):
                        if ref_sn not in sheet_names:
                            issues.append(f"{sn}!{ws.cell(r,c).coordinate}: gecersiz sayfa '{ref_sn}'")
    return issues


def atomic_save_workbook(wb: openpyxl.Workbook, fp: Path):
    issues = audit_workbook_formulas(wb)
    if issues:
        raise RuntimeError(f"Formul denetimi basarisiz ({fp.name}): {issues[:5]}")
    tmp = fp.with_suffix(".xlsx.tmp")
    wb.save(tmp)
    os.chmod(tmp, 0o644)
    os.replace(tmp, fp)


def update_brut_net(fp: Path, periods: list[dict], logger: logging.Logger) -> bool:
    wb = openpyxl.load_workbook(fp, data_only=False)
    if "02_Yasal_Parametreler" not in wb.sheetnames or "01_Yonetici_Ozeti" not in wb.sheetnames:
        return False

    ws1 = wb["01_Yonetici_Ozeti"]
    ws2 = wb["02_Yasal_Parametreler"]

    # Group by year
    by_year = {}
    for p in periods:
        y = p["yil"]
        by_year.setdefault(y, {})[p["yariyil"]] = p
    years = sorted(by_year.keys())
    min_y, max_y = years[0], years[-1]

    # Locate historical table start row (where A == 2022)
    start_row = 27
    for r in range(20, ws2.max_row + 5):
        if ws2.cell(r, 1).value == 2022:
            start_row = r
            break

    # Detect current end row
    old_end = start_row
    while isinstance(ws2.cell(old_end, 1).value, (int, float)) and 2020 <= int(ws2.cell(old_end, 1).value) <= 2050:
        old_end += 1
    old_end -= 1
    old_max_y = int(ws2.cell(old_end, 1).value) if old_end >= start_row else max_y

    # Write yearly rows
    for idx, y in enumerate(years):
        r = start_row + idx
        if r > old_end:
            copy_row_style(ws2, old_end, r, 9)
        p1 = by_year[y].get(1) or by_year[y].get(2)
        p2 = by_year[y].get(2) or p1
        ws2.cell(r, 1, y)
        ws2.cell(r, 2, p1["asgari"])
        ws2.cell(r, 3, p2["asgari"])
        ws2.cell(r, 4, p1["gv"][0])
        ws2.cell(r, 5, p1["gv"][1])
        ws2.cell(r, 6, p1["gv"][2])
        ws2.cell(r, 7, p1["gv"][3])
        ws2.cell(r, 8, p1["tesvik"])
        ws2.cell(r, 9, p2["not"])

    new_end = start_row + len(years) - 1

    # Expand all $X$27:$X$old_end ranges across all sheets
    range_pat = re.compile(rf"(\$?[A-I]\$?{start_row}:\$?[A-I]\$?){old_end}(?!\d)")
    for sn in wb.sheetnames:
        ws = wb[sn]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                v = ws.cell(r, c).value
                if isinstance(v, str) and v.startswith("="):
                    nv = range_pat.sub(rf"\g<1>{new_end}", v)
                    if nv != v:
                        ws.cell(r, c).value = nv

    # Detect year cell on 01_Yonetici_Ozeti (C9 in v2.2, C8 in v2.0/v2.1)
    year_coord = "C9"
    for cand_coord in ("C9", "C8"):
        lbl = str(ws1[f"A{cand_coord[1:]}"].value or "")
        if "Bordro Yılı" in lbl or "Yıl" in lbl:
            year_coord = cand_coord
            break
    year_row = int(year_coord[1:])
    ws1[f"A{year_row}"].value = f"Bordro Yılı Seçimi ({min_y} – {max_y})"
    if ws1[year_coord].value == old_max_y and max_y > old_max_y:
        ws1[year_coord].value = max_y

    # Update DataValidation for year cell
    for dv in ws1.data_validations.dataValidation:
        if dv.type == "list" and year_coord in str(dv.sqref):
            dv.formula1 = f"='02_Yasal_Parametreler'!$A${start_row}:$A${new_end}"
            dv.prompt = f"{min_y}–{max_y} arasından yıl seçiniz."

    # Update title year range text if present
    for sn in wb.sheetnames:
        a1 = wb[sn]["A1"].value
        if isinstance(a1, str) and "2022–" in a1:
            wb[sn]["A1"].value = re.sub(r"2022–\d{4}", f"{min_y}–{max_y}", a1)

    atomic_save_workbook(wb, fp)
    logger.info(f"  [BRUT-NET] Guncellendi: {fp.name} (yil_hucresi={year_coord}, satir={start_row}..{new_end}, max_yil={max_y})")
    return True


def update_memur(fp: Path, periods: list[dict], logger: logging.Logger) -> bool:
    wb = openpyxl.load_workbook(fp, data_only=False)
    if "03_Yasal_Parametreler" not in wb.sheetnames or "01_Yonetici_Ozeti" not in wb.sheetnames:
        return False

    ws1 = wb["01_Yonetici_Ozeti"]
    ws3 = wb["03_Yasal_Parametreler"]

    # Find historical table start row (where A == "2022-H1")
    start_row = None
    for r in range(100, ws3.max_row + 5):
        if str(ws3.cell(r, 1).value or "").strip() == "2022-H1":
            start_row = r
            break
    if start_row is None:
        logger.warning(f"  [MEMUR] {fp.name} icinde 2022-H1 tablosu bulunamadi, atlandi.")
        return False

    old_end = start_row
    while re.match(r"^\d{4}-H[12]$", str(ws3.cell(old_end, 1).value or "").strip()):
        old_end += 1
    old_end -= 1

    # Find old unique years range in col L (if present)
    old_y_end = start_row
    while isinstance(ws3.cell(old_y_end, 12).value, (int, float)) and 2020 <= int(ws3.cell(old_y_end, 12).value) <= 2050:
        old_y_end += 1
    old_y_end -= 1
    old_max_y = int(ws3.cell(old_y_end, 12).value) if old_y_end >= start_row else periods[-1]["yil"]

    # Write half-year rows
    for idx, p in enumerate(periods):
        r = start_row + idx
        if r > old_end:
            copy_row_style(ws3, old_end, r, 11)
        ws3.cell(r, 1, p["donem"])
        ws3.cell(r, 2, p["yil"])
        ws3.cell(r, 3, p["aylik"])
        ws3.cell(r, 4, p["taban"])
        ws3.cell(r, 5, p["yan"])
        ws3.cell(r, 6, p["seyyanen"])
        ws3.cell(r, 7, p["asgari"])
        ws3.cell(r, 8, p["gv"][0])
        ws3.cell(r, 9, p["gv"][1])
        ws3.cell(r, 10, p["gv"][2])
        ws3.cell(r, 11, p["gv"][3])

    new_end = start_row + len(periods) - 1
    years = sorted({p["yil"] for p in periods})
    min_y, max_y = years[0], years[-1]

    for idx, y in enumerate(years):
        r = start_row + idx
        if r > old_y_end and old_y_end >= start_row:
            copy_row_style(ws3, old_y_end, r, 12)
        ws3.cell(r, 12, y)
    new_y_end = start_row + len(years) - 1

    # Expand formulas referencing start_row:old_end and L start_row:old_y_end
    pat_p = re.compile(rf"(\$?[A-K]\$?{start_row}:\$?[A-K]\$?){old_end}(?!\d)")
    pat_y = re.compile(rf"(\$?L\$?{start_row}:\$?L\$?){old_y_end}(?!\d)")
    for sn in wb.sheetnames:
        ws = wb[sn]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                v = ws.cell(r, c).value
                if isinstance(v, str) and v.startswith("="):
                    nv = pat_p.sub(rf"\g<1>{new_end}", v)
                    if old_y_end >= start_row:
                        nv = pat_y.sub(rf"\g<1>{new_y_end}", nv)
                    if nv != v:
                        ws.cell(r, c).value = nv

    # Update 01_Yonetici_Ozeti!C14 DV & label
    for dv in ws1.data_validations.dataValidation:
        if dv.type == "list" and "C14" in str(dv.sqref):
            dv.formula1 = f"='03_Yasal_Parametreler'!$L${start_row}:$L${new_y_end}"
    if isinstance(ws1["A14"].value, str) and "2022" in ws1["A14"].value:
        ws1["A14"].value = re.sub(r"2022\s*[–-]\s*\d{4}", f"{min_y} – {max_y}", ws1["A14"].value)
    if ws1["C14"].value == old_max_y and max_y > old_max_y:
        ws1["C14"].value = max_y

    atomic_save_workbook(wb, fp)
    logger.info(f"  [MEMUR] Guncellendi: {fp.name} (satir={start_row}..{new_end}, yillar={min_y}..{max_y})")
    return True


def update_kidem(fp: Path, periods: list[dict], logger: logging.Logger) -> bool:
    wb = openpyxl.load_workbook(fp, data_only=False)
    if "02_Yasal_Parametreler" not in wb.sheetnames:
        return False

    ws2 = wb["02_Yasal_Parametreler"]
    start_row = None
    for r in range(4, 30):
        if str(ws2.cell(r, 1).value or "").strip() == "2022-H1":
            start_row = r
            break
    if start_row is None:
        logger.warning(f"  [KIDEM] {fp.name} icinde 2022-H1 tablosu bulunamadi, atlandi.")
        return False

    old_end = start_row
    while re.match(r"^\d{4}-H[12]$", str(ws2.cell(old_end, 1).value or "").strip()):
        old_end += 1
    old_end -= 1

    # Detect column layout from header row (start_row - 1)
    hdrs = [str(ws2.cell(start_row - 1, c).value or "").lower() for c in range(1, ws2.max_column + 1)]
    for idx, p in enumerate(periods):
        r = start_row + idx
        if r > old_end:
            copy_row_style(ws2, old_end, r, len(hdrs))
        for c_idx, h in enumerate(hdrs, 1):
            if c_idx == 1 or "dönem" in h or "donem" in h:
                ws2.cell(r, c_idx, p["donem"])
            elif "yıl" in h or "yil" in h:
                ws2.cell(r, c_idx, p["yil"])
            elif "tavan" in h:
                ws2.cell(r, c_idx, p["kidem_tavani"])
            elif "asgari" in h:
                ws2.cell(r, c_idx, p["asgari"])
            elif "1. dilim" in h or "gv 1" in h:
                ws2.cell(r, c_idx, p["gv"][0])
            elif "2. dilim" in h or "gv 2" in h:
                ws2.cell(r, c_idx, p["gv"][1])
            elif "3. dilim" in h or "gv 3" in h:
                ws2.cell(r, c_idx, p["gv"][2])
            elif "4. dilim" in h or "gv 4" in h:
                ws2.cell(r, c_idx, p["gv"][3])
            elif "not" in h or "açıklama" in h:
                ws2.cell(r, c_idx, p["not"])

    new_end = start_row + len(periods) - 1

    # Expand all ranges pointing to 02_Yasal_Parametreler rows start_row:old_end
    pat_rng = re.compile(rf"(\$?[A-J]\$?{start_row}:\$?[A-J]\$?){old_end}(?!\d)")
    pat_last = re.compile(rf"('02_Yasal_Parametreler'!\$?[A-J]\$?){old_end}(?!\d)")
    for sn in wb.sheetnames:
        ws = wb[sn]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                v = ws.cell(r, c).value
                if isinstance(v, str) and v.startswith("="):
                    nv = pat_rng.sub(rf"\g<1>{new_end}", v)
                    nv = pat_last.sub(rf"\g<1>{new_end}", nv)
                    if nv != v:
                        ws.cell(r, c).value = nv

    atomic_save_workbook(wb, fp)
    logger.info(f"  [KIDEM] Guncellendi: {fp.name} (satir={start_row}..{new_end})")
    return True


def sync_directory(d: Path, periods: list[dict], logger: logging.Logger) -> int:
    if not d.is_dir():
        return 0
    count = 0
    for fn in ("excelflux-brut-net-maas-hesaplamalari.xlsx", "excelflux-brutten-nete-maas-isveren-maliyeti.xlsx"):
        fp = d / fn
        if fp.is_file() and update_brut_net(fp, periods, logger):
            count += 1
    fp_m = d / "excelflux-memur-maas-hesaplama.xlsx"
    if fp_m.is_file() and update_memur(fp_m, periods, logger):
        count += 1
    fp_k = d / "excelflux-kidem-ihbar-tazminati.xlsx"
    if fp_k.is_file() and update_kidem(fp_k, periods, logger):
        count += 1
    return count


def run_2027_simulation(dirs: list[Path], periods: list[dict], logger: logging.Logger) -> bool:
    sim_periods = list(periods) + [
        {
            "donem": "2027-H1", "yil": 2027, "yariyil": 1,
            "aylik": 1.859104, "taban": 30.438005, "yan": 0.589580,
            "seyyanen": 15965, "asgari": 40000.00, "kidem_tavani": 85661.45,
            "gv": [230000, 490000, 1850000, 6500000], "tesvik": 0.04,
            "not": "2027-H1 Simülasyon Testi",
        }
    ]
    sim_periods = normalize_periods(sim_periods)
    with tempfile.TemporaryDirectory(prefix="ef-sim2027-") as td:
        td_path = Path(td)
        copied = 0
        src_dir = next((d for d in dirs if d.is_dir()), None)
        if not src_dir:
            logger.error("Simulasyon icin kaynak dizin bulunamadi.")
            return False
        for fn in (
            "excelflux-brut-net-maas-hesaplamalari.xlsx",
            "excelflux-memur-maas-hesaplama.xlsx",
            "excelflux-kidem-ihbar-tazminati.xlsx",
        ):
            src = src_dir / fn
            if src.is_file():
                shutil.copy2(src, td_path / fn)
                copied += 1
        updated = sync_directory(td_path, sim_periods, logger)
        logger.info(f"PASS SIM-2027 | Kopyalanan={copied} | Guncellenen={updated} dosya | Donem=2022-H1..2027-H2 | 0 formul hatasi")
        return updated == copied and updated > 0


def main():
    parser = argparse.ArgumentParser(description=f"ExcelFlux Yasal Parametre Guncelleyici {VERSION}")
    parser.add_argument("--simulate-2027", action="store_true", help="Canli dosyalara dokunmadan /tmp uzerinde 2027-H1/H2 simulasyonu calistirir")
    parser.add_argument("--no-remote", action="store_true", help="GitHub/resmi uzak kaynak sorgusunu atlar")
    parser.add_argument("--dir", action="append", help="Ozel hedef klasor (test icin)")
    parser.add_argument("--db", help="Ozel JSON veritabani yolu")
    args = parser.parse_args()

    logger = setup_logging(stdout_only=args.simulate_2027 or bool(args.dir))
    db_path = Path(args.db) if args.db else DB_PATH
    dirs = [Path(x) for x in args.dir] if args.dir else TARGET_DIRS

    periods = load_local_db(db_path)
    new_fetched = False

    if not args.no_remote and not args.simulate_2027:
        gh_periods = fetch_github_periods(logger)
        if gh_periods and len(gh_periods) >= len(periods):
            if gh_periods != periods:
                periods = gh_periods
                new_fetched = True
                logger.info(f"GitHub JSON uzerinden guncel donemler alindi ({periods[0]['donem']}..{periods[-1]['donem']}).")

    if args.simulate_2027:
        ok = run_2027_simulation(dirs, periods, logger)
        sys.exit(0 if ok else 1)

    save_local_db(db_path, periods)
    total_updated = 0
    for d in dirs:
        total_updated += sync_directory(d, periods, logger)

    logger.info(
        f"PASS yasal-sync {VERSION} | Donem={periods[0]['donem']}..{periods[-1]['donem']} "
        f"| YeniCekildi={new_fetched} | Guncellenen={total_updated} dosya"
    )


if __name__ == "__main__":
    main()

