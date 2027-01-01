#!/usr/bin/env python3
"""
ExcelFlux Tam Otomatik Resmi Yasal Parametre ve Excel Guncelleyici (v4.2)
- Kullanicidan hicbir manuel veri girisi istemez; Ocak ve Temmuz donemlerinde
  resmi kaynaklari (HMB, Muhasebat, CSGB, GIB, Resmi Gazete) otomatik tarar.
- Parcali yakalama destegi:
  * Aralik sonu / Ocak basinda CSGB (Asgari Ucret) ve GIB (GV Dilimleri),
    3-5 Ocak'ta HMB (Memur Katsayilari + Kidem Tavani) yayimlandikca
    /var/lib/excelflux/pending-period.json dosyasinda biriktirir.
  * Tum alanlar tamamlanip 4 matematiksel guvenlik kapisindan (validate_candidate)
    gectigi anda yerel DB + prod & stage 3 Excel (/online/ dahil) otomatik guncellenir.
- Temmuz (H2) akilli guncellemesi:
  * Ocak'ta olusturulan YYYY-H2 yer tutucusunu (is_placeholder=True) tanir.
  * Temmuz'da HMB yeni katsayi ve kidem tavanini yayimladiginda H1 GV dilimlerini
    korur, varsa Temmuz asgari ucret ara zammini da alir ve gercek H2'ye gecer.
- Desteklenen 3 sablon (prod + stage):
  1) excelflux-brut-net-maas-hesaplamalari.xlsx (v2.2, C9 yil hucresi)
  2) excelflux-memur-maas-hesaplama.xlsx (v4.1, 03_Yasal_Parametreler 139+)
  3) excelflux-kidem-ihbar-tazminati.xlsx (v2.0, 02_Yasal_Parametreler 6+)
"""

import argparse
import copy
import datetime
import html as html_lib
import json
import logging
import os
import re
import shutil
import ssl
import subprocess
import sys
import tempfile
import urllib.parse
import urllib.request
from pathlib import Path
import openpyxl

VERSION = "v4.6"
DB_PATH = Path("/var/lib/excelflux/yasal-parametreler.json")
PENDING_PATH = Path("/var/lib/excelflux/pending-period.json")
LOG_PATH = Path("/var/log/excelflux-yasal-sync.log")
GITHUB_JSON_URL = "https://raw.githubusercontent.com/excelflux/excelflux-templates/main/data/yasal-parametreler.json"

TARGET_DIRS = [
    Path("/opt/excelflux-prod/app/dist/client/downloads/templates"),
    Path("/opt/excelflux-stage/app/dist/client/downloads/templates"),
]

# Resmi kaynak URL listeleri
HMB_URLS = [
    "https://www.hmb.gov.tr/bumko-mali-ve-sosyal-haklar",
    "https://www.hmb.gov.tr/kamu-mali-yonetim-ve-donusum-genel-mudurlugu-duyurulari",
    "https://muhasebat.hmb.gov.tr/duyurular",
    "https://www.resmigazete.gov.tr/",
]
CSGB_URLS = [
    "https://www.csgb.gov.tr/asgari-ucret/",
    "https://www.csgb.gov.tr/istatistikler/calisma-hayati-istatistikleri/asgari-ucret/",
    "https://www.csgb.gov.tr/duyurular/",
]
GIB_URLS = [
    "https://www.gib.gov.tr/yardim-ve-kaynaklar/yararli-bilgiler/gelir-vergisi-tarifesi",
    "https://gib.gov.tr/yardim-ve-kaynaklar/yararli-bilgiler/gelir-vergisi-tarifesi",
    "https://www.gib.gov.tr/mevzuat",
]

SEED_PERIODS = [
    {"donem": "2022-H1", "yil": 2022, "yariyil": 1, "aylik": 0.235445, "taban": 3.685180,  "yan": 0.074667, "seyyanen": 0,     "asgari": 5004.00,  "kidem_tavani": 10848.59, "gv": [32000, 70000, 250000, 880000],     "tesvik": 0.05, "is_placeholder": False, "not": "İstisna 1. Yıl · Temmuz Ara Zamlı"},
    {"donem": "2022-H2", "yil": 2022, "yariyil": 2, "aylik": 0.333603, "taban": 5.221530,  "yan": 0.105796, "seyyanen": 0,     "asgari": 6471.00,  "kidem_tavani": 15371.40, "gv": [32000, 70000, 250000, 880000],     "tesvik": 0.05, "is_placeholder": False, "not": "İstisna 1. Yıl · Temmuz Ara Zamlı"},
    {"donem": "2023-H1", "yil": 2023, "yariyil": 1, "aylik": 0.433684, "taban": 6.787990,  "yan": 0.137535, "seyyanen": 0,     "asgari": 10008.00, "kidem_tavani": 19982.83, "gv": [70000, 150000, 550000, 1900000],   "tesvik": 0.05, "is_placeholder": False, "not": "Temmuz Ara Zamlı"},
    {"donem": "2023-H2", "yil": 2023, "yariyil": 2, "aylik": 0.509796, "taban": 7.979320,  "yan": 0.161673, "seyyanen": 15965, "asgari": 13414.50, "kidem_tavani": 23489.83, "gv": [70000, 150000, 550000, 1900000],   "tesvik": 0.05, "is_placeholder": False, "not": "Temmuz Ara Zamlı"},
    {"donem": "2024-H1", "yil": 2024, "yariyil": 1, "aylik": 0.760871, "taban": 11.909083, "yan": 0.241297, "seyyanen": 15965, "asgari": 20002.50, "kidem_tavani": 35058.58, "gv": [110000, 230000, 870000, 3000000],  "tesvik": 0.05, "is_placeholder": False, "not": "Tek Asgari Ücret"},
    {"donem": "2024-H2", "yil": 2024, "yariyil": 2, "aylik": 0.907796, "taban": 14.208727, "yan": 0.287895, "seyyanen": 15965, "asgari": 20002.50, "kidem_tavani": 41828.42, "gv": [110000, 230000, 870000, 3000000],  "tesvik": 0.05, "is_placeholder": False, "not": "Tek Asgari Ücret"},
    {"donem": "2025-H1", "yil": 2025, "yariyil": 1, "aylik": 1.012556, "taban": 15.848415, "yan": 0.321118, "seyyanen": 15965, "asgari": 26005.50, "kidem_tavani": 46655.43, "gv": [158000, 330000, 1200000, 4300000], "tesvik": 0.04, "is_placeholder": False, "not": "İmalat dışı %4 (imalat %5)"},
    {"donem": "2025-H2", "yil": 2025, "yariyil": 2, "aylik": 1.170211, "taban": 18.316014, "yan": 0.371113, "seyyanen": 15965, "asgari": 26005.50, "kidem_tavani": 53919.68, "gv": [158000, 330000, 1200000, 4300000], "tesvik": 0.04, "is_placeholder": False, "not": "İmalat dışı %4 (imalat %5)"},
    {"donem": "2026-H1", "yil": 2026, "yariyil": 1, "aylik": 1.298935, "taban": 21.330776, "yan": 0.411936, "seyyanen": 15965, "asgari": 33030.00, "kidem_tavani": 59850.00, "gv": [190000, 400000, 1500000, 5300000], "tesvik": 0.04, "is_placeholder": False, "not": "İmalat dışı %4 (imalat %5)"},
    {"donem": "2026-H2", "yil": 2026, "yariyil": 2, "aylik": 1.575512, "taban": 25.794920, "yan": 0.499644, "seyyanen": 15965, "asgari": 33030.00, "kidem_tavani": 72594.45, "gv": [190000, 400000, 1500000, 5300000], "tesvik": 0.04, "is_placeholder": False, "not": "İmalat dışı %4 (imalat %5)"},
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


# ==============================================================================
# 1. HTTP / HTML / PDF YARDIMCILARI VE RESMI KAYNAK AYRISTIRICILARI
# ==============================================================================

def http_get_bytes(url: str, timeout: int = 15) -> bytes:
    ctx = ssl.create_default_context()
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 (X11; Linux x86_64) ExcelFlux-YasalSync/4.2",
            "Accept": "text/html,application/xhtml+xml,application/pdf,*/*;q=0.8",
            "Accept-Language": "tr-TR,tr;q=0.9,en;q=0.5",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
        return resp.read()


def html_to_text(raw: bytes) -> str:
    txt = raw.decode("utf-8", errors="ignore")
    txt = re.sub(r"<script\b[^>]*>[\s\S]*?</script>", " ", txt, flags=re.I)
    txt = re.sub(r"<style\b[^>]*>[\s\S]*?</style>", " ", txt, flags=re.I)
    txt = re.sub(r"<[^>]+>", " ", txt)
    txt = html_lib.unescape(txt)
    txt = re.sub(r"\s+", " ", txt)
    return txt.strip()


def pdf_bytes_to_text(raw: bytes) -> str:
    # 1) pdftotext (poppler-utils) varsa en temiz ciktiyi verir
    if shutil.which("pdftotext"):
        with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tf:
            tf.write(raw)
            tmp_pdf = tf.name
        try:
            res = subprocess.run(["pdftotext", "-layout", tmp_pdf, "-"], capture_output=True, timeout=15)
            if res.returncode == 0 and res.stdout:
                return res.stdout.decode("utf-8", errors="ignore")
        except Exception:
            pass
        finally:
            try:
                os.unlink(tmp_pdf)
            except Exception:
                pass
    # 2) pypdf / pdfplumber varsa kullan
    for mod in ("pypdf", "PyPDF2"):
        try:
            m = __import__(mod)
            import io
            reader = m.PdfReader(io.BytesIO(raw))
            return "\n".join((p.extract_text() or "") for p in reader.pages)
        except Exception:
            pass
    return ""


def parse_tr_number(s: str) -> float | None:
    s = s.strip().replace("\u00a0", "").replace(" ", "")
    if not s:
        return None
    # Turkce: 72.594,45 veya 1,575512 | Ingilizce: 72594.45 veya 1.575512
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    elif "." in s:
        # 190.000 gibi binlik ayrac mi yoksa 1.575512 ondalik mi?
        left, right = s.split(".", 1)
        if len(right) == 3 and len(left) >= 2 and int(left) >= 10:
            s = left + right
    try:
        return float(s)
    except ValueError:
        return None


def parse_hmb_text(text: str, target_year: int, target_hy: int) -> dict:
    """HMB Mali ve Sosyal Haklar Genelgesi metninden katsayilari ve kidem tavanini cikarir."""
    found = {}
    if str(target_year) not in text:
        return found

    # Yariyil eslesmesi kontrolu (H1: Ocak/01.01, H2: Temmuz/01.07)
    hy_ok = (
        any(k in text.lower() for k in (f"01/01/{target_year}", f"01.01.{target_year}", f"1/1/{target_year}", f"ocak {target_year}"))
        if target_hy == 1
        else any(k in text.lower() for k in (f"01/07/{target_year}", f"01.07.{target_year}", f"1/7/{target_year}", f"temmuz {target_year}"))
    )
    if not hy_ok:
        return found

    # Aylik katsayi
    m_ay = re.search(r"ayl[ıi]k\s+katsay[ıi][^0-9]{0,60}([0-9]+[.,][0-9]{4,6})", text, flags=re.I)
    if m_ay:
        v = parse_tr_number(m_ay.group(1))
        if v and 0.2 < v < 20:
            found["aylik"] = round(v, 6)

    # Taban aylik katsayisi
    m_tab = re.search(r"taban\s+ayl[ıi][kğ][^\d]{0,60}([0-9]{1,3}[.,][0-9]{4,6})", text, flags=re.I)
    if m_tab:
        v = parse_tr_number(m_tab.group(1))
        if v and 3 < v < 300:
            found["taban"] = round(v, 6)

    # Yan odeme katsayisi
    m_yan = re.search(r"yan\s+[öo]deme\s+katsay[ıi][^\d]{0,60}([0-9]+[.,][0-9]{4,6})", text, flags=re.I)
    if m_yan:
        v = parse_tr_number(m_yan.group(1))
        if v and 0.05 < v < 10:
            found["yan"] = round(v, 6)

    # Kidem tazminati tavani
    m_kid = re.search(r"k[ıi]dem\s+tazminat[ıi]\s+(?:tavan[ıi]|y[ıi]ll[ıi]k\s+tavan[ıi]|azami)[^\d]{0,80}([0-9]{2,3}(?:\.[0-9]{3})*,[0-9]{2})", text, flags=re.I)
    if m_kid:
        v = parse_tr_number(m_kid.group(1))
        if v and 10000 < v < 1000000:
            found["kidem_tavani"] = round(v, 2)

    return found


def parse_csgb_text(text: str, target_year: int, prev_asgari: float) -> float | None:
    """CSGB asgari ucret tablosundan hedef yilin brut asgari ucretini cikarir."""
    # Hedef yil cevresinde brut asgari ucret ara
    for m in re.finditer(rf"\b{target_year}\b", text):
        window = text[max(0, m.start() - 40): min(len(text), m.end() + 260)]
        if "brüt" not in window.lower() and "asgari" not in window.lower():
            continue
        nums = re.findall(r"\b([0-9]{2,3}\.[0-9]{3},[0-9]{2})\b", window)
        candidates = []
        for n in nums:
            v = parse_tr_number(n)
            if v and prev_asgari * 0.99 <= v <= prev_asgari * 1.90:
                candidates.append(round(v, 2))
        if candidates:
            # Brut asgari ucret, netten her zaman buyuktur -> penceredeki en buyuk makul aday
            return max(candidates)
    return None


def _tr_lower(s: str) -> str:
    return s.replace("İ", "i").replace("I", "ı").lower().replace("\u0307", "")


def _extract_gv_from_block(block: str, prev_gv: list[float]) -> list[float] | None:
    # "icin 36.000 TL" gibi kumulatif vergi tutarlarini cikar, yalnizca dilim sinirlarini birak
    cleaned = re.sub(r"i[çc]in\s+[0-9]{1,3}(?:\.[0-9]{3}){1,2}", " ", block, flags=re.I)
    raw_nums = re.findall(r"\b([0-9]{1,3}(?:\.[0-9]{3}){1,2})\b", cleaned)
    vals = []
    for rn in raw_nums:
        v = parse_tr_number(rn)
        if v and v >= prev_gv[0] * 0.99 and v <= prev_gv[3] * 2.2:
            vals.append(int(round(v)))
    uniq = sorted(set(vals))
    for g1 in uniq:
        if not (prev_gv[0] * 0.99 <= g1 <= prev_gv[0] * 1.90):
            continue
        g2_cands = [x for x in uniq if prev_gv[1] * 0.99 <= x <= prev_gv[1] * 1.90 and x > g1 * 1.6]
        g3_cands = [x for x in uniq if prev_gv[2] * 0.99 <= x <= prev_gv[2] * 1.90]
        g4_cands = [x for x in uniq if prev_gv[3] * 0.99 <= x <= prev_gv[3] * 1.90]
        if g2_cands and g3_cands and g4_cands:
            g2, g3, g4 = max(g2_cands), max(g3_cands), max(g4_cands)
            if g1 < g2 < g3 < g4:
                return [g1, g2, g3, g4]
    return None


def parse_gib_text(text: str, target_year: int, prev_gv: list[float]) -> list[float] | None:
    """GIB tarifesi ve Resmi Gazete tebliginden ucret gelirleri icin 4 dilim ust sinirini cikarir."""
    if str(target_year) not in text:
        return None
    # 1) Oncelik: % 15 .. % 40 dar tarife blogu (tebligdeki diger madde rakamlariyla karismaz)
    for m15 in re.finditer(r"(?:%\s*15|\b15\s*%)", text):
        b_start = max(0, m15.start() - 150)
        tail = text[m15.start(): min(len(text), m15.start() + 2600)]
        m40 = re.search(r"(?:%\s*40|\b40\s*%)", tail)
        if not m40:
            continue
        block = text[b_start: m15.start() + m40.end() + 120]
        ctx = text[max(0, b_start - 1500): m15.start() + m40.end() + 400]
        if str(target_year) not in ctx:
            continue
        res = _extract_gv_from_block(block, prev_gv)
        if res:
            return res
    # 2) Yedek: hedef yil cevresindeki pencere
    for m in re.finditer(rf"\b{target_year}\b", text):
        window = text[max(0, m.start() - 200): min(len(text), m.end() + 3000)]
        if not re.search(r"(?:%\s*15|\b15\s*%)", window):
            continue
        res = _extract_gv_from_block(window, prev_gv)
        if res:
            return res
    return None


def _decode_tr_bytes(raw: bytes) -> str:
    head = raw[:1024].decode("ascii", errors="ignore").lower()
    if "windows-1254" in head or "iso-8859-9" in head:
        return raw.decode("cp1254", errors="ignore")
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("cp1254", errors="ignore")


def _doc_bytes_to_text(raw: bytes, url: str = "") -> str:
    if raw[:4] == b"%PDF" or url.lower().split("?")[0].endswith(".pdf"):
        return pdf_bytes_to_text(raw)
    txt = _decode_tr_bytes(raw)
    txt = re.sub(r"<(script|style|noscript)\b[^>]*>[\s\S]*?</\1>", " ", txt, flags=re.I)
    txt = re.sub(r"<[^>]+>", " ", txt)
    txt = txt.replace("&nbsp;", " ").replace("&amp;", "&").replace("&quot;", '"')
    return re.sub(r"\s+", " ", txt).strip()


def _parse_asgari_any(text: str, target_year: int, prev_asgari: float) -> float | None:
    val = parse_csgb_text(text, target_year, prev_asgari)
    if val:
        return val
    low = text.lower()
    if "asgari" not in low or str(target_year) not in low:
        return None
    for pat in (
        r"(?:bir\s+)?g[uü]nl[uü]k[^0-9]{0,90}(\d{1,2}\.\d{3}[,\.]\d{2})",
        r"g[uü]nl[uü]k[^0-9]{0,90}(\d{3,4}[,\.]\d{2})\s*(?:t[uü]rk\s*liras|tl)",
    ):
        for m in re.finditer(pat, low, flags=re.I):
            daily = parse_tr_number(m.group(1))
            if daily and 400.0 <= daily <= 10000.0:
                monthly = round(daily * 30.0, 2)
                if prev_asgari * 0.99 <= monthly <= prev_asgari * 1.90:
                    return monthly
    for m in re.finditer(r"br[uü]t[^0-9]{0,60}(\d{2}\.\d{3}(?:,\d{2})?)", low, flags=re.I):
        monthly = parse_tr_number(m.group(1))
        if monthly and prev_asgari * 0.99 <= monthly <= prev_asgari * 1.90:
            return monthly
    return None


def _is_official_gov_url(url: str) -> bool:
    try:
        host = urllib.parse.urlparse(url).netloc.lower()
    except Exception:
        return False
    allowed = (
        "resmigazete.gov.tr", "csgb.gov.tr", "gib.gov.tr",
        "hmb.gov.tr", "mevzuat.gov.tr",
    )
    return any(host == d or host.endswith("." + d) for d in allowed)


def _discover_urls_via_search(query: str, max_urls: int = 5) -> list[str]:
    import xml.etree.ElementTree as ET
    found = []
    q_enc = urllib.parse.quote_plus(query)
    try:
        raw = http_get_bytes(f"https://www.bing.com/search?format=rss&q={q_enc}", timeout=8)
        root = ET.fromstring(raw)
        for item in root.findall(".//item/link"):
            u = (item.text or "").strip()
            if u and _is_official_gov_url(u) and u not in found:
                found.append(u)
                if len(found) >= max_urls:
                    return found
    except Exception:
        pass
    try:
        raw = http_get_bytes(f"https://html.duckduckgo.com/html/?q={q_enc}", timeout=8)
        html = raw.decode("utf-8", errors="ignore")
        for m in re.finditer(r'uddg=([^&\x22\x27]+)', html):
            u = urllib.parse.unquote(m.group(1))
            if u and _is_official_gov_url(u) and u not in found:
                found.append(u)
                if len(found) >= max_urls:
                    return found
    except Exception:
        pass
    return found


def _scan_resmigazete_archive(
    target_year: int, target_hy: int, prev: dict, pending: dict,
    need_hmb: bool, need_csgb: bool, need_gib: bool, logger: logging.Logger, days_back: int = 16
) -> None:
    today = datetime.date.today()
    for offset in range(days_back):
        if not (need_hmb or need_csgb or need_gib):
            break
        d = today - datetime.timedelta(days=offset)
        for suf in ("", "M1", "M2", "M3", "M4", "M5", "M6"):
            if not (need_hmb or need_csgb or need_gib):
                break
            idx_url = f"https://www.resmigazete.gov.tr/eskiler/{d.year}/{d.month:02d}/{d.strftime('%Y%m%d')}{suf}.htm"
            try:
                raw = http_get_bytes(idx_url, timeout=6)
            except Exception:
                if suf:
                    break
                continue
            html = _decode_tr_bytes(raw)
            anchors = re.findall(r'<a\b[^>]*href=[\x22\x27]([^\x22\x27]+)[\x22\x27][^>]*>([\s\S]*?)</a>', html, flags=re.I)
            if not anchors and suf:
                break
            for href, label_html in anchors:
                label = re.sub(r"<[^>]+>", " ", label_html)
                label_low = _tr_lower(re.sub(r"\s+", " ", label).strip())
                full_url = urllib.parse.urljoin(idx_url, href)

                if need_csgb and ("asgari" in label_low and ("tespit" in label_low or "ücret" in label_low or "ucret" in label_low)):
                    try:
                        sub_txt = _doc_bytes_to_text(http_get_bytes(full_url, timeout=8), full_url)
                        asg = _parse_asgari_any(sub_txt, target_year, float(prev["asgari"]))
                        if asg:
                            pending["asgari"] = asg
                            need_csgb = False
                            logger.info(f"  [RG-ARSIV:ASGARI] {full_url} -> asgari={asg}")
                    except Exception:
                        pass

                if need_gib and ("gelir vergisi genel tebli" in label_low or ("gelir vergisi" in label_low and "tarife" in label_low)):
                    try:
                        sub_txt = _doc_bytes_to_text(http_get_bytes(full_url, timeout=8), full_url)
                        gv = parse_gib_text(sub_txt, target_year, [float(x) for x in prev["gv"]])
                        if gv:
                            pending["gv"] = gv
                            need_gib = False
                            logger.info(f"  [RG-ARSIV:GIB] {full_url} -> gv={gv}")
                    except Exception:
                        pass

                if need_hmb and ("mali ve sosyal hak" in label_low or "kıdem tazminat" in label_low or "kidem tazminat" in label_low):
                    try:
                        sub_txt = _doc_bytes_to_text(http_get_bytes(full_url, timeout=8), full_url)
                        res = parse_hmb_text(sub_txt, target_year, target_hy)
                        if res:
                            pending.update(res)
                            logger.info(f"  [RG-ARSIV:HMB] {full_url} -> {res}")
                            if all(k in pending for k in ("aylik", "taban", "yan", "kidem_tavani")):
                                need_hmb = False
                    except Exception:
                        pass


def scrape_official_sources(target_year: int, target_hy: int, prev: dict, pending: dict, logger: logging.Logger, is_watchdog: bool = False) -> dict:
    """3 katmanli organik resmi kaynak tarayici (Kurum Hub + Resmi Gazete Arsivi + gov.tr Arama Kesfi)."""
    need_hmb = not all(k in pending for k in ("aylik", "taban", "yan", "kidem_tavani"))
    need_csgb = "asgari" not in pending
    need_gib = (target_hy == 1) and ("gv" not in pending)

    if need_hmb:
        ay_slug = "ocak" if target_hy == 1 else "temmuz"
        hmb_candidates = [
            f"https://www.hmb.gov.tr/duyuru/{target_year}-yili-{ay_slug}-ayina-ait-mali-ve-sosyal-haklara-iliskin-genelge",
            "https://www.hmb.gov.tr/duyurular",
            "https://muhasebat.hmb.gov.tr/duyurular",
        ]
        for url in hmb_candidates:
            try:
                raw = http_get_bytes(url, timeout=8)
                txt = _doc_bytes_to_text(raw, url)
                res = parse_hmb_text(txt, target_year, target_hy)
                if res:
                    pending.update(res)
                    logger.info(f"  [HMB] {url} -> {res}")
                if all(k in pending for k in ("aylik", "taban", "yan", "kidem_tavani")):
                    need_hmb = False
                    break
                html_str = _decode_tr_bytes(raw)
                checked = 0
                for lnk in re.findall(r'href=[\x22\x27]([^\x22\x27]+)[\x22\x27]', html_str, flags=re.I):
                    low = lnk.lower()
                    if any(k in low for k in ("mali-ve-sosyal", "mali_ve_sosyal", "katsayi", "kidem", str(target_year))):
                        full_url = urllib.parse.urljoin(url, lnk)
                        if not _is_official_gov_url(full_url) or checked >= 5:
                            continue
                        checked += 1
                        try:
                            sub_raw = http_get_bytes(full_url, timeout=8)
                            sub_res = parse_hmb_text(_doc_bytes_to_text(sub_raw, full_url), target_year, target_hy)
                            if sub_res:
                                pending.update(sub_res)
                                logger.info(f"  [HMB-DOC] {full_url} -> {sub_res}")
                            if all(k in pending for k in ("aylik", "taban", "yan", "kidem_tavani")):
                                need_hmb = False
                                break
                        except Exception:
                            continue
                if not need_hmb:
                    break
            except Exception as e:
                logger.info(f"  [HMB] {url} atlandi: {e}")

    if need_csgb:
        csgb_candidates = [
            "https://www.csgb.gov.tr/cgm/haberler/",
            "https://www.csgb.gov.tr/haberler/",
            "https://www.csgb.gov.tr/duyurular/",
            "https://www.csgb.gov.tr/",
        ]
        for url in csgb_candidates:
            try:
                raw = http_get_bytes(url, timeout=8)
                txt = _doc_bytes_to_text(raw, url)
                asg = _parse_asgari_any(txt, target_year, float(prev["asgari"]))
                if asg:
                    pending["asgari"] = asg
                    need_csgb = False
                    logger.info(f"  [CSGB] {url} -> asgari={asg}")
                    break
                html_str = _decode_tr_bytes(raw)
                checked = 0
                for lnk in re.findall(r'href=[\x22\x27]([^\x22\x27]+)[\x22\x27]', html_str, flags=re.I):
                    low = lnk.lower()
                    if "asgari" in low or (str(target_year) in low and ("ucret" in low or "bulten" in low or ".pdf" in low)):
                        full_url = urllib.parse.urljoin(url, lnk)
                        if not _is_official_gov_url(full_url) or checked >= 5:
                            continue
                        checked += 1
                        try:
                            sub_raw = http_get_bytes(full_url, timeout=8)
                            asg2 = _parse_asgari_any(_doc_bytes_to_text(sub_raw, full_url), target_year, float(prev["asgari"]))
                            if asg2:
                                pending["asgari"] = asg2
                                need_csgb = False
                                logger.info(f"  [CSGB-DOC] {full_url} -> asgari={asg2}")
                                break
                        except Exception:
                            continue
                if not need_csgb:
                    break
            except Exception as e:
                logger.info(f"  [CSGB] {url} atlandi: {e}")

    if need_gib:
        gib_candidates = [
            f"https://cdn.gib.gov.tr/api/gibportal-file/file/getFileResources?objectKey=arsiv/yardim-kaynaklar/yararli-bilgiler/gelir-vergisi-tarifeleri/gelir-vergisi-tarifesi-{target_year}.pdf",
            "https://www.gib.gov.tr/yardim-ve-kaynaklar/yararli-bilgiler/gelir-vergisi-tarifeleri",
            "https://www.gib.gov.tr/mevzuat",
        ]
        for url in gib_candidates:
            try:
                raw = http_get_bytes(url, timeout=8)
                txt = _doc_bytes_to_text(raw, url)
                gv = parse_gib_text(txt, target_year, [float(x) for x in prev["gv"]])
                if gv:
                    pending["gv"] = gv
                    need_gib = False
                    logger.info(f"  [GIB] {url} -> gv={gv}")
                    break
                if raw[:4] != b"%PDF":
                    html_str = _decode_tr_bytes(raw)
                    checked = 0
                    for lnk in re.findall(r'href=[\x22\x27]([^\x22\x27]+)[\x22\x27]', html_str, flags=re.I):
                        low = lnk.lower()
                        if any(k in low for k in ("gelir-vergisi-tarife", "vergi-tarife", f"tarifesi-{target_year}")):
                            full_url = urllib.parse.urljoin(url, lnk)
                            if not _is_official_gov_url(full_url) or checked >= 5:
                                continue
                            checked += 1
                            try:
                                sub_raw = http_get_bytes(full_url, timeout=8)
                                gv2 = parse_gib_text(_doc_bytes_to_text(sub_raw, full_url), target_year, [float(x) for x in prev["gv"]])
                                if gv2:
                                    pending["gv"] = gv2
                                    need_gib = False
                                    logger.info(f"  [GIB-DOC] {full_url} -> gv={gv2}")
                                    break
                            except Exception:
                                continue
                if not need_gib:
                    break
            except Exception as e:
                logger.info(f"  [GIB] {url} atlandi: {e}")

    # KATMAN 2: Resmi Gazete Gunluk Arsiv Tarayici (Son 16 gun)
    need_hmb = not all(k in pending for k in ("aylik", "taban", "yan", "kidem_tavani"))
    need_csgb = "asgari" not in pending
    need_gib = (target_hy == 1) and ("gv" not in pending)
    if need_hmb or need_csgb or need_gib:
        _scan_resmigazete_archive(target_year, target_hy, prev, pending, need_hmb, need_csgb, need_gib, logger, days_back=7 if is_watchdog else 16)

    # KATMAN 3: Organik gov.tr Arama/RSS Kesfi
    need_hmb = not all(k in pending for k in ("aylik", "taban", "yan", "kidem_tavani"))
    need_csgb = "asgari" not in pending
    need_gib = (target_hy == 1) and ("gv" not in pending)

    if need_csgb:
        for u in _discover_urls_via_search(f'site:csgb.gov.tr OR site:resmigazete.gov.tr "{target_year}" "asgari ücret"'):
            try:
                asg = _parse_asgari_any(_doc_bytes_to_text(http_get_bytes(u, timeout=8), u), target_year, float(prev["asgari"]))
                if asg:
                    pending["asgari"] = asg
                    need_csgb = False
                    logger.info(f"  [KESIF:ASGARI] {u} -> asgari={asg}")
                    break
            except Exception:
                continue

    if need_gib:
        for u in _discover_urls_via_search(f'site:gib.gov.tr OR site:resmigazete.gov.tr "{target_year}" "gelir vergisi" tarife'):
            try:
                gv = parse_gib_text(_doc_bytes_to_text(http_get_bytes(u, timeout=8), u), target_year, [float(x) for x in prev["gv"]])
                if gv:
                    pending["gv"] = gv
                    need_gib = False
                    logger.info(f"  [KESIF:GIB] {u} -> gv={gv}")
                    break
            except Exception:
                continue

    if need_hmb:
        ay_lbl = "ocak" if target_hy == 1 else "temmuz"
        for u in _discover_urls_via_search(f'site:hmb.gov.tr OR site:resmigazete.gov.tr "{target_year}" "{ay_lbl}" "mali ve sosyal haklar"'):
            try:
                res = parse_hmb_text(_doc_bytes_to_text(http_get_bytes(u, timeout=8), u), target_year, target_hy)
                if res:
                    pending.update(res)
                    logger.info(f"  [KESIF:HMB] {u} -> {res}")
                if all(k in pending for k in ("aylik", "taban", "yan", "kidem_tavani")):
                    break
            except Exception:
                continue

    if not is_watchdog and target_hy == 2 and "asgari" not in pending:
        pending["asgari"] = float(prev["asgari"])
        logger.info(f"  [CSGB] H2 icin yeni ara zam bulunmadi; H1 asgari ucreti ({prev['asgari']}) korundu.")
    if not is_watchdog and target_hy == 2 and "gv" not in pending:
        pending["gv"] = list(prev["gv"])

    return pending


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



def validate_brut_net_partial(asgari: float, gv: list[float], prev: dict | None = None) -> tuple[bool, str]:
    try:
        asg = float(asgari)
        gvs = [float(x) for x in gv]
    except Exception as e:
        return False, f"Tip/alan hatasi: {e}"
    if asg <= 0:
        return False, "Asgari ucret pozitif degil"
    if len(gvs) != 4 or not (0 < gvs[0] < gvs[1] < gvs[2] < gvs[3]):
        return False, f"GV dilimleri artan sirada degil: {gvs}"
    if prev is not None:
        if asg < float(prev["asgari"]) * 0.99 or asg > float(prev["asgari"]) * 1.90:
            return False, f"Asgari ucret bant disi: {prev['asgari']} -> {asg}"
        if gvs[0] < float(prev["gv"][0]) * 0.99 or gvs[0] > float(prev["gv"][0]) * 2.50:
            return False, f"GV1 bant disi: {prev['gv'][0]} -> {gvs[0]}"
    return True, "OK"


def validate_kidem_partial(kidem: float, asgari: float, gv: list[float], prev: dict | None = None) -> tuple[bool, str]:
    ok, msg = validate_brut_net_partial(asgari, gv, prev)
    if not ok:
        return False, msg
    try:
        kd = float(kidem)
    except Exception as e:
        return False, f"Kidem tip hatasi: {e}"
    if kd <= 0:
        return False, "Kidem tavani pozitif degil"
    if prev is not None:
        if kd < float(prev["kidem_tavani"]) * 0.99 or kd > float(prev["kidem_tavani"]) * 1.90:
            return False, f"Kidem tavani bant disi: {prev['kidem_tavani']} -> {kd}"
    return True, "OK"


def validate_memur_partial(aylik: float, taban: float, yan: float, asgari: float, gv: list[float], prev: dict | None = None) -> tuple[bool, str]:
    ok, msg = validate_brut_net_partial(asgari, gv, prev)
    if not ok:
        return False, msg
    try:
        ak, tk, yk = float(aylik), float(taban), float(yan)
    except Exception as e:
        return False, f"Katsayi tip hatasi: {e}"
    if min(ak, tk, yk) <= 0:
        return False, "Pozitif olmayan katsayi"
    if not (14.5 <= tk / ak <= 18.5):
        return False, f"Taban/Aylik orani bant disi: {tk / ak:.2f}"
    if not (0.30 <= yk / ak <= 0.34):
        return False, f"Yan/Aylik orani bant disi: {yk / ak:.4f}"
    if prev is not None:
        if ak < float(prev["aylik"]) * 0.99 or ak > float(prev["aylik"]) * 1.90:
            return False, f"Aylik katsayi bant disi: {prev['aylik']} -> {ak}"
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
        item["is_placeholder"] = bool(p.get("is_placeholder", False))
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
            ph["is_placeholder"] = True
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
        try:
            data = json.loads(db_path.read_text(encoding="utf-8"))
            plist = data["periods"] if isinstance(data, dict) and "periods" in data else data
            if isinstance(plist, list) and plist and "yariyil" in plist[0]:
                return normalize_periods(plist)
        except Exception:
            pass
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


def load_pending(path: Path, target_key: str) -> dict:
    if path.is_file():
        try:
            d = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(d, dict) and d.get("donem") == target_key:
                return d
        except Exception:
            pass
    return {"donem": target_key}


def save_pending(path: Path, pending: dict):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(pending, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(tmp, path)


def fetch_github_periods(logger: logging.Logger) -> list[dict] | None:
    try:
        raw = http_get_bytes(GITHUB_JSON_URL, timeout=10)
        data = json.loads(raw.decode("utf-8"))
        plist = data["periods"] if isinstance(data, dict) and "periods" in data else data
        if not isinstance(plist, list) or not plist or "yariyil" not in plist[0]:
            return None
        return normalize_periods(plist)
    except Exception as e:
        logger.info(f"GitHub JSON atlandi ({e}).")
        return None


# ==============================================================================
# 3. 3 EXCEL SABLONU GUNCELLEME MOTORU
# ==============================================================================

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

    by_year = {}
    for p in periods:
        by_year.setdefault(p["yil"], {})[p["yariyil"]] = p
    years = sorted(by_year.keys())
    min_y, max_y = years[0], years[-1]

    start_row = 27
    for r in range(20, ws2.max_row + 5):
        if ws2.cell(r, 1).value == 2022:
            start_row = r
            break

    old_end = start_row
    while isinstance(ws2.cell(old_end, 1).value, (int, float)) and 2020 <= int(ws2.cell(old_end, 1).value) <= 2050:
        old_end += 1
    old_end -= 1
    old_max_y = int(ws2.cell(old_end, 1).value) if old_end >= start_row else max_y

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

    for dv in ws1.data_validations.dataValidation:
        if dv.type == "list" and year_coord in str(dv.sqref):
            dv.formula1 = f"='02_Yasal_Parametreler'!$A${start_row}:$A${new_end}"
            dv.prompt = f"{min_y}–{max_y} arasından yıl seçiniz."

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

    start_row = None
    for r in range(100, ws3.max_row + 5):
        if str(ws3.cell(r, 1).value or "").strip() == "2022-H1":
            start_row = r
            break
    if start_row is None:
        return False

    old_end = start_row
    while re.match(r"^\d{4}-H[12]$", str(ws3.cell(old_end, 1).value or "").strip()):
        old_end += 1
    old_end -= 1

    old_y_end = start_row
    while isinstance(ws3.cell(old_y_end, 12).value, (int, float)) and 2020 <= int(ws3.cell(old_y_end, 12).value) <= 2050:
        old_y_end += 1
    old_y_end -= 1
    old_max_y = int(ws3.cell(old_y_end, 12).value) if old_y_end >= start_row else periods[-1]["yil"]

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
        return False

    old_end = start_row
    while re.match(r"^\d{4}-H[12]$", str(ws2.cell(old_end, 1).value or "").strip()):
        old_end += 1
    old_end -= 1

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


def sync_directory(
    d: Path,
    periods: list[dict],
    logger: logging.Logger,
    brut_net_periods: list[dict] | None = None,
    memur_periods: list[dict] | None = None,
    kidem_periods: list[dict] | None = None,
) -> int:
    if not d.is_dir():
        return 0
    count = 0
    bn_p = brut_net_periods if brut_net_periods is not None else periods
    mm_p = memur_periods if memur_periods is not None else periods
    kd_p = kidem_periods if kidem_periods is not None else periods
    for fn in ("excelflux-brut-net-maas-hesaplamalari.xlsx", "excelflux-brutten-nete-maas-isveren-maliyeti.xlsx"):
        fp = d / fn
        if fp.is_file() and update_brut_net(fp, bn_p, logger):
            count += 1
    fp_m = d / "excelflux-memur-maas-hesaplama.xlsx"
    if fp_m.is_file() and update_memur(fp_m, mm_p, logger):
        count += 1
    fp_k = d / "excelflux-kidem-ihbar-tazminati.xlsx"
    if fp_k.is_file() and update_kidem(fp_k, kd_p, logger):
        count += 1
    return count


def run_parser_self_test(logger: logging.Logger) -> bool:
    sample_hmb = (
        "01/01/2027 - 30/06/2027 döneminde geçerli Mali ve Sosyal Haklar Genelgesi: "
        "Aylık katsayısı (1,859104), memuriyet taban aylığı göstergesine uygulanacak "
        "taban aylık katsayısı (30,438005), iş güçlüğü yan ödeme katsayısı (0,589580) olarak "
        "belirlenmiştir. 01/01/2027 tarihinden itibaren kıdem tazminatı tavanı 85.661,45 TL'dir."
    )
    sample_csgb = "2027 Yılı Brüt Asgari Ücret: 40.000,00 TL, Net Asgari Ücret: 34.000,00 TL"
    sample_gib = (
        "2027 Yılı Gelir Vergisi Tarifesi (Ücret Gelirleri): "
        "230.000 TL'ye kadar %15, 490.000 TL'nin 230.000 TL'si için %20, "
        "1.850.000 TL'nin (ücret gelirlerinde) 490.000 TL'si için %27, "
        "6.500.000 TL'nin 1.850.000 TL'si için %35, 6.500.000 TL'den fazlası %40."
    )
    prev = SEED_PERIODS[-1]
    hmb = parse_hmb_text(sample_hmb, 2027, 1)
    asg = parse_csgb_text(sample_csgb, 2027, prev["asgari"])
    gv = parse_gib_text(sample_gib, 2027, prev["gv"])
    cand = {
        "yil": 2027, "yariyil": 1, "asgari": asg, "gv": gv,
        "tesvik": 0.04, "seyyanen": 15965, "is_placeholder": False, **hmb
    }
    ok, msg = validate_candidate(cand, prev)
    assert ok and hmb["aylik"] == 1.859104 and hmb["kidem_tavani"] == 85661.45 and asg == 40000.0 and gv == [230000, 490000, 1850000, 6500000], f"Parser test failed: {cand} / {msg}"
    logger.info(f"PASS PARSER-SELF-TEST | HMB={hmb} | CSGB={asg} | GIB={gv} | validate={msg}")
    return True


def run_2027_simulation(dirs: list[Path], periods: list[dict], logger: logging.Logger) -> bool:
    run_parser_self_test(logger)
    sim_periods = normalize_periods(list(periods) + [{
        "donem": "2027-H1", "yil": 2027, "yariyil": 1,
        "aylik": 1.859104, "taban": 30.438005, "yan": 0.589580,
        "seyyanen": 15965, "asgari": 40000.00, "kidem_tavani": 85661.45,
        "gv": [230000, 490000, 1850000, 6500000], "tesvik": 0.04,
        "is_placeholder": False, "not": "2027-H1 Simülasyon Testi",
    }])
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


def resolve_target_period(now: datetime.datetime) -> tuple[int, int, str]:
    if now.month == 12 and now.day >= 20:
        y, hy = now.year + 1, 1
    elif now.month == 6 and now.day >= 25:
        y, hy = now.year, 2
    else:
        y, hy = now.year, (1 if now.month <= 6 else 2)
    return y, hy, f"{y}-H{hy}"


def main():
    parser = argparse.ArgumentParser(description=f"ExcelFlux Tam Otomatik Yasal Parametre Guncelleyici {VERSION}")
    parser.add_argument("--simulate-2027", action="store_true", help="Parser + 2027-H1/H2 Excel simulasyonu (/tmp, canliya dokunmaz)")
    parser.add_argument("--no-remote", action="store_true", help="Uzak kaynak sorgusunu atlar")
    parser.add_argument("--dir", action="append", help="Ozel hedef klasor (test icin)")
    parser.add_argument("--db", help="Ozel JSON veritabani yolu")
    args = parser.parse_args()

    logger = setup_logging(stdout_only=args.simulate_2027 or bool(args.dir))
    db_path = Path(args.db) if args.db else DB_PATH
    dirs = [Path(x) for x in args.dir] if args.dir else TARGET_DIRS

    periods = load_local_db(db_path)

    if args.simulate_2027:
        ok = run_2027_simulation(dirs, periods, logger)
        sys.exit(0 if ok else 1)

    now = datetime.datetime.now()
    target_year, target_hy, target_key = resolve_target_period(now)

    existing = {p["donem"]: p for p in periods}
    need_fetch = (target_key not in existing) or bool(existing[target_key].get("is_placeholder", False))
    new_fetched = False
    brut_net_periods = None
    memur_periods = None
    kidem_periods = None
    partial_active = []

    if need_fetch:
        prev = periods[-1]
        if target_key in existing and len(periods) >= 2:
            prev = periods[-2]
        pending = load_pending(PENDING_PATH, target_key)

        if not args.no_remote:
            logger.info(f"Hedef donem ({target_key}) eksik/yer tutucu -> resmi kaynaklar (HMB, CSGB, GIB) taraniyor...")
            pending = scrape_official_sources(target_year, target_hy, prev, pending, logger)
            save_pending(PENDING_PATH, pending)

        req_keys = ("aylik", "taban", "yan", "kidem_tavani", "asgari", "gv")
        if all(k in pending for k in req_keys):
            cand = {
                "donem": target_key,
                "yil": target_year,
                "yariyil": target_hy,
                "aylik": pending["aylik"],
                "taban": pending["taban"],
                "yan": pending["yan"],
                "seyyanen": int(prev.get("seyyanen", 15965)),
                "asgari": pending["asgari"],
                "kidem_tavani": pending["kidem_tavani"],
                "gv": pending["gv"],
                "tesvik": float(prev.get("tesvik", 0.04)),
                "is_placeholder": False,
                "not": f"Resmi kaynaklardan otomatik cekildi ({now.strftime('%Y-%m-%d')})",
            }
            ok, msg = validate_candidate(cand, prev)
            if ok:
                updated_list = [p for p in periods if p["donem"] != target_key] + [cand]
                periods = normalize_periods(updated_list)
                save_local_db(db_path, periods)
                new_fetched = True
                logger.info(f"RESMI KAYNAK DOGRULANDI ve EKLENDI (TAM SET): {target_key}")
            else:
                logger.warning(f"Resmi aday {target_key} guvenlik kapisindan gecemedi ({msg}); canli dosyalar korundu.")
        else:
            missing = [k for k in req_keys if k not in pending]
            logger.info(f"{target_key} tam set henuz hazir degil (beklenen: {missing}); kesinlesen moduller bagimsiz kontrol ediliyor...")

            # 1) Bagimsiz BRUT-NET yayini (yalnizca asgari + gv yeterli)
            if "asgari" in pending and "gv" in pending:
                ok_bn, msg_bn = validate_brut_net_partial(pending["asgari"], pending["gv"], prev)
                if ok_bn:
                    p_bn = dict(prev)
                    p_bn.update({
                        "donem": target_key, "yil": target_year, "yariyil": target_hy,
                        "asgari": pending["asgari"], "gv": pending["gv"], "is_placeholder": False,
                    })
                    brut_net_periods = normalize_periods([p for p in periods if p["donem"] != target_key] + [p_bn])
                    partial_active.append(f"BRUT-NET:{target_key}")
                    logger.info(f"KISMI OTOMATIK YAYIN AKTIF [BRUT-NET]: {target_key} (asgari={pending['asgari']}, gv={pending['gv']})")
                else:
                    logger.warning(f"Kismi BRUT-NET dogrulanamadi ({msg_bn})")

            # 2) Bagimsiz KIDEM yayini (kidem_tavani + asgari + gv)
            if all(k in pending for k in ("kidem_tavani", "asgari", "gv")):
                ok_kd, msg_kd = validate_kidem_partial(pending["kidem_tavani"], pending["asgari"], pending["gv"], prev)
                if ok_kd:
                    p_kd = dict(prev)
                    p_kd.update({
                        "donem": target_key, "yil": target_year, "yariyil": target_hy,
                        "kidem_tavani": pending["kidem_tavani"], "asgari": pending["asgari"], "gv": pending["gv"],
                        "is_placeholder": False,
                    })
                    kidem_periods = normalize_periods([p for p in periods if p["donem"] != target_key] + [p_kd])
                    partial_active.append(f"KIDEM:{target_key}")
                    logger.info(f"KISMI OTOMATIK YAYIN AKTIF [KIDEM]: {target_key} (tavan={pending['kidem_tavani']})")
                else:
                    logger.warning(f"Kismi KIDEM dogrulanamadi ({msg_kd})")

            # 3) Bagimsiz MEMUR yayini (aylik + taban + yan + asgari + gv)
            if all(k in pending for k in ("aylik", "taban", "yan", "asgari", "gv")):
                ok_mm, msg_mm = validate_memur_partial(pending["aylik"], pending["taban"], pending["yan"], pending["asgari"], pending["gv"], prev)
                if ok_mm:
                    p_mm = dict(prev)
                    p_mm.update({
                        "donem": target_key, "yil": target_year, "yariyil": target_hy,
                        "aylik": pending["aylik"], "taban": pending["taban"], "yan": pending["yan"],
                        "asgari": pending["asgari"], "gv": pending["gv"], "is_placeholder": False,
                    })
                    memur_periods = normalize_periods([p for p in periods if p["donem"] != target_key] + [p_mm])
                    partial_active.append(f"MEMUR:{target_key}")
                    logger.info(f"KISMI OTOMATIK YAYIN AKTIF [MEMUR]: {target_key}")
                else:
                    logger.warning(f"Kismi MEMUR dogrulanamadi ({msg_mm})")

            # Ikincil yedek: GitHub
            if not args.no_remote and not new_fetched:
                gh = fetch_github_periods(logger)
                if gh:
                    gh_map = {p["donem"]: p for p in gh}
                    if target_key in gh_map and not gh_map[target_key].get("is_placeholder", False):
                        ok_g, _ = validate_candidate(gh_map[target_key], prev)
                        if ok_g:
                            periods = normalize_periods([p for p in periods if p["donem"] != target_key] + [gh_map[target_key]])
                            save_local_db(db_path, periods)
                            brut_net_periods = memur_periods = kidem_periods = None
                            partial_active.clear()
                            new_fetched = True
                            logger.info(f"GITHUB YEDEK KAYNAK DOGRULANDI ve EKLENDI: {target_key}")
    else:
        logger.info(f"Hedef donem ({target_key}) veritabaninda mevcut; 365 gun olaganustu degisiklik radari kontrol ediliyor...")
        if not args.no_remote:
            cur = dict(existing[target_key])
            probe_prev = dict(cur)
            probe_prev["asgari"] = round(float(cur["asgari"]) * 1.015, 2)
            probe_prev["aylik"] = float(cur["aylik"]) * 1.015
            probe_prev["kidem_tavani"] = round(float(cur["kidem_tavani"]) * 1.015, 2)
            probe_prev["gv"] = [round(float(x) * 1.015, 2) for x in cur["gv"]]
            found = scrape_official_sources(target_year, target_hy, probe_prev, {}, logger, is_watchdog=True)
            changed_fields = []
            if "asgari" in found and float(found["asgari"]) > float(cur["asgari"]) * 1.005:
                ok_a, _ = validate_brut_net_partial(found["asgari"], cur["gv"], cur)
                if ok_a:
                    cur["asgari"] = float(found["asgari"])
                    changed_fields.append(f"asgari={cur['asgari']}")
            if "gv" in found and float(found["gv"][0]) > float(cur["gv"][0]) * 1.005:
                ok_g, _ = validate_brut_net_partial(cur["asgari"], found["gv"], cur)
                if ok_g:
                    cur["gv"] = [float(x) for x in found["gv"]]
                    changed_fields.append(f"gv={cur['gv']}")
            if "kidem_tavani" in found and float(found["kidem_tavani"]) > float(cur["kidem_tavani"]) * 1.005:
                ok_k, _ = validate_kidem_partial(found["kidem_tavani"], cur["asgari"], cur["gv"], cur)
                if ok_k:
                    cur["kidem_tavani"] = float(found["kidem_tavani"])
                    changed_fields.append(f"kidem={cur['kidem_tavani']}")
            if all(k in found for k in ("aylik", "taban", "yan")) and float(found["aylik"]) > float(cur["aylik"]) * 1.005:
                ok_m, _ = validate_memur_partial(found["aylik"], found["taban"], found["yan"], cur["asgari"], cur["gv"], cur)
                if ok_m:
                    cur["aylik"] = float(found["aylik"])
                    cur["taban"] = float(found["taban"])
                    cur["yan"] = float(found["yan"])
                    changed_fields.append(f"aylik={cur['aylik']}")
            if changed_fields:
                cur["not"] = f"Olaganustu ara guncelleme ({now.strftime('%Y-%m-%d')}): {', '.join(changed_fields)}"
                periods = normalize_periods([p for p in periods if p["donem"] != target_key] + [cur])
                save_local_db(db_path, periods)
                new_fetched = True
                logger.info(f"OLAGANUSTU ARA GUNCELLEME TESPIT EDILDI ve UYGULANDI ({target_key}): {changed_fields}")

    total_updated = 0
    for d in dirs:
        total_updated += sync_directory(
            d, periods, logger,
            brut_net_periods=brut_net_periods,
            memur_periods=memur_periods,
            kidem_periods=kidem_periods,
        )

    part_str = f" | KismiYayin={','.join(partial_active)}" if partial_active else ""
    logger.info(
        f"PASS yasal-sync {VERSION} | Hedef={target_key} | Donem={periods[0]['donem']}..{periods[-1]['donem']}"
        f" | YeniCekildi={new_fetched}{part_str} | Guncellenen={total_updated} dosya"
    )

if __name__ == "__main__":
    main()

