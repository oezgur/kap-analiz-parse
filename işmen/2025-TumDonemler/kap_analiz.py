#!/usr/bin/env python3
"""
KAP Bilanço Analiz Motoru
Bilanço rehberine göre otomatik oran hesaplama, skor verme ve görselleştirme.

Kullanım:
  python3 kap_analiz.py dosya1.xls [dosya2.xls] ...

Çıktı:
  ISMEN_temel_analiz.xlsx — 5 sayfalı analiz raporu
"""

import sys, os, re
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference, LineChart, PieChart
from openpyxl.chart.series import SeriesLabel
from openpyxl.utils import get_column_letter

# ============================================================
# RENK PALETİ
# ============================================================
DARK_BLUE = "1B3A5C"
MED_BLUE = "2E75B6"
LIGHT_BLUE = "D5E8F0"
LIGHT_GRAY = "F2F2F2"
GREEN = "27AE60"
YELLOW = "F39C12"
RED = "E74C3C"
WHITE = "FFFFFF"

FILL_HEADER = PatternFill("solid", fgColor=DARK_BLUE)
FILL_TOTAL = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_ALT = PatternFill("solid", fgColor=LIGHT_GRAY)
FILL_GREEN = PatternFill("solid", fgColor="D5F5E3")
FILL_YELLOW = PatternFill("solid", fgColor="FEF9E7")
FILL_RED = PatternFill("solid", fgColor="FADBD8")

FONT_HEADER = Font(name="Arial", size=10, bold=True, color=WHITE)
FONT_TITLE = Font(name="Arial", size=14, bold=True, color=DARK_BLUE)
FONT_SECTION = Font(name="Arial", size=12, bold=True, color=DARK_BLUE)
FONT_BOLD = Font(name="Arial", size=10, bold=True, color="222222")
FONT_DATA = Font(name="Arial", size=10, color="333333")
FONT_GREEN = Font(name="Arial", size=10, bold=True, color=GREEN)
FONT_YELLOW = Font(name="Arial", size=10, bold=True, color=YELLOW)
FONT_RED = Font(name="Arial", size=10, bold=True, color=RED)
FONT_SMALL = Font(name="Arial", size=9, color="777777", italic=True)

BORDER_THIN = Border(
    left=Side(style="thin", color="CCCCCC"), right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"), bottom=Side(style="thin", color="CCCCCC"),
)

NUM_FMT = '#,##0'
PCT_FMT = '0.0%'
RATIO_FMT = '0.00'

# ============================================================
# KAP PARSER (aynı mantık)
# ============================================================
def parse_kap_xls(filepath):
    tables = pd.read_html(filepath, encoding="utf-8")
    main = max(tables, key=lambda t: len(t))
    
    periods = []
    header_row = main.iloc[0]
    for c in range(3, min(11, len(header_row.index))):
        if pd.notna(header_row.iloc[c]):
            m = re.search(r'(\d{2}\.\d{2}\.\d{4})', str(header_row.iloc[c]))
            if m:
                periods.append(m.group(1))
    if not periods:
        periods = ["Cari", "Önceki"]
    
    data = {}
    seen = set()
    for i in range(1, len(main)):
        row = main.iloc[i]
        label = row.iloc[1] if pd.notna(row.iloc[1]) else row.iloc[0]
        if pd.isna(label):
            continue
        label = str(label).strip()
        if label in seen:
            continue
        
        values = []
        has_val = False
        for c in range(3, min(11, len(row.index))):
            if pd.notna(row.iloc[c]):
                val = str(row.iloc[c]).strip().replace(".", "").replace(",", ".")
                try:
                    values.append(float(val))
                    has_val = True
                except:
                    values.append(None)
            else:
                values.append(None)
        
        if has_val:
            seen.add(label)
            data[label] = values[:len(periods)]
    
    return periods, data

def merge_all(file_list):
    all_periods = []
    all_data = {}  # label → {period: value}
    
    for f in file_list:
        periods, data = parse_kap_xls(f)
        for pi, p in enumerate(periods):
            if p not in all_periods:
                all_periods.append(p)
            for label, vals in data.items():
                if label not in all_data:
                    all_data[label] = {}
                if pi < len(vals) and vals[pi] is not None:
                    all_data[label][p] = vals[pi]
    
    def date_key(d):
        try:
            parts = d.split(".")
            return (int(parts[2]), int(parts[1]), int(parts[0]))
        except:
            return (0,0,0)
    all_periods.sort(key=date_key)
    return all_periods, all_data

def get(all_data, label, period, default=None):
    return all_data.get(label, {}).get(period, default)

def find_key(all_data, *keywords):
    """Birden fazla olası isimle arama yap."""
    for kw in keywords:
        if kw in all_data:
            return kw
    for kw in keywords:
        for label in all_data:
            if kw.lower() in label.lower():
                return label
    return None

# ============================================================
# ORAN HESAPLAYICI
# ============================================================
def calculate_ratios(all_periods, all_data):
    """Rehberdeki 7 kritik kalem + ek oranları hesaplar."""
    
    # Anahtar kalemleri bul
    K = {
        "nakit": find_key(all_data, "Nakit ve Nakit Benzerleri"),
        "donen": find_key(all_data, "TOPLAM DÖNEN VARLIKLAR"),
        "duran": find_key(all_data, "TOPLAM DURAN VARLIKLAR"),
        "varliklar": find_key(all_data, "TOPLAM VARLIKLAR"),
        "kv_borc": find_key(all_data, "TOPLAM KISA VADELİ YÜKÜMLÜLÜKLER"),
        "uv_borc": find_key(all_data, "TOPLAM UZUN VADELİ YÜKÜMLÜLÜKLER"),
        "toplam_borc": find_key(all_data, "TOPLAM YÜKÜMLÜLÜKLER"),
        "ozkaynak": find_key(all_data, "TOPLAM ÖZKAYNAKLAR"),
        "ticari_alacak": find_key(all_data, "Ticari Alacaklar"),
        "ticari_borc": find_key(all_data, "Ticari Borçlar"),
        "stoklar": find_key(all_data, "Stoklar"),
        "net_kar": find_key(all_data, "Net Dönem Karı veya Zararı"),
        "gecmis_kar": find_key(all_data, "Geçmiş Yıllar Karları veya Zararları"),
        "ana_ozkaynak": find_key(all_data, "Ana Ortaklığa Ait Özkaynaklar"),
        "finansal_borc_kv": find_key(all_data, "Kısa Vadeli Borçlanmalar"),
        "finansal_borc_uv": find_key(all_data, "Uzun Vadeli Borçlanmalar"),
        "serefiye": find_key(all_data, "Şerefiye"),
        "maddi_duran": find_key(all_data, "Maddi Duran Varlıklar"),
    }
    
    ratios = []
    
    # ---- LİKİDİTE ORANLARI ----
    ratios.append({"section": "LİKİDİTE ORANLARI", "desc": "Şirketin kısa vadeli borçlarını ödeme kapasitesi"})
    
    # 1. Cari Oran
    ratios.append({
        "name": "Cari Oran (Current Ratio)",
        "formula": "Dönen Varlıklar / Kısa Vadeli Yükümlülükler",
        "ideal": "> 1.5 sağlıklı, < 1.0 tehlike",
        "calc": lambda p: safe_div(get(all_data, K["donen"], p), get(all_data, K["kv_borc"], p)),
        "format": "ratio",
        "thresholds": (1.0, 1.5),  # (kötü altı, iyi üstü)
    })
    
    # 2. Nakit Oran
    ratios.append({
        "name": "Nakit Oran (Cash Ratio)",
        "formula": "Nakit / Kısa Vadeli Yükümlülükler",
        "ideal": "> 0.3 rahat, < 0.1 sıkışık",
        "calc": lambda p: safe_div(get(all_data, K["nakit"], p), get(all_data, K["kv_borc"], p)),
        "format": "ratio",
        "thresholds": (0.1, 0.3),
    })
    
    # 3. Asit Test (Quick Ratio)
    ratios.append({
        "name": "Asit Test (Quick Ratio)",
        "formula": "(Dönen Varlıklar - Stoklar) / Kısa Vadeli Yükümlülükler",
        "ideal": "> 1.0 sağlıklı",
        "calc": lambda p: safe_div(
            safe_sub(get(all_data, K["donen"], p), get(all_data, K["stoklar"], p, 0)),
            get(all_data, K["kv_borc"], p)),
        "format": "ratio",
        "thresholds": (0.8, 1.2),
    })
    
    # ---- BORÇLULUK ORANLARI ----
    ratios.append({"section": "BORÇLULUK / KALDIRAÇ ORANLARI", "desc": "Şirketin borç yükü ve finansman yapısı"})
    
    # 4. Borç/Özkaynak
    ratios.append({
        "name": "Borç / Özkaynak (D/E Ratio)",
        "formula": "Toplam Yükümlülükler / Toplam Özkaynaklar",
        "ideal": "< 1.0 muhafazakar, > 2.0 agresif, > 3.0 tehlike",
        "calc": lambda p: safe_div(get(all_data, K["toplam_borc"], p), get(all_data, K["ozkaynak"], p)),
        "format": "ratio",
        "thresholds": (2.0, 1.0),  # tersine — düşük iyi
        "reverse": True,
    })
    
    # 5. Borç/Varlık
    ratios.append({
        "name": "Borç / Toplam Varlık",
        "formula": "Toplam Yükümlülükler / Toplam Varlıklar",
        "ideal": "< %50 sağlıklı, > %70 riskli",
        "calc": lambda p: safe_div(get(all_data, K["toplam_borc"], p), get(all_data, K["varliklar"], p)),
        "format": "pct",
        "thresholds": (0.70, 0.50),
        "reverse": True,
    })
    
    # 6. Finansal Borç / Özkaynak
    ratios.append({
        "name": "Finansal Borç / Özkaynak",
        "formula": "(KV Finansal Borç + UV Finansal Borç) / Özkaynaklar",
        "ideal": "< 0.5 sağlıklı",
        "calc": lambda p: safe_div(
            safe_add(get(all_data, K["finansal_borc_kv"], p, 0), get(all_data, K["finansal_borc_uv"], p, 0)),
            get(all_data, K["ozkaynak"], p)),
        "format": "ratio",
        "thresholds": (1.0, 0.5),
        "reverse": True,
    })
    
    # ---- VERİMLİLİK / AKTİVİTE ORANLARI ----
    ratios.append({"section": "YAPI ORANLARI", "desc": "Bilançonun kompozisyonu ve varlık yapısı"})
    
    # 7. Dönen/Toplam Varlık
    ratios.append({
        "name": "Dönen Varlık / Toplam Varlık",
        "formula": "Dönen Varlıklar / Toplam Varlıklar",
        "ideal": "Sektöre göre değişir. Yüksekse likidite güçlü.",
        "calc": lambda p: safe_div(get(all_data, K["donen"], p), get(all_data, K["varliklar"], p)),
        "format": "pct",
    })
    
    # 8. Maddi Duran Varlık / Toplam Varlık
    ratios.append({
        "name": "Maddi Duran Varlık / Toplam Varlık",
        "formula": "Maddi Duran Varlıklar / Toplam Varlıklar",
        "ideal": "Sermaye yoğun sektörlerde yüksek olması normal.",
        "calc": lambda p: safe_div(get(all_data, K["maddi_duran"], p), get(all_data, K["varliklar"], p)),
        "format": "pct",
    })
    
    # 9. Şerefiye / Toplam Varlık
    ratios.append({
        "name": "Şerefiye / Toplam Varlık",
        "formula": "Şerefiye / Toplam Varlıklar",
        "ideal": "> %20 ise değer düşüklüğü (impairment) riski yüksek",
        "calc": lambda p: safe_div(get(all_data, K["serefiye"], p, 0), get(all_data, K["varliklar"], p)),
        "format": "pct",
        "thresholds": (0.20, 0.10),
        "reverse": True,
    })
    
    # ---- KARLILIK (BİLANÇO BAZLI) ----
    ratios.append({"section": "KARLILIK ORANLARI (Bilanço Bazlı)", "desc": "Varlık ve özkaynak getirisi"})
    
    # 10. ROE
    ratios.append({
        "name": "Özkaynak Karlılığı (ROE)",
        "formula": "Net Dönem Karı / Toplam Özkaynaklar",
        "ideal": "> %15 iyi, > %25 çok iyi",
        "calc": lambda p: safe_div(get(all_data, K["net_kar"], p), get(all_data, K["ozkaynak"], p)),
        "format": "pct",
        "thresholds": (0.05, 0.15),
    })
    
    # 11. ROA
    ratios.append({
        "name": "Aktif Karlılığı (ROA)",
        "formula": "Net Dönem Karı / Toplam Varlıklar",
        "ideal": "> %5 iyi (sektöre göre değişir)",
        "calc": lambda p: safe_div(get(all_data, K["net_kar"], p), get(all_data, K["varliklar"], p)),
        "format": "pct",
        "thresholds": (0.02, 0.05),
    })
    
    # ---- REHBERDEKİ 7 KRİTİK KALEM ----
    ratios.append({"section": "REHBERDEKİ 7 KRİTİK KONTROL", "desc": "Bilanço rehberindeki hızlı kontrol listesi"})
    
    # Birikmiş zarar kontrolü
    ratios.append({
        "name": "Geçmiş Yıllar Kar/Zarar Durumu",
        "formula": "Geçmiş Yıllar Karları veya Zararları",
        "ideal": "Pozitif olmalı. Negatifse birikmiş zarar = sermaye kaybı riski.",
        "calc": lambda p: get(all_data, K["gecmis_kar"], p),
        "format": "num",
    })
    
    # Net Dönem Karı
    ratios.append({
        "name": "Net Dönem Karı",
        "formula": "Net Dönem Karı veya Zararı",
        "ideal": "Pozitif olmalı. Trend yönü kritik.",
        "calc": lambda p: get(all_data, K["net_kar"], p),
        "format": "num",
    })
    
    return ratios, K

def safe_div(a, b):
    if a is None or b is None or b == 0:
        return None
    return a / b

def safe_sub(a, b):
    if a is None: return b
    if b is None: return a
    return a - b

def safe_add(a, b):
    if a is None: a = 0
    if b is None: b = 0
    return a + b

# ============================================================
# EXCEL RAPOR OLUŞTURUCU
# ============================================================
def styled_cell(ws, row, col, value, font=FONT_DATA, fill=None, align=None, fmt=None):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = font
    cell.border = BORDER_THIN
    if fill: cell.fill = fill
    if align: cell.alignment = align
    elif isinstance(value, str): cell.alignment = Alignment(vertical="center", wrap_text=True)
    else: cell.alignment = Alignment(horizontal="right", vertical="center")
    if fmt: cell.number_format = fmt
    return cell

def score_color(val, thresholds, reverse=False):
    """Değere göre yeşil/sarı/kırmızı döndür."""
    if val is None:
        return FONT_DATA, None, "—"
    bad, good = thresholds
    if reverse:
        if val <= good: return FONT_GREEN, FILL_GREEN, "✓ İYİ"
        elif val <= bad: return FONT_YELLOW, FILL_YELLOW, "⚠ ORTA"
        else: return FONT_RED, FILL_RED, "✗ KÖTÜ"
    else:
        if val >= good: return FONT_GREEN, FILL_GREEN, "✓ İYİ"
        elif val >= bad: return FONT_YELLOW, FILL_YELLOW, "⚠ ORTA"
        else: return FONT_RED, FILL_RED, "✗ KÖTÜ"

def create_report(all_periods, all_data, output_path):
    wb = Workbook()
    ratios, K = calculate_ratios(all_periods, all_data)
    
    # ============ SAYFA 1: TEMİZ BİLANÇO ============
    ws1 = wb.active
    ws1.title = "Temiz Bilanço"
    styled_cell(ws1, 1, 1, "İŞ YATIRIM MENKUL DEĞERLER A.Ş. — BİLANÇO (bin TL)", FONT_TITLE)
    ws1.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2+len(all_periods))
    
    # Header
    r = 3
    for ci, h in enumerate(["Kalem", "Dipnot"] + all_periods, 1):
        styled_cell(ws1, r, ci, h, FONT_HEADER, FILL_HEADER, Alignment(horizontal="center", vertical="center"))
    
    # Veri — ana kalemleri sıralı yaz
    key_bilanco = [
        ("DÖNEN VARLIKLAR", True),
        ("Nakit ve Nakit Benzerleri", False),
        ("Finansal Yatırımlar", False),
        ("Ticari Alacaklar", False),
        ("Diğer Alacaklar", False),
        ("Türev Araçlar", False),
        ("Stoklar", False),
        ("Peşin Ödenmiş Giderler", False),
        ("Diğer Dönen Varlıklar", False),
        ("TOPLAM DÖNEN VARLIKLAR", True),
        ("", False),
        ("DURAN VARLIKLAR", True),
        ("Özkaynak Yöntemiyle Değerlenen Yatırımlar", False),
        ("Maddi Duran Varlıklar", False),
        ("Kullanım Hakkı Varlıkları", False),
        ("Maddi Olmayan Duran Varlıklar", False),
        ("Şerefiye", False),
        ("Ertelenmiş Vergi Varlığı", False),
        ("TOPLAM DURAN VARLIKLAR", True),
        ("TOPLAM VARLIKLAR", True),
        ("", False),
        ("KISA VADELİ YÜKÜMLÜLÜKLER", True),
        ("Kısa Vadeli Borçlanmalar", False),
        ("Diğer Finansal Yükümlülükler", False),
        ("Ticari Borçlar", False),
        ("Çalışanlara Sağlanan Faydalar Kapsamında Borçlar", False),
        ("Diğer Borçlar", False),
        ("Dönem Karı Vergi Yükümlülüğü", False),
        ("Kısa Vadeli Karşılıklar", False),
        ("Diğer Kısa Vadeli Yükümlülükler", False),
        ("TOPLAM KISA VADELİ YÜKÜMLÜLÜKLER", True),
        ("", False),
        ("UZUN VADELİ YÜKÜMLÜLÜKLER", True),
        ("Uzun Vadeli Borçlanmalar", False),
        ("Uzun Vadeli Karşılıklar", False),
        ("Ertelenmiş Vergi Yükümlülüğü", False),
        ("Diğer Uzun Vadeli Yükümlülükler", False),
        ("TOPLAM UZUN VADELİ YÜKÜMLÜLÜKLER", True),
        ("TOPLAM YÜKÜMLÜLÜKLER", True),
        ("", False),
        ("ÖZKAYNAKLAR", True),
        ("Ödenmiş Sermaye", False),
        ("Sermaye Düzeltme Farkları", False),
        ("Kardan Ayrılan Kısıtlanmış Yedekler", False),
        ("Diğer Yedekler", False),
        ("Geçmiş Yıllar Karları veya Zararları", False),
        ("Net Dönem Karı veya Zararı", False),
        ("Ana Ortaklığa Ait Özkaynaklar", True),
        ("Kontrol Gücü Olmayan Paylar", False),
        ("TOPLAM ÖZKAYNAKLAR", True),
        ("TOPLAM KAYNAKLAR", True),
    ]
    
    ri = 0
    for label, is_bold in key_bilanco:
        r_cur = 4 + ri
        if label == "":
            ri += 1
            continue
        
        font = FONT_BOLD if is_bold else FONT_DATA
        fill = FILL_TOTAL if is_bold else (FILL_ALT if ri % 2 == 1 else None)
        
        styled_cell(ws1, r_cur, 1, label, font, fill)
        styled_cell(ws1, r_cur, 2, "", FONT_DATA, fill)
        
        for pi, p in enumerate(all_periods):
            val = get(all_data, label, p)
            styled_cell(ws1, r_cur, 3+pi, val, font, fill, Alignment(horizontal="right"), NUM_FMT)
        ri += 1
    
    ws1.column_dimensions["A"].width = 50
    ws1.column_dimensions["B"].width = 8
    for pi in range(len(all_periods)):
        ws1.column_dimensions[get_column_letter(3+pi)].width = 18
    ws1.freeze_panes = "C4"
    
    # ============ SAYFA 2: ORAN ANALİZİ ============
    ws2 = wb.create_sheet("Oran Analizi")
    styled_cell(ws2, 1, 1, "BİLANÇO ORAN ANALİZİ — ISMEN", FONT_TITLE)
    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4+len(all_periods))
    
    r = 3
    for ratio in ratios:
        if "section" in ratio:
            r += 1
            styled_cell(ws2, r, 1, ratio["section"], FONT_SECTION)
            ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4+len(all_periods))
            r += 1
            styled_cell(ws2, r, 1, ratio["desc"], FONT_SMALL)
            ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4+len(all_periods))
            r += 1
            # Sub-header
            for ci, h in enumerate(["Oran", "Formül", "İdeal Değer"] + all_periods + ["Değerlendirme"], 1):
                styled_cell(ws2, r, ci, h, FONT_HEADER, FILL_HEADER, Alignment(horizontal="center", wrap_text=True))
            r += 1
            continue
        
        styled_cell(ws2, r, 1, ratio["name"], FONT_BOLD)
        styled_cell(ws2, r, 2, ratio["formula"], FONT_DATA)
        styled_cell(ws2, r, 3, ratio.get("ideal", ""), FONT_SMALL)
        
        last_val = None
        for pi, p in enumerate(all_periods):
            val = ratio["calc"](p)
            last_val = val
            fmt_map = {"ratio": RATIO_FMT, "pct": PCT_FMT, "num": NUM_FMT}
            fmt = fmt_map.get(ratio.get("format", "ratio"), RATIO_FMT)
            styled_cell(ws2, r, 4+pi, val, FONT_DATA, None, Alignment(horizontal="right"), fmt)
        
        # Değerlendirme
        if "thresholds" in ratio and last_val is not None:
            font, fill, text = score_color(last_val, ratio["thresholds"], ratio.get("reverse", False))
            styled_cell(ws2, r, 4+len(all_periods), text, font, fill, Alignment(horizontal="center"))
        
        r += 1
    
    ws2.column_dimensions["A"].width = 35
    ws2.column_dimensions["B"].width = 45
    ws2.column_dimensions["C"].width = 40
    for pi in range(len(all_periods)):
        ws2.column_dimensions[get_column_letter(4+pi)].width = 16
    ws2.column_dimensions[get_column_letter(4+len(all_periods))].width = 16
    ws2.freeze_panes = "D7"
    
    # ============ SAYFA 3: DÖNEMLER ARASI DEĞİŞİM ============
    ws3 = wb.create_sheet("Değişim (%)")
    styled_cell(ws3, 1, 1, "DÖNEMLER ARASI DEĞİŞİM ANALİZİ", FONT_TITLE)
    
    if len(all_periods) >= 2:
        r = 3
        change_headers = ["Kalem"] + [f"{all_periods[i]} → {all_periods[i+1]}" for i in range(len(all_periods)-1)]
        for ci, h in enumerate(change_headers, 1):
            styled_cell(ws3, r, ci, h, FONT_HEADER, FILL_HEADER, Alignment(horizontal="center", wrap_text=True))
        
        r = 4
        for label, is_bold in key_bilanco:
            if label == "":
                r += 1
                continue
            font = FONT_BOLD if is_bold else FONT_DATA
            fill = FILL_TOTAL if is_bold else None
            styled_cell(ws3, r, 1, label, font, fill)
            
            for pi in range(len(all_periods)-1):
                v_old = get(all_data, label, all_periods[pi])
                v_new = get(all_data, label, all_periods[pi+1])
                if v_old and v_new and v_old != 0:
                    pct = (v_new - v_old) / abs(v_old)
                    cfont = FONT_GREEN if pct > 0.05 else (FONT_RED if pct < -0.05 else FONT_DATA)
                    styled_cell(ws3, r, 2+pi, pct, cfont if not is_bold else Font(name="Arial", size=10, bold=True, color=cfont.color.rgb if cfont.color else "333333"), fill, Alignment(horizontal="right"), PCT_FMT)
            r += 1
        
        ws3.column_dimensions["A"].width = 50
        for pi in range(len(all_periods)-1):
            ws3.column_dimensions[get_column_letter(2+pi)].width = 22
    
    # ============ SAYFA 4: GRAFİKLER ============
    ws4 = wb.create_sheet("Grafikler")
    
    chart_items = {
        "Bilanço Yapısı": ["TOPLAM DÖNEN VARLIKLAR", "TOPLAM DURAN VARLIKLAR", "TOPLAM KISA VADELİ YÜKÜMLÜLÜKLER", "TOPLAM UZUN VADELİ YÜKÜMLÜLÜKLER", "TOPLAM ÖZKAYNAKLAR"],
        "Nakit & Alacak & Borç": ["Nakit ve Nakit Benzerleri", "Ticari Alacaklar", "Ticari Borçlar"],
        "Borç vs Özkaynak": ["TOPLAM YÜKÜMLÜLÜKLER", "TOPLAM ÖZKAYNAKLAR"],
    }
    
    gr = 2
    for chart_name, items in chart_items.items():
        styled_cell(ws4, gr, 1, chart_name, FONT_SECTION)
        gr += 1
        styled_cell(ws4, gr, 1, "", FONT_DATA)
        for pi, p in enumerate(all_periods):
            styled_cell(ws4, gr, 2+pi, p, FONT_BOLD)
        gr += 1
        
        data_start = gr
        for item in items:
            if item in all_data:
                styled_cell(ws4, gr, 1, item, FONT_DATA)
                for pi, p in enumerate(all_periods):
                    val = get(all_data, item, p)
                    styled_cell(ws4, gr, 2+pi, val, FONT_DATA, None, None, NUM_FMT)
                gr += 1
        data_end = gr - 1
        
        if data_end >= data_start and len(all_periods) >= 2:
            chart = BarChart()
            chart.type = "col"
            chart.title = chart_name
            chart.y_axis.title = "bin TL"
            chart.style = 10
            chart.width = 26
            chart.height = 14
            
            cats = Reference(ws4, min_col=2, max_col=1+len(all_periods), min_row=data_start-1)
            for row_idx in range(data_start, data_end+1):
                vals = Reference(ws4, min_col=2, max_col=1+len(all_periods), min_row=row_idx)
                chart.add_data(vals, from_rows=True, titles_from_data=False)
                lbl = ws4.cell(row=row_idx, column=1).value or ""
                chart.series[-1].tx = SeriesLabel(v=lbl[:30])
            chart.set_categories(cats)
            ws4.add_chart(chart, f"A{gr+1}")
            gr += 18
        gr += 2
    
    # Oran trend grafikleri
    ratio_chart_items = [
        ("Cari Oran", lambda p: safe_div(get(all_data, K["donen"], p), get(all_data, K["kv_borc"], p))),
        ("Borç/Özkaynak", lambda p: safe_div(get(all_data, K["toplam_borc"], p), get(all_data, K["ozkaynak"], p))),
        ("ROE", lambda p: safe_div(get(all_data, K["net_kar"], p), get(all_data, K["ozkaynak"], p))),
    ]
    
    styled_cell(ws4, gr, 1, "Oran Trendleri", FONT_SECTION)
    gr += 1
    styled_cell(ws4, gr, 1, "", FONT_DATA)
    for pi, p in enumerate(all_periods):
        styled_cell(ws4, gr, 2+pi, p, FONT_BOLD)
    gr += 1
    
    ratio_start = gr
    for name, calc_fn in ratio_chart_items:
        styled_cell(ws4, gr, 1, name, FONT_DATA)
        for pi, p in enumerate(all_periods):
            styled_cell(ws4, gr, 2+pi, calc_fn(p), FONT_DATA, None, None, RATIO_FMT)
        gr += 1
    
    if len(all_periods) >= 2:
        lchart = LineChart()
        lchart.title = "Temel Oran Trendleri"
        lchart.style = 10
        lchart.width = 26
        lchart.height = 14
        
        cats = Reference(ws4, min_col=2, max_col=1+len(all_periods), min_row=ratio_start-1)
        for row_idx in range(ratio_start, gr):
            vals = Reference(ws4, min_col=2, max_col=1+len(all_periods), min_row=row_idx)
            lchart.add_data(vals, from_rows=True, titles_from_data=False)
            lbl = ws4.cell(row=row_idx, column=1).value or ""
            lchart.series[-1].tx = SeriesLabel(v=lbl)
        lchart.set_categories(cats)
        ws4.add_chart(lchart, f"A{gr+1}")
    
    ws4.column_dimensions["A"].width = 45
    for pi in range(len(all_periods)):
        ws4.column_dimensions[get_column_letter(2+pi)].width = 16
    
    # ============ SAYFA 5: YORUM ALANI ============
    ws5 = wb.create_sheet("Notlarım")
    styled_cell(ws5, 1, 1, "KENDİ ANALİZ NOTLARIN", FONT_TITLE)
    ws5.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
    
    notes_template = [
        ("", ""),
        ("SORU", "SENİN CEVABIN"),
        ("1. Şirket para kazanıyor mu? (Net Kâr)", ""),
        ("2. Kısa vadede borçlarını ödeyebilir mi? (Cari Oran)", ""),
        ("3. Nakit pozisyonu yeterli mi? (Nakit Oran)", ""),
        ("4. Borç yükü tehlikeli mi? (Borç/Özkaynak)", ""),
        ("5. Birikmiş zarar var mı? (Geçmiş Yıllar)", ""),
        ("6. Alacak tahsilatı sağlıklı mı? (Ticari Alacak trendi)", ""),
        ("7. Şerefiye riski var mı? (Şerefiye/Varlık oranı)", ""),
        ("", ""),
        ("GENEL DEĞERLENDİRME:", ""),
        ("Güçlü yönler:", ""),
        ("Zayıf yönler:", ""),
        ("Kırmızı bayraklar:", ""),
        ("Karar:", ""),
    ]
    
    for i, (q, a) in enumerate(notes_template):
        r = 3 + i
        if q == "SORU":
            styled_cell(ws5, r, 1, q, FONT_HEADER, FILL_HEADER, Alignment(horizontal="center"))
            styled_cell(ws5, r, 2, a, FONT_HEADER, FILL_HEADER, Alignment(horizontal="center"))
            ws5.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        elif q:
            styled_cell(ws5, r, 1, q, FONT_BOLD)
            styled_cell(ws5, r, 2, a, FONT_DATA)
            ws5.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    
    ws5.column_dimensions["A"].width = 55
    ws5.column_dimensions["B"].width = 25
    ws5.column_dimensions["C"].width = 25
    ws5.column_dimensions["D"].width = 25
    
    wb.save(output_path)
    print(f"\n✅ Analiz raporu oluşturuldu: {output_path}")
    print(f"   Dönemler: {', '.join(all_periods)}")
    print(f"   Sayfalar:")
    print(f"     1. Temiz Bilanço — okunaklı, karşılaştırmalı")
    print(f"     2. Oran Analizi — 11 temel oran + skor")
    print(f"     3. Değişim (%) — dönemler arası değişim")
    print(f"     4. Grafikler — bar + line chart")
    print(f"     5. Notlarım — elle analiz yazma alanı")

# ============================================================
# MAIN
# ============================================================
def main():
    if len(sys.argv) < 2:
        print("Kullanım: python3 kap_analiz.py dosya1.xls [dosya2.xls] ...")
        sys.exit(1)
    
    files = sys.argv[1:]
    print(f"📂 {len(files)} dosya okunuyor...\n")
    
    all_periods, all_data = merge_all(files)
    
    if not all_data:
        print("❌ Hiç veri okunamadı!")
        sys.exit(1)
    
    output = "ISMEN_temel_analiz.xlsx"
    create_report(all_periods, all_data, output)

if __name__ == "__main__":
    main()
