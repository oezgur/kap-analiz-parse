#!/usr/bin/env python3
"""
KAP Finansal Tablo Parser — ISMEN (veya herhangi bir BIST şirketi)
KAP'tan indirilen HTML-tabanlı .xls dosyalarını okur, temiz Excel'e dönüştürür.

Kullanım:
  python3 kap_parser.py dosya1.xls dosya2.xls dosya3.xls ...
  
Çıktı:
  ISMEN_analiz.xlsx — temiz, karşılaştırmalı bilanço + grafikler
"""

import sys
import os
import re
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.chart import BarChart, Reference, LineChart
from openpyxl.chart.series import SeriesLabel
from openpyxl.utils import get_column_letter

# ============================================================
# 1. KAP HTML-XLS PARSER
# ============================================================

def parse_kap_xls(filepath):
    """KAP HTML-XLS dosyasını parse eder. Bilanço/Gelir/Nakit akış otomatik algılar."""
    tables = pd.read_html(filepath, encoding="utf-8")
    
    # Meta bilgi
    meta = {}
    t0 = tables[0]
    for _, row in t0.iterrows():
        k, v = str(row.iloc[0]).strip(), str(row.iloc[1]).strip()
        if "Para" in k: meta["birim"] = v
        if "Nitelik" in k: meta["nitelik"] = v
    
    # Ana tablo (en büyük tablo)
    main = max(tables, key=lambda t: len(t))
    
    # Dönem bilgilerini al (ilk satır)
    periods = []
    header_row = main.iloc[0]
    for c in [3, 4, 5, 6, 7, 8, 9, 10]:
        if c < len(header_row) and pd.notna(header_row.iloc[c]):
            val = str(header_row.iloc[c]).strip()
            # "Cari Dönem  31.03.2025" → "31.03.2025"
            date_match = re.search(r'(\d{2}\.\d{2}\.\d{4})', val)
            if date_match:
                periods.append(date_match.group(1))
    
    if not periods:
        periods = ["Cari Dönem", "Önceki Dönem"]
    
    # Veri satırlarını çek
    data = []
    for i in range(1, len(main)):
        row = main.iloc[i]
        label = row.iloc[1] if pd.notna(row.iloc[1]) else row.iloc[0]
        if pd.isna(label):
            continue
        label = str(label).strip()
        
        # Sayısal değerleri olan satırları al
        values = []
        has_value = False
        for c in [3, 4, 5, 6, 7, 8, 9, 10]:
            if c < len(row) and pd.notna(row.iloc[c]):
                val = str(row.iloc[c]).strip()
                if val and val != "nan":
                    # Türk sayı formatı: 11.947.398 → 11947398
                    cleaned = val.replace(".", "").replace(",", ".")
                    try:
                        num = float(cleaned)
                        values.append(num)
                        has_value = True
                    except:
                        values.append(val)
                        has_value = True
                else:
                    values.append(None)
            else:
                values.append(None)
        
        if has_value:
            # Duplikat satırları atla (KAP her satırı 2 kez yazar)
            if data and data[-1]["label"] == label:
                continue
            
            # Dipnot numarasını al
            note = ""
            if pd.notna(row.iloc[2]):
                note = str(int(row.iloc[2])) if isinstance(row.iloc[2], float) else str(row.iloc[2])
            
            # Seviye belirle (TOPLAM, ARA TOPLAM = bold)
            is_total = any(kw in label.upper() for kw in ["TOPLAM", "ARA TOPLAM", "BRÜT", "FAALİYET KARI"])
            is_header = any(kw in label.upper() for kw in ["DÖNEN VARLIK", "DURAN VARLIK", 
                          "KISA VADELİ", "UZUN VADELİ", "ÖZKAYNAK", "VARLIKLAR", 
                          "ANA ORTAKLIĞA", "YÜKÜMLÜLÜK"])
            
            data.append({
                "label": label,
                "note": note,
                "values": values[:len(periods)],
                "is_total": is_total,
                "is_header": is_header and not has_value,
            })
    
    return {
        "meta": meta,
        "periods": periods,
        "data": data,
        "source": os.path.basename(filepath),
    }


def merge_periods(parsed_list):
    """Birden fazla dosyadan gelen dönemleri birleştirir."""
    all_periods = []
    period_data = {}  # period → {label: value}
    all_labels = []  # Sıralı etiketler
    label_props = {}  # label → {is_total, is_header, note}
    
    for parsed in parsed_list:
        for pi, period in enumerate(parsed["periods"]):
            if period not in all_periods:
                all_periods.append(period)
                period_data[period] = {}
            
            for item in parsed["data"]:
                label = item["label"]
                if label not in [l for l in all_labels]:
                    all_labels.append(label)
                if label not in label_props:
                    label_props[label] = {
                        "is_total": item["is_total"],
                        "is_header": item["is_header"],
                        "note": item["note"],
                    }
                if pi < len(item["values"]) and item["values"][pi] is not None:
                    period_data[period][label] = item["values"][pi]
    
    # Dönemleri kronolojik sırala
    def parse_date(d):
        try:
            parts = d.split(".")
            return (int(parts[2]), int(parts[1]), int(parts[0]))
        except:
            return (0, 0, 0)
    
    all_periods.sort(key=parse_date)
    
    return all_periods, all_labels, period_data, label_props


# ============================================================
# 2. EXCEL OLUŞTURUCU
# ============================================================

# Renkler
DARK_BLUE = "1B3A5C"
MED_BLUE = "2E75B6"
LIGHT_BLUE = "D5E8F0"
LIGHT_GRAY = "F2F2F2"
WHITE = "FFFFFF"
HEADER_FILL = PatternFill("solid", fgColor=DARK_BLUE)
TOTAL_FILL = PatternFill("solid", fgColor=LIGHT_BLUE)
ALT_FILL = PatternFill("solid", fgColor=LIGHT_GRAY)
HEADER_FONT = Font(name="Arial", size=10, bold=True, color=WHITE)
TOTAL_FONT = Font(name="Arial", size=10, bold=True, color="222222")
DATA_FONT = Font(name="Arial", size=10, color="333333")
THIN_BORDER = Border(
    left=Side(style="thin", color="CCCCCC"),
    right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"),
    bottom=Side(style="thin", color="CCCCCC"),
)
NUM_FMT = '#,##0'


def create_analysis_excel(all_periods, all_labels, period_data, label_props, output_path):
    wb = Workbook()
    
    # ---- SAYFA 1: TEMİZ VERİ ----
    ws = wb.active
    ws.title = "Bilanço"
    
    # Başlık
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=2 + len(all_periods))
    ws["A1"] = "İŞ YATIRIM MENKUL DEĞERLER A.Ş. — BİLANÇO (bin TL)"
    ws["A1"].font = Font(name="Arial", size=14, bold=True, color=DARK_BLUE)
    
    # Header satırı
    row = 3
    headers = ["Kalem", "Dipnot"] + all_periods
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=ci, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
    
    # Veri satırları
    for ri, label in enumerate(all_labels):
        r = row + 1 + ri
        props = label_props.get(label, {})
        is_total = props.get("is_total", False)
        note = props.get("note", "")
        
        # Label
        cell = ws.cell(row=r, column=1, value=label)
        cell.font = TOTAL_FONT if is_total else DATA_FONT
        cell.border = THIN_BORDER
        if is_total:
            cell.fill = TOTAL_FILL
        elif ri % 2 == 1:
            cell.fill = ALT_FILL
        
        # Dipnot
        cell = ws.cell(row=r, column=2, value=note if note else "")
        cell.font = DATA_FONT
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center")
        if is_total:
            cell.fill = TOTAL_FILL
        elif ri % 2 == 1:
            cell.fill = ALT_FILL
        
        # Dönem değerleri
        for pi, period in enumerate(all_periods):
            val = period_data.get(period, {}).get(label)
            cell = ws.cell(row=r, column=3 + pi)
            if val is not None:
                cell.value = val
                cell.number_format = NUM_FMT
            cell.font = TOTAL_FONT if is_total else DATA_FONT
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="right")
            if is_total:
                cell.fill = TOTAL_FILL
            elif ri % 2 == 1:
                cell.fill = ALT_FILL
    
    # Sütun genişlikleri
    ws.column_dimensions["A"].width = 55
    ws.column_dimensions["B"].width = 8
    for pi in range(len(all_periods)):
        ws.column_dimensions[get_column_letter(3 + pi)].width = 18
    
    # Satırları dondur
    ws.freeze_panes = "C4"
    
    # ---- SAYFA 2: DEĞİŞİM ANALİZİ (dönemler arası % değişim) ----
    if len(all_periods) >= 2:
        ws2 = wb.create_sheet("Değişim Analizi (%)")
        
        ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=1 + len(all_periods))
        ws2["A1"] = "DÖNEMLER ARASI DEĞİŞİM ANALİZİ (%)"
        ws2["A1"].font = Font(name="Arial", size=14, bold=True, color=DARK_BLUE)
        
        # Header
        r2 = 3
        change_headers = ["Kalem"] + [f"{all_periods[i]}→{all_periods[i+1]}" for i in range(len(all_periods)-1)]
        for ci, h in enumerate(change_headers, 1):
            cell = ws2.cell(row=r2, column=ci, value=h)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = THIN_BORDER
        
        GREEN_FONT = Font(name="Arial", size=10, color="27AE60")
        RED_FONT = Font(name="Arial", size=10, color="E74C3C")
        
        for ri, label in enumerate(all_labels):
            r = r2 + 1 + ri
            props = label_props.get(label, {})
            is_total = props.get("is_total", False)
            
            cell = ws2.cell(row=r, column=1, value=label)
            cell.font = TOTAL_FONT if is_total else DATA_FONT
            cell.border = THIN_BORDER
            if is_total:
                cell.fill = TOTAL_FILL
            
            for pi in range(len(all_periods) - 1):
                p_old = all_periods[pi]
                p_new = all_periods[pi + 1]
                v_old = period_data.get(p_old, {}).get(label)
                v_new = period_data.get(p_new, {}).get(label)
                
                cell = ws2.cell(row=r, column=2 + pi)
                cell.border = THIN_BORDER
                cell.alignment = Alignment(horizontal="right")
                if is_total:
                    cell.fill = TOTAL_FILL
                
                if v_old and v_new and isinstance(v_old, (int, float)) and isinstance(v_new, (int, float)):
                    if v_old != 0:
                        pct = (v_new - v_old) / abs(v_old)
                        cell.value = pct
                        cell.number_format = '0.0%'
                        if pct > 0:
                            cell.font = GREEN_FONT if not is_total else Font(name="Arial", size=10, bold=True, color="27AE60")
                        elif pct < 0:
                            cell.font = RED_FONT if not is_total else Font(name="Arial", size=10, bold=True, color="E74C3C")
        
        ws2.column_dimensions["A"].width = 55
        for pi in range(len(all_periods) - 1):
            ws2.column_dimensions[get_column_letter(2 + pi)].width = 22
        ws2.freeze_panes = "B4"
    
    # ---- SAYFA 3: GRAFİKLER ----
    ws3 = wb.create_sheet("Grafikler")
    
    # Grafik için kritik kalemleri bul
    key_items = [
        "Nakit ve Nakit Benzerleri",
        "TOPLAM DÖNEN VARLIKLAR",
        "TOPLAM DURAN VARLIKLAR",
        "TOPLAM VARLIKLAR",
        "TOPLAM KISA VADELİ YÜKÜMLÜLÜKLER",
        "TOPLAM UZUN VADELİ YÜKÜMLÜLÜKLER",
        "TOPLAM YÜKÜMLÜLÜKLER",
        "TOPLAM ÖZKAYNAKLAR",
        "TOPLAM KAYNAKLAR",
        "Ticari Alacaklar",
        "Ticari Borçlar",
        "Net Dönem Karı veya Zararı",
    ]
    
    # Grafik verilerini yaz
    gr = 2
    ws3.cell(row=1, column=1, value="Grafik Verileri").font = Font(name="Arial", size=12, bold=True, color=DARK_BLUE)
    
    ws3.cell(row=gr, column=1, value="Kalem").font = Font(bold=True)
    for pi, p in enumerate(all_periods):
        ws3.cell(row=gr, column=2+pi, value=p).font = Font(bold=True)
    
    found_items = []
    for ki, key in enumerate(key_items):
        for label in all_labels:
            if label == key:
                r = gr + 1 + len(found_items)
                ws3.cell(row=r, column=1, value=label)
                for pi, period in enumerate(all_periods):
                    val = period_data.get(period, {}).get(label)
                    if val is not None:
                        ws3.cell(row=r, column=2+pi, value=val)
                        ws3.cell(row=r, column=2+pi).number_format = NUM_FMT
                found_items.append(key)
                break
    
    ws3.column_dimensions["A"].width = 45
    
    if found_items and len(all_periods) >= 2:
        # Grafik 1: Varlık-Yükümlülük-Özkaynak karşılaştırması
        chart1_items = ["TOPLAM VARLIKLAR", "TOPLAM YÜKÜMLÜLÜKLER", "TOPLAM ÖZKAYNAKLAR"]
        chart1_rows = []
        for item in chart1_items:
            if item in found_items:
                chart1_rows.append(gr + 1 + found_items.index(item))
        
        if chart1_rows:
            chart1 = BarChart()
            chart1.type = "col"
            chart1.title = "Varlık — Yükümlülük — Özkaynak"
            chart1.y_axis.title = "bin TL"
            chart1.style = 10
            chart1.width = 24
            chart1.height = 14
            
            cats = Reference(ws3, min_col=2, max_col=1+len(all_periods), min_row=gr)
            for row_idx in chart1_rows:
                vals = Reference(ws3, min_col=2, max_col=1+len(all_periods), min_row=row_idx)
                chart1.add_data(vals, from_rows=True, titles_from_data=False)
                chart1.series[-1].tx = SeriesLabel(v=ws3.cell(row=row_idx, column=1).value)
            chart1.set_categories(cats)
            
            ws3.add_chart(chart1, f"A{gr + len(found_items) + 3}")
        
        # Grafik 2: Dönen vs Duran Varlıklar
        chart2_items = ["TOPLAM DÖNEN VARLIKLAR", "TOPLAM DURAN VARLIKLAR"]
        chart2_rows = []
        for item in chart2_items:
            if item in found_items:
                chart2_rows.append(gr + 1 + found_items.index(item))
        
        if chart2_rows:
            chart2 = BarChart()
            chart2.type = "col"
            chart2.title = "Dönen vs Duran Varlıklar"
            chart2.y_axis.title = "bin TL"
            chart2.style = 10
            chart2.width = 24
            chart2.height = 14
            
            cats = Reference(ws3, min_col=2, max_col=1+len(all_periods), min_row=gr)
            for row_idx in chart2_rows:
                vals = Reference(ws3, min_col=2, max_col=1+len(all_periods), min_row=row_idx)
                chart2.add_data(vals, from_rows=True, titles_from_data=False)
                chart2.series[-1].tx = SeriesLabel(v=ws3.cell(row=row_idx, column=1).value)
            chart2.set_categories(cats)
            
            ws3.add_chart(chart2, f"A{gr + len(found_items) + 20}")
        
        # Grafik 3: Nakit pozisyonu
        nakit_items = ["Nakit ve Nakit Benzerleri"]
        nakit_rows = []
        for item in nakit_items:
            if item in found_items:
                nakit_rows.append(gr + 1 + found_items.index(item))
        
        if nakit_rows:
            chart3 = LineChart()
            chart3.title = "Nakit Pozisyonu Trendi"
            chart3.y_axis.title = "bin TL"
            chart3.style = 10
            chart3.width = 24
            chart3.height = 14
            
            cats = Reference(ws3, min_col=2, max_col=1+len(all_periods), min_row=gr)
            for row_idx in nakit_rows:
                vals = Reference(ws3, min_col=2, max_col=1+len(all_periods), min_row=row_idx)
                chart3.add_data(vals, from_rows=True, titles_from_data=False)
                chart3.series[-1].tx = SeriesLabel(v=ws3.cell(row=row_idx, column=1).value)
            chart3.set_categories(cats)
            
            ws3.add_chart(chart3, f"A{gr + len(found_items) + 37}")
    
    wb.save(output_path)
    print(f"\n✅ Dosya oluşturuldu: {output_path}")
    print(f"   Dönemler: {', '.join(all_periods)}")
    print(f"   Toplam kalem: {len(all_labels)}")
    print(f"   Sayfalar: Bilanço | Değişim Analizi (%) | Grafikler")


# ============================================================
# 3. ANA FONKSİYON
# ============================================================

def main():
    if len(sys.argv) < 2:
        print("Kullanım: python3 kap_parser.py dosya1.xls [dosya2.xls] [dosya3.xls] ...")
        print("Örnek:    python3 kap_parser.py ISMEN_2022.xls ISMEN_2023.xls ISMEN_2024.xls ISMEN_2025Q1.xls")
        sys.exit(1)
    
    files = sys.argv[1:]
    print(f"📂 {len(files)} dosya okunuyor...\n")
    
    parsed_list = []
    for f in files:
        print(f"  Parsing: {f}")
        try:
            result = parse_kap_xls(f)
            parsed_list.append(result)
            print(f"    → Dönemler: {result['periods']}, Kalem sayısı: {len(result['data'])}")
        except Exception as e:
            print(f"    ❌ HATA: {e}")
    
    if not parsed_list:
        print("Hiç dosya okunamadı!")
        sys.exit(1)
    
    all_periods, all_labels, period_data, label_props = merge_periods(parsed_list)
    
    output = "ISMEN_analiz.xlsx"
    create_analysis_excel(all_periods, all_labels, period_data, label_props, output)


if __name__ == "__main__":
    main()
