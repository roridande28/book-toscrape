import re
import time
import requests
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference  # Library untuk menggambar grafik

books_data = []

# 1. PROSES SCRAPING MULTI-PAGE
for page in range(1, 51):
    print(f"Sedang mengambil data dari halaman {page}...")
    url = f"https://books.toscrape.com/catalogue/page-{page}.html"
    
    response = requests.get(url)
    response.encoding = 'utf-8'
    
    if response.status_code == 200:
        html_content = response.text
        
        pagination_match = re.search(r'<li class="current">\s*(.*?)\s*</li>', html_content, re.DOTALL)
        status_halaman = pagination_match.group(1) if pagination_match else f"Page {page} of 50"
        
        articles = re.findall(r'<article class="product_pod">.*?</article>', html_content, re.DOTALL)
        
        for article in articles:
            title_match = re.search(r'<h3><a href="[^"]+" title="([^"]+)">', article)
            title = title_match.group(1) if title_match else "Unknown Title"
            
            price_match = re.search(r'<p class="price_color">£([^<]+)</p>', article)
            price_clean = float(price_match.group(1)) if price_match else 0.0
            
            avail_match = re.search(r'<p class="instock availability">\s*(.*?)\s*</p>', article, re.DOTALL)
            availability = "In Stock" if avail_match and "In stock" in avail_match.group(1) else "Out of Stock"
            
            # Mengubah rating teks (One, Two, dll) langsung menjadi angka (1, 2, dll) saat scraping
            rating_match = re.search(r'<p class="star-rating ([^"]+)">', article)
            rating_text = rating_match.group(1) if rating_match else "None"
            
            rating_map = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
            rating_num = rating_map.get(rating_text, 0)

            books_data.append({
                "Status Halaman": status_halaman,
                "Judul Buku": title,
                "Harga (£)": price_clean,
                "Rating (Angka)": rating_num,
                "Ketersediaan": availability
            })
        time.sleep(1)
    else:
        print(f"Gagal memuat halaman {page}.")
        break

# 2. PEMBUATAN WORKBOOK EXCEL
df = pd.DataFrame(books_data)
wb = openpyxl.Workbook()

# --- SHEET 1: DATA UTAMA ---
ws_data = wb.active
ws_data.title = "Katalog Buku"
ws_data.views.sheetView[0].showGridLines = True

headers = list(df.columns)
ws_data.append(headers)
for index, row in df.iterrows():
    ws_data.append(list(row))

# Gaya Desain Sheet Data
header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
header_fill = PatternFill(start_color="1F385C", end_color="1F385C", fill_type="solid")
thin_border = Border(left=Side(style='thin', color='D3D3D3'), right=Side(style='thin', color='D3D3D3'),
                     top=Side(style='thin', color='D3D3D3'), bottom=Side(style='thin', color='D3D3D3'))
zebra_fill = PatternFill(start_color="F7F9FB", end_color="F7F9FB", fill_type="solid")

for row_num in range(2, ws_data.max_row + 1):
    is_even = (row_num % 2 == 0)
    for col_num in range(1, ws_data.max_column + 1):
        cell = ws_data.cell(row=row_num, column=col_num)
        cell.font = Font(name="Segoe UI", size=10)
        cell.border = thin_border
        if is_even: cell.fill = zebra_fill
        
        if col_num in [1, 4, 5]: cell.alignment = Alignment(horizontal="center")
        elif col_num == 2: cell.alignment = Alignment(horizontal="left")
        elif col_num == 3:
            cell.number_format = '"£"#,##0.00'
            cell.alignment = Alignment(horizontal="right")

for col in ws_data.columns:
    max_len = max(len(str(cell.value or "")) for cell in col)
    col_letter = get_column_letter(col[0].column)
    ws_data.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 50)


# --- SHEET 2: SHEET VISUALISASI / DASHBOARD ---
ws_dash = wb.create_sheet(title="Dashboard Analisis")
ws_dash.views.sheetView[0].showGridLines = True

# Judul Dashboard
ws_dash["B2"] = "Ringkasan Analisis Rating Buku"
ws_dash["B2"].font = Font(name="Segoe UI", size=14, bold=True, color="1F385C")

# Header Tabel Ringkasan
ws_dash["B4"] = "Bintang Rating"
ws_dash["C4"] = "Jumlah Buku"
ws_dash["B4"].font = header_font; ws_dash["B4"].fill = header_fill; ws_dash["B4"].alignment = Alignment(horizontal="center")
ws_dash["C4"].font = header_font; ws_dash["C4"].fill = header_fill; ws_dash["C4"].alignment = Alignment(horizontal="center")

# Membuat rumus COUNTIF otomatis untuk menghitung distribusi rating (Bintang 1 sampai 5)
for i in range(1, 6):
    row_num = i + 4
    ws_dash.cell(row=row_num, column=2, value=f"⭐ {i}").alignment = Alignment(horizontal="center")
    # Menanamkan rumus COUNTIF Excel secara dinamis merujuk ke Sheet Katalog Buku
    ws_dash.cell(row=row_num, column=3, value=f"=COUNTIF('Katalog Buku'!D$2:D$100, {i})").alignment = Alignment(horizontal="right")
    ws_dash.cell(row=row_num, column=2).border = thin_border; ws_dash.cell(row=row_num, column=2).font = Font(name="Segoe UI", size=10)
    ws_dash.cell(row=row_num, column=3).border = thin_border; ws_dash.cell(row=row_num, column=3).font = Font(name="Segoe UI", size=10)

# 3. PROSES PEMBUATAN GRAFIK BATANG (BAR CHART)
chart = BarChart()
chart.type = "col"        # Tipe grafik batang vertikal (column chart)
chart.style = 10          # Gaya desain bersih bawaan Excel
chart.title = "Distribusi Hasil Rating Buku"
chart.y_axis.title = "Total Buku yang Ditemukan"
chart.x_axis.title = "Tingkat Rating"

# Mengambil referensi data angka dan kategori label dari tabel ringkasan
data_ref = Reference(ws_dash, min_col=3, min_row=4, max_row=9)
cats_ref = Reference(ws_dash, min_col=2, min_row=5, max_row=9)

chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats_ref)
chart.legend = None       # Menyembunyikan legenda karena data hanya tunggal

# Menempelkan grafik di sel E4 agar rapi di sebelah tabel ringkasan
ws_dash.add_chart(chart, "E4")

ws_dash.column_dimensions['B'].width = 18
ws_dash.column_dimensions['C'].width = 15

# SIMPAN FILE
output_name = "Hasil_Scraping_Dengan_Grafik.xlsx"
wb.save(output_name)
print(f"Sukses besar, King! Berkas visualisasi '{output_name}' berhasil dibuat di Desktop Anda!")