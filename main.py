import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
import re
from collections import Counter

# Đọc file Excel
df = pd.read_excel("input.xlsx")

# Chuẩn hóa tên cột
df.columns = df.columns.str.strip().str.lower()

# Tạo file Word
doc = Document()
doc.add_heading("Danh sách đăng ký đồng phục", level=1)

# Tạo bảng chi tiết
table = doc.add_table(rows=1, cols=10)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.style = "Table Grid"

headers = ["TT", "Họ và tên sinh viên", "SIZE áo", "Loại vải", "Số lượng áo", 
           "SIZE quần", "Số lượng quần", "Thành tiền", "Ký nộp tiền", "Ký nhận đồ"]
hdr_cells = table.rows[0].cells
for i, h in enumerate(headers):
    hdr_cells[i].text = h

# Giá tiền
giaAo2Chieu = 65000
giaAo4Chieu = 75000
giaQuan = 75000

# Biến thống kê
tongAo2 = 0
tongAo4 = 0
tongQuan = 0
sizeAo2Counter = Counter()
sizeAo4Counter = Counter()
sizeQuanCounter = Counter()

stt = 1
for _, row in df.iterrows():
    hoTen = row.get("họ tên") or row.get("họ và tên") or row.get("ten")
    vai2 = row.get("vải 2 chiều")
    vai4 = row.get("vải 4 chiều")
    sizeAo2 = row.get("size áo 2 chiều")
    sizeAo4 = row.get("size áo 4 chiều")
    sizeQuan = row.get("size quần")
    soLuong = row.get("số lượng")

    # Ghép size áo hiển thị
    sizeAo = ""
    if pd.notna(sizeAo2) and sizeAo2 != "KHÔNG":
        sizeAo += str(sizeAo2)
    if pd.notna(sizeAo4) and sizeAo4 != "KHÔNG":
        sizeAo += ("/" if sizeAo else "") + str(sizeAo4)

    # Loại vải
    loaiVai = []
    if vai2 == "✓" or str(vai2).upper() == "TRUE":
        loaiVai.append("2 chiều")
    if vai4 == "✓" or str(vai4).upper() == "TRUE":
        loaiVai.append("4 chiều")
    loaiVaiStr = "/".join(loaiVai) if loaiVai else "-"

    # Lấy số lượng
    soAo = 0
    soQuan = 0
    matchAo = re.search(r"(\d+)\s*áo", str(soLuong))
    if matchAo:
        soAo = int(matchAo.group(1))
    matchQuan = re.search(r"(\d+)\s*quần", str(soLuong))
    if matchQuan:
        soQuan = int(matchQuan.group(1))

    # Thống kê
    if vai2 == "✓" or str(vai2).upper() == "TRUE":
        tongAo2 += soAo
        if pd.notna(sizeAo2) and sizeAo2 != "KHÔNG":
            sizeAo2Counter[sizeAo2] += soAo
    if vai4 == "✓" or str(vai4).upper() == "TRUE":
        tongAo4 += soAo
        if pd.notna(sizeAo4) and sizeAo4 != "KHÔNG":
            sizeAo4Counter[sizeAo4] += soAo
    tongQuan += soQuan
    if pd.notna(sizeQuan) and sizeQuan != "KHÔNG":
        sizeQuanCounter[sizeQuan] += soQuan

    # Tính tiền
    tienAo = 0
    if vai2 == "✓" or str(vai2).upper() == "TRUE":
        tienAo += soAo * giaAo2Chieu
    if vai4 == "✓" or str(vai4).upper() == "TRUE":
        tienAo += soAo * giaAo4Chieu
    tienQuan = soQuan * giaQuan
    thanhTien = tienAo + tienQuan

    # Thêm dòng
    row_cells = table.add_row().cells
    row_cells[0].text = str(stt)
    row_cells[1].text = str(hoTen)
    row_cells[2].text = sizeAo
    row_cells[3].text = loaiVaiStr
    row_cells[4].text = str(soAo)
    row_cells[5].text = str(sizeQuan)
    row_cells[6].text = str(soQuan)
    row_cells[7].text = f"{thanhTien:,}"
    row_cells[8].text = ""
    row_cells[9].text = ""

    stt += 1

# --- Thêm thống kê ---
doc.add_paragraph("\n")
doc.add_heading("Thống kê tổng hợp", level=2)

doc.add_paragraph(f"Tổng áo vải 2 chiều: {tongAo2}")
for size, count in sizeAo2Counter.items():
    doc.add_paragraph(f"  - Size {size} (2 chiều): {count} cái")

doc.add_paragraph(f"\nTổng áo vải 4 chiều: {tongAo4}")
for size, count in sizeAo4Counter.items():
    doc.add_paragraph(f"  - Size {size} (4 chiều): {count} cái")

doc.add_paragraph(f"\nTổng quần: {tongQuan}")
for size, count in sizeQuanCounter.items():
    doc.add_paragraph(f"  - Size {size}: {count} cái")

# Lưu file Word
doc.save("output.docx")
