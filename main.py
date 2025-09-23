import pandas as pd
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.table import WD_TABLE_ALIGNMENT
import re

# ====== ĐỌC FILE EXCEL ======
df = pd.read_excel("input.xlsx")

# Chuẩn hóa tên cột
df.columns = df.columns.str.strip().str.lower()
df = df.dropna(how="all")
df = df.dropna(subset=["họ tên"]) if "họ tên" in df.columns else df.dropna(subset=["họ và tên"])

# ====== TẠO FILE WORD ======
doc = Document()
doc.add_heading("Danh sách đăng ký đồng phục", level=1)

# Tạo bảng chính
table = doc.add_table(rows=1, cols=10)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.style = "Table Grid"

# Header
hdr_cells = table.rows[0].cells
headers = ["TT", "Họ và tên sinh viên", "Loại vải", "SIZE áo", "Số lượng áo",
           "SIZE quần", "Số lượng quần", "Thành tiền", "Ký nộp tiền", "Ký nhận đồ"]

for i, h in enumerate(headers):
    hdr_cells[i].text = h

# Giá tiền
giaAo2Chieu = 65000
giaAo4Chieu = 75000
giaQuan = 75000

# Thống kê
tongAo2 = 0
tongAo4 = 0
tongQuan = 0
thongKeSize = {}

# ====== ĐIỀN DỮ LIỆU ======
stt = 1
for _, row in df.iterrows():
    hoTen = row.get("họ tên") or row.get("họ và tên") or row.get("ten")
    if pd.isna(hoTen) or str(hoTen).strip() == "":
        continue

    vai2 = row.get("vải 2 chiều")
    vai4 = row.get("vải 4 chiều")
    sizeAo2 = row.get("size áo 2 chiều")
    sizeAo4 = row.get("size áo 4 chiều")
    sizeQuan = row.get("size quần")
    soLuong = row.get("số lượng")

    # Ghép size áo + loại vải
    sizeAo = ""
    loaiVai = ""
    if pd.notna(sizeAo2) and sizeAo2 != "KHÔNG":
        sizeAo += str(sizeAo2)
        loaiVai += "2 chiều "
    if pd.notna(sizeAo4) and sizeAo4 != "KHÔNG":
        sizeAo += ("/" if sizeAo else "") + str(sizeAo4)
        loaiVai += "4 chiều"

    # Lấy số lượng
    soAo = 0
    soQuan = 0
    matchAo = re.search(r"(\d+)\s*áo", str(soLuong))
    if matchAo:
        soAo = int(matchAo.group(1))
    matchQuan = re.search(r"(\d+)\s*quần", str(soLuong))
    if matchQuan:
        soQuan = int(matchQuan.group(1))

    # Tính tiền
    tienAo = 0
    if vai2 == "✓" or str(vai2).upper() == "TRUE":
        tienAo += soAo * giaAo2Chieu
        tongAo2 += soAo
        if pd.notna(sizeAo2) and sizeAo2 != "KHÔNG":
            thongKeSize[("áo 2 chiều", sizeAo2)] = thongKeSize.get(("áo 2 chiều", sizeAo2), 0) + soAo
    if vai4 == "✓" or str(vai4).upper() == "TRUE":
        tienAo += soAo * giaAo4Chieu
        tongAo4 += soAo
        if pd.notna(sizeAo4) and sizeAo4 != "KHÔNG":
            thongKeSize[("áo 4 chiều", sizeAo4)] = thongKeSize.get(("áo 4 chiều", sizeAo4), 0) + soAo

    tienQuan = soQuan * giaQuan
    thanhTien = tienAo + tienQuan
    tongQuan += soQuan
    if pd.notna(sizeQuan) and sizeQuan != "KHÔNG":
        thongKeSize[("quần", sizeQuan)] = thongKeSize.get(("quần", sizeQuan), 0) + soQuan

    # ====== Thêm dòng vào bảng ======
    row_cells = table.add_row().cells
    row_cells[0].text = str(stt)
    row_cells[1].text = str(hoTen)
    row_cells[2].text = loaiVai.strip()
    row_cells[3].text = sizeAo
    row_cells[4].text = str(soAo)
    row_cells[5].text = str(sizeQuan)
    row_cells[6].text = str(soQuan)
    row_cells[7].text = f"{thanhTien:,}"
    row_cells[8].text = ""
    row_cells[9].text = ""

    # ====== Kiểm tra điều kiện sai và highlight ======
    run_error = None

    # Trường hợp có số lượng áo > 0 nhưng sizeAo rỗng
    if soAo > 0 and sizeAo.strip() == "":
        run_error = row_cells[3].paragraphs[0].add_run(" (Thiếu size áo)")
    # Trường hợp có số lượng quần > 0 nhưng sizeQuan rỗng/NaN
    if soQuan > 0 and (pd.isna(sizeQuan) or str(sizeQuan).strip() == "" or sizeQuan == "KHÔNG"):
        run_error = row_cells[5].paragraphs[0].add_run(" (Thiếu size quần)")
    # Trường hợp không ghi áo mà lại có size áo
    if soAo == 0 and sizeAo.strip() != "":
        run_error = row_cells[4].paragraphs[0].add_run(" (Dư size áo)")
    # Trường hợp không ghi quần mà lại có size quần
    if soQuan == 0 and (pd.notna(sizeQuan) and str(sizeQuan).strip() != "" and sizeQuan != "KHÔNG"):
        run_error = row_cells[6].paragraphs[0].add_run(" (Dư size quần)")

    if run_error:
        run_error.bold = True
        run_error.font.color.rgb = RGBColor(255, 0, 0)

    stt += 1

# ====== BẢNG TỔNG HỢP ======
doc.add_paragraph("\n")
doc.add_heading("Thống kê tổng hợp", level=2)

doc.add_paragraph(f"Tổng áo 2 chiều: {tongAo2}")
doc.add_paragraph(f"Tổng áo 4 chiều: {tongAo4}")
doc.add_paragraph(f"Tổng quần: {tongQuan}")

doc.add_paragraph("\nThống kê theo size:")
table2 = doc.add_table(rows=1, cols=3)
table2.style = "Table Grid"
hdr = table2.rows[0].cells
hdr[0].text = "Loại"
hdr[1].text = "Size"
hdr[2].text = "Số lượng"

for (loai, size), sl in thongKeSize.items():
    row = table2.add_row().cells
    row[0].text = loai
    row[1].text = str(size)
    row[2].text = str(sl)

# ====== LƯU FILE ======
doc.save("output.docx")
print("✅ Xuất file thành công: output.docx")
