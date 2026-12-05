"""Tạo file Excel MẪU để cập nhật dữ liệu Tra cứu Part (P → D, số lượng, điểm hàn).

Cách dùng:
    python tao_mau_excel.py                 -> tạo Mau_DuLieu_Part.xlsx
    (điền dữ liệu) rồi:
    python excel_to_parts.py Mau_DuLieu_Part.xlsx parts.json

Tên cột dùng đúng tên mà excel_to_parts.py đọc được.
"""
import sys

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1] if len(sys.argv) > 1 else "Mau_DuLieu_Part.xlsx"

FONT = "Arial"
NAVY = "1E3A8A"
TEAL = "0F766E"
GRID = Side(style="thin", color="D9DEE7")

# (tên cột, độ rộng, bắt buộc?, ghi chú hiện khi rê chuột)
COLS = [
    ("PartMe", 20, True, "Mã Part mẹ P (bắt buộc). Các dòng cùng PartMe được gộp làm 1 Part."),
    ("Model", 12, True, "Dòng xe / model. Model mới tự hiện thành chip lọc trong app."),
    ("PartCon", 22, False, "Mã Part con D (vd D1, D2 hoặc mã đầy đủ). Mỗi mã con 1 dòng. Để trống nếu P không có mã con."),
    ("SoLuong", 9, False, "Số lượng mã con D cần để hàn ra P. Để trống = 1."),
    ("SoDiemHan", 11, False, "Tổng số điểm hàn spot của P. Chỉ cần điền ở 1 dòng của P."),
    ("LoiQuaKhu", 11, False, "P có lỗi quá khứ? Chọn Có / Không."),
    ("AnhLoi", 28, False, "Link ảnh lỗi quá khứ (nhiều link ngăn bằng dấu ;)."),
    ("Anh", 28, False, "Link ảnh của Part mẹ P."),
    ("AnhMaCon", 28, False, "Link ảnh của mã con D trên cùng dòng."),
    ("MaConBaoMat", 13, False, "Mã con D này bảo mật (chỉ QA/Quản trị xem ảnh)? Chọn Có / Không."),
    ("MaChuan", 18, False, "Mã chuẩn để nối với kế hoạch điều độ (nếu khác PartMe)."),
    ("KyHieuMaCon", 13, False, "Ký hiệu hiển thị trên badge mã con (mặc định 'D'). Có thể đổi thành D_8, E, V… cho dòng mã con này."),
    ("MucCon", 24, False, "Tên mục hồ sơ / tài liệu con (vd '43.5. Khác', '43.2. Hướng dẫn thao tác'). Có PartCon → mục nằm dưới mã con đó; để trống PartCon → mục nằm thẳng dưới P."),
    ("MucBaoMat", 12, False, "Mục hồ sơ này bảo mật (chỉ vai trò đủ quyền xem ảnh)? Chọn Có / Không."),
    ("VaiTro", 16, False, "Vai trò được xem mục bảo mật, ngăn bằng ';' (vd 'qa;admin'). Để trống = mặc định qa/admin."),
    ("AnhMuc", 28, False, "Link ảnh/tài liệu của mục hồ sơ con (MucCon)."),
    ("MaConCha", 22, False, "Mã con CHA (cấu trúc 3 cấp): khi mã con ở cột PartCon lại là chi tiết con của một mã con khác, điền mã con cha ở đây. Để trống nếu mã con nằm thẳng dưới P."),
    ("ChiTietCum", 11, False, "P này thực ra là CHI TIẾT/CỤM CON (hàn ghép vào part lớn hơn)? Chọn Có → app hiện badge 'D' thay vì 'P'. Mặc định Không. (Điền ở 1 dòng của P; file CCB tự đặt Có.)"),
]

# Dòng ví dụ: đúng định dạng, có thể xóa đi khi nhập dữ liệu thật
# (… = PartMe, Model, PartCon, SoLuong, SoDiemHan, LoiQuaKhu, AnhLoi, Anh, AnhMaCon, MaConBaoMat, MaChuan, KyHieuMaCon, MucCon, MucBaoMat, VaiTro, AnhMuc, MaConCha, ChiTietCum)
EXAMPLE = [
    ["BIW32025220AA", "Limo7", "D1", 1, 12, "Có", "", "", "", "Không", "", "D", "", "", "", "", "", "Không"],
    ["BIW32025220AA", "Limo7", "D2", 2, None, None, None, None, None, "Có", None, "D_8", None, None, None, None, None, None],
    ["CHS46403004AA", "EBUS12M", "CHS46403004AA-01", 1, 8, "Không", "", "", "", "Không", "", "D", "", "", "", "", "", "Không"],
    ["CHS46403004AA", "EBUS12M", "CHS46403004AA-02", 2, None, None, None, None, None, "Không", None, "D", None, None, None, None, None, None],
    # Mã con cấp 3: '01-sub' là chi tiết con của mã con 'CHS46403004AA-01' (điền MaConCha)
    ["CHS46403004AA", "EBUS12M", "CHS46403004AA-01-sub", 1, None, None, None, None, None, "Không", None, "D", None, None, None, None, "CHS46403004AA-01", None],
    # Mục hồ sơ nằm THẲNG dưới P (để trống PartCon) — vd '43.5. Khác'
    ["CHS46403004AA", "EBUS12M", None, None, None, None, None, None, None, None, None, None, "43.5. Khác", "Không", "", "", None, None],
    # Ví dụ chi tiết hàn ghép cụm: P thực ra là part D → ChiTietCum = Có
    ["BIN37032120AB", "VF5 CCB RHD", "BIN37032121AB", 1, None, None, None, None, None, "Không", None, "D", None, None, None, None, None, "Có"],
]
DATA_ROWS = 500  # số dòng kẻ sẵn để nhập

def build_workbook(out, rows, as_example=True):
    """Dựng Mau_DuLieu_Part.xlsx với tiêu đề + validation + sheet hướng dẫn.
    - rows: danh sách dòng dữ liệu (mỗi dòng là list theo đúng thứ tự COLS).
    - as_example=True: tô nền xám các dòng mẫu (để người dùng xóa). False: dữ liệu thật.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "DuLieuPart"  # excel_to_parts.py đọc sheet ĐẦU TIÊN

    hdr_req = PatternFill("solid", fgColor=NAVY)
    hdr_opt = PatternFill("solid", fgColor="475569")
    ex_fill = PatternFill("solid", fgColor="F1F5F9")

    for i, (name, width, req, note) in enumerate(COLS, start=1):
        c = ws.cell(row=1, column=i, value=name)
        c.font = Font(name=FONT, bold=True, color="FFFFFF", size=11)
        c.fill = hdr_req if req else hdr_opt
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = Border(left=GRID, right=GRID, top=GRID, bottom=GRID)
        c.comment = Comment(note, "Hàn Spot")
        ws.column_dimensions[c.column_letter].width = width
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"

    n_rows = max(DATA_ROWS, len(rows) + 50)  # kẻ sẵn dư dòng để thêm mới
    for r in range(2, n_rows + 2):
        for i in range(1, len(COLS) + 1):
            cell = ws.cell(row=r, column=i)
            cell.font = Font(name=FONT, size=10, color=TEAL if i == 3 else "0F172A", bold=(i in (1, 3)))
            cell.border = Border(left=GRID, right=GRID, top=GRID, bottom=GRID)
            if COLS[i - 1][0] in ("SoLuong", "SoDiemHan", "LoiQuaKhu", "MaConBaoMat", "KyHieuMaCon", "MucBaoMat", "ChiTietCum"):
                cell.alignment = Alignment(horizontal="center")

    for r, row in enumerate(rows, start=2):
        for i, v in enumerate(row, start=1):
            cell = ws.cell(row=r, column=i, value=v if v != "" else None)
            if as_example:
                cell.fill = ex_fill

    # Danh sách chọn Có/Không + kiểm tra số nguyên
    yn = DataValidation(type="list", formula1='"Có,Không"', allow_blank=True)
    yn.error, yn.errorTitle = "Chỉ chọn Có hoặc Không", "Sai giá trị"
    num = DataValidation(type="whole", operator="between", formula1="0", formula2="100000", allow_blank=True)
    num.error, num.errorTitle = "Nhập số nguyên ≥ 0", "Sai giá trị"
    ws.add_data_validation(yn)
    ws.add_data_validation(num)
    last = n_rows + 1
    yn.add(f"F2:F{last}")
    yn.add(f"J2:J{last}")
    yn.add(f"N2:N{last}")   # MucBaoMat (Có/Không)
    yn.add(f"R2:R{last}")   # ChiTietCum (Có/Không)
    num.add(f"D2:E{last}")

    # ---------------- Sheet hướng dẫn ----------------
    hd = wb.create_sheet("HuongDan")
    hd.column_dimensions["A"].width = 16
    hd.column_dimensions["B"].width = 90
    note_rows = ("", "Dòng nền xám ở sheet DuLieuPart là VÍ DỤ — xóa đi rồi nhập dữ liệu thật.") \
        if as_example else ("", "Sheet DuLieuPart đã có sẵn DỮ LIỆU THẬT — chỉnh trực tiếp rồi chạy excel_to_parts.py.")
    lines = [
        ("HƯỚNG DẪN NHẬP DỮ LIỆU TRA CỨU PART", None),
        ("", None),
        ("Cách nhập", "Mỗi mã con D là 1 dòng. Các dòng có cùng PartMe được gộp thành 1 Part mẹ P."),
        ("", "P không có mã con: chỉ cần 1 dòng, để trống PartCon."),
        note_rows,
        ("Ô cần điền", "Cột tiêu đề XANH ĐẬM là bắt buộc (PartMe, Model). Cột tiêu đề XÁM là tùy chọn."),
        ("", "Rê chuột vào ô tiêu đề để xem giải thích từng cột."),
        ("SoLuong", "Số mã con D cần để hàn ra 1 P. Vd D2 = 2 nghĩa là cần 2 cái D2. Trống = 1."),
        ("SoDiemHan", "Tổng số điểm hàn spot của P — hiện ở dòng cuối Sơ đồ cây. Điền ở 1 dòng của P."),
        ("KyHieuMaCon", "Ký hiệu trên badge mã con. Trống = 'D'. Muốn hiện 'D_8' thì gõ D_8 (áp dụng cho dòng mã con đó)."),
        ("MucCon", "Thêm mục hồ sơ/tài liệu con (vd '43.5. Khác'). Có PartCon ⇒ mục nằm dưới mã con; để trống PartCon ⇒ mục nằm thẳng dưới P. MucBaoMat/VaiTro/AnhMuc đi kèm mục này."),
        ("Ảnh", "Chỉ dán LINK ảnh (SharePoint/OneDrive/CDN), KHÔNG chèn ảnh vào Excel."),
        ("", ""),
        ("Cập nhật app", "1) Lưu file.  2) Chạy:  python excel_to_parts.py Mau_DuLieu_Part.xlsx parts.json"),
        ("", "3) Trong app bấm nút Làm mới ở Tra cứu Part."),
        ("Lưu ý", "File chứa dữ liệu nội bộ — không đưa lên GitHub công khai."),
    ]
    for r, (a, b) in enumerate(lines, start=1):
        ca, cb = hd.cell(row=r, column=1, value=a), hd.cell(row=r, column=2, value=b)
        ca.font = Font(name=FONT, bold=True, size=14 if r == 1 else 10, color=NAVY)
        cb.font = Font(name=FONT, size=10, color="334155")
        cb.alignment = Alignment(wrap_text=True, vertical="top")
        ca.alignment = Alignment(vertical="top")

    wb.active = 0
    wb.save(out)
    return out


if __name__ == "__main__":
    build_workbook(OUT, EXAMPLE, as_example=True)
    print("Da tao:", OUT)
