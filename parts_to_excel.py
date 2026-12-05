"""Dựng lại Mau_DuLieu_Part.xlsx TỪ parts.json (đảo ngược excel_to_parts.py).

Dùng khi lỡ mất file Excel nguồn nhưng còn parts.json: tái tạo bảng dữ liệu thật
(đủ P → mã con D → mục hồ sơ) vào đúng template cột mới để chỉnh tiếp.

    python parts_to_excel.py                       # parts.json -> Mau_DuLieu_Part.xlsx
    python parts_to_excel.py parts.json Ten.xlsx

Lưu ý: ảnh/MaChuan giữ nguyên như parts.json. MaChuan để trống khi trùng PartMe
(app tự dùng PartMe), nên round-trip giữ nguyên cấu trúc cây & số lượng.
"""
import json
import sys

from tao_mau_excel import COLS, build_workbook

COL_IDX = {name: i for i, (name, *_rest) in enumerate(COLS)}


def _yn(v) -> str:
    return "Có" if v else "Không"


def _blank_row():
    return [None] * len(COLS)


def _set(row, col, val):
    row[COL_IDX[col]] = val


def parts_to_rows(parts):
    rows = []
    for p in parts:
        pid = str(p.get("id") or "").strip()
        if not pid:
            continue
        prows = []  # các dòng của riêng Part này

        def add_partcon(child, parent=None):
            r = _blank_row()
            _set(r, "PartCon", child.get("code"))
            _set(r, "SoLuong", int(child.get("qty") or 1))
            if child.get("image"):
                _set(r, "AnhMaCon", child["image"])
            _set(r, "MaConBaoMat", _yn(child.get("isConfidential")))
            # Luôn điền ký hiệu badge (mặc định 'D') để cột không trống —
            # người dùng thấy ngay chỗ sửa, đổi thành D_8/E/V… khi cần.
            _set(r, "KyHieuMaCon", child.get("badge") or "D")
            if parent:  # mã con cấp 3: ghi mã con cha
                _set(r, "MaConCha", parent)
            prows.append(r)
            # con của mã con: mã con cấp sâu hơn (part) hoặc mục hồ sơ (doc)
            for g in child.get("children", []):
                if g.get("kind") == "part":
                    add_partcon(g, parent=child.get("code"))
                else:
                    add_doc(g, under=child.get("code"))

        def add_doc(doc, under=None):
            r = _blank_row()
            if under:
                _set(r, "PartCon", under)   # mục nằm dưới mã con
            _set(r, "MucCon", doc.get("code"))
            _set(r, "MucBaoMat", _yn(doc.get("isConfidential")))
            if doc.get("minRoles"):
                _set(r, "VaiTro", ";".join(doc["minRoles"]))
            if doc.get("image"):
                _set(r, "AnhMuc", doc["image"])
            prows.append(r)

        for child in p.get("children", []):
            if child.get("kind") == "part":
                add_partcon(child)
            else:  # doc nằm thẳng dưới P
                add_doc(child, under=None)

        if not prows:
            prows.append(_blank_row())  # P không có mã con

        # Trường cấp P đặt ở DÒNG ĐẦU của Part
        first = prows[0]
        _set(first, "PartMe", pid)
        _set(first, "Model", p.get("model") or "")
        chuan = str(p.get("partCodeChuan") or "").strip()
        if chuan and chuan != pid:
            _set(first, "MaChuan", chuan)
        _set(first, "LoiQuaKhu", _yn(p.get("hasPastDefect")))
        if p.get("defectImages"):
            _set(first, "AnhLoi", ";".join(p["defectImages"]))
        if p.get("image"):
            _set(first, "Anh", p["image"])
        if p.get("spotPoints") is not None:
            _set(first, "SoDiemHan", int(p["spotPoints"]))
        if p.get("isComponent"):
            _set(first, "ChiTietCum", "Có")
        # PartMe lặp lại ở mọi dòng của Part để dễ đọc & lọc trong Excel
        for r in prows[1:]:
            _set(r, "PartMe", pid)
            _set(r, "Model", p.get("model") or "")

        rows.extend(prows)
    return rows


def main():
    src = sys.argv[1] if len(sys.argv) > 1 else "parts.json"
    out = sys.argv[2] if len(sys.argv) > 2 else "Mau_DuLieu_Part.xlsx"
    parts = json.loads(open(src, encoding="utf-8").read())
    rows = parts_to_rows(parts)
    build_workbook(out, rows, as_example=False)
    print(f"OK: {len(parts)} Part, {len(rows)} dong -> {out}")


if __name__ == "__main__":
    main()
