"""Chuyển Excel hồ sơ chất lượng → parts.json cho Module B.

Cách dùng:
    python excel_to_parts.py HoSoChatLuong.xlsx parts.json

Cấu trúc Excel (sheet đầu tiên, dòng 1 là tiêu đề). MỖI DÒNG = 1 tài liệu con,
các dòng cùng "PartMe" được gộp thành 1 Part. Cột (không phân biệt hoa/thường,
chấp nhận vài tên thay thế):

  PartMe          — mã Part mẹ (bắt buộc). (thay thế: Part, Ma)
  PartCodeChuan   — mã chuẩn để nối với lịch điều độ. (thay thế: MaChuan)
  Model           — tên dòng xe / cụm chi tiết. (thay thế: DongXe)
  HasPastDefect   — có lỗi quá khứ? 1/x/true/có. (thay thế: LoiQuaKhu)
  PartImage       — URL ảnh Part. (thay thế: Image, Anh)
  DefectImages    — nhiều URL ảnh lỗi, ngăn bằng dấu ";". (thay thế: AnhLoi)
  PartCon         — mã Part con D (để trống nếu mục hồ sơ nằm thẳng dưới P). (thay thế: SubPart, MaCon)
  SoLuong         — số lượng mã con D cần để hàn ra P (mặc định 1). (thay thế: Qty, PartConQty)
  SoDiemHan       — tổng số điểm hàn spot của P (điền ở 1 dòng bất kỳ của P). (thay thế: SpotPoints, DiemHan)
  PartConImage    — URL ảnh Part con D. PartConConfidential — Part con D bảo mật? 1/x/true.
  KyHieuMaCon     — ký hiệu badge mã con D (mặc định "D"; vd "D_8"). (thay thế: KyHieu, Badge)

  Ví dụ (mỗi mã con D một dòng):
    PartMe          Model  PartCon  SoLuong  SoDiemHan
    BIW32025220AA   Limo7  D1       1        12
    BIW32025220AA   Limo7  D2       2
  DocCode         — tên mục hồ sơ con (vd "43.2. Hướng dẫn thao tác"). (thay thế: MucCon, Code)
  DocConfidential — mục con bảo mật? 1/x/true. (thay thế: MucBaoMat, Confidential)
  MinRoles        — vai trò được xem mục bảo mật, ngăn bằng ";" (vd "qa;admin").
  DocImage        — URL ảnh/tài liệu của mục con. (thay thế: AnhMuc)

Lưu ý: KHÔNG nhúng ảnh vào Excel — chỉ để URL (ảnh đặt trên SharePoint/CDN).
"""
import json
import sys
from pathlib import Path

import openpyxl


def _truthy(v) -> bool:
    return str(v).strip().lower() in ("1", "true", "x", "yes", "co", "có", "đúng", "dung", "y")


def _split(v) -> list:
    return [s.strip() for s in str(v or "").replace("\n", ";").split(";") if s.strip()]


def _int(v, default=None):
    try:
        n = int(float(str(v).strip()))
        return n if n >= 0 else default
    except Exception:
        return default


def _count_nodes(nodes):
    return sum(1 + _count_nodes(n.get("children", [])) for n in nodes)


def build_parts(xlsx_path: str, sheet: str = None) -> list:
    """Đọc Excel → danh sách Part (cây P→D→hồ sơ). Không ghi file."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb[sheet] if sheet else wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise SystemExit("File rỗng.")
    hdr = [str(h or "").strip() for h in rows[0]]
    idx = {h.lower(): i for i, h in enumerate(hdr)}

    def col(row, *names):
        for n in names:
            i = idx.get(n.lower())
            if i is not None and i < len(row):
                return row[i]
        return None

    parts = {}
    order = []
    for row in rows[1:]:
        pid = col(row, "PartMe", "Part", "Ma")
        if pid is None or str(pid).strip() == "":
            continue
        pid = str(pid).strip()
        if pid not in parts:
            parts[pid] = {
                "id": pid,
                "partCodeChuan": (str(col(row, "PartCodeChuan", "MaChuan") or "").strip() or None),
                "model": str(col(row, "Model", "DongXe") or "").strip(),
                "hasPastDefect": _truthy(col(row, "HasPastDefect", "LoiQuaKhu")),
                "isConfidential": _truthy(col(row, "IsConfidential", "BaoMat")),
                "image": str(col(row, "PartImage", "Image", "Anh") or "").strip(),
                "defectImages": _split(col(row, "DefectImages", "AnhLoi")),
                "children": [],
            }
            order.append(pid)
        spot = _int(col(row, "SoDiemHan", "SpotPoints", "DiemHan"))
        if spot is not None and parts[pid].get("spotPoints") is None:
            parts[pid]["spotPoints"] = spot
        # P thực ra là chi tiết/cụm con (hàn ghép vào part lớn hơn) → app hiện badge "D"
        if _truthy(col(row, "ChiTietCum", "LaChiTiet", "IsComponent")):
            parts[pid]["isComponent"] = True

        # Nơi gắn mục hồ sơ: dưới Part con D (nếu có cột PartCon) hoặc thẳng dưới Part mẹ P
        container = parts[pid]["children"]
        # Cấu trúc 3 cấp: nếu có MaConCha, mã con này nằm dưới mã con cha đó
        pcode = col(row, "MaConCha", "ParentCon", "MaConMe")
        if pcode is not None and str(pcode).strip():
            pcode = str(pcode).strip()
            pnode = next((n for n in container if n.get("kind") == "part" and n["code"] == pcode), None)
            if pnode is None:  # tạo tạm mã con cha nếu dòng con đến trước
                pnode = {"code": pcode, "kind": "part", "isConfidential": False,
                         "image": "", "qty": 1, "children": []}
                container.append(pnode)
            container = pnode["children"]
        target = container
        sub = col(row, "PartCon", "SubPart", "MaCon")
        if sub is not None and str(sub).strip():
            sub = str(sub).strip()
            node = next((n for n in container if n.get("kind") == "part" and n["code"] == sub), None)
            if node is None:
                node = {
                    "code": sub, "kind": "part",
                    "isConfidential": _truthy(col(row, "PartConConfidential", "MaConBaoMat")),
                    "image": str(col(row, "PartConImage", "AnhMaCon") or "").strip(),
                    "qty": _int(col(row, "SoLuong", "Qty", "PartConQty"), 1) or 1,
                    "children": [],
                }
                # Ký hiệu badge tuỳ chỉnh (mặc định "D" ở frontend nếu bỏ trống)
                badge = str(col(row, "KyHieuMaCon", "KyHieu", "Badge") or "").strip()
                if badge:
                    node["badge"] = badge
                target.append(node)
            target = node["children"]

        doc_code = col(row, "DocCode", "MucCon", "Code")
        if doc_code is not None and str(doc_code).strip():
            target.append({
                "code": str(doc_code).strip(),
                "kind": "doc",
                "isConfidential": _truthy(col(row, "DocConfidential", "MucBaoMat", "Confidential")),
                "minRoles": _split(col(row, "MinRoles", "VaiTro")),
                "image": str(col(row, "DocImage", "AnhMuc") or "").strip(),
            })

    return [parts[p] for p in order]


def convert(xlsx_path: str, out_path: str, sheet: str = None):
    out = build_parts(xlsx_path, sheet)
    Path(out_path).write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"OK: {len(out)} Part, tong {sum(_count_nodes(p['children']) for p in out)} nut -> {out_path}")


if __name__ == "__main__":
    xlsx = sys.argv[1] if len(sys.argv) > 1 else "HoSoChatLuong.xlsx"
    out = sys.argv[2] if len(sys.argv) > 2 else "parts.json"
    convert(xlsx, out)
