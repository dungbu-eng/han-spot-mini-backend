"""Gộp dữ liệu Part CHUẨN từ MỌI file Excel trong thư mục Du An
→ dựng lại Mau_DuLieu_Part.xlsx (rồi chạy excel_to_parts.py để ra parts.json).

TỰ ĐỘNG quét tất cả *.xlsx trong Du An (trừ file tạm ~$ và chính Mau_DuLieu_Part).
Mỗi file có sheet đầu (vd 'PTO') dạng:
    STT | MÃ LINH KIỆN | HÌNH ẢNH | HSSD
    3      BIW37015747AA   #VALUE!    1     <- Part mẹ P   (STT nguyên)
    3.1    BIW37014952AA   #VALUE!    1     <- mã con       (STT 1 chấm)
    3.1.1  BIW37014678AA   #VALUE!    1     <- mã con cấp 3 (STT 2 chấm)
HSSD = số lượng. HÌNH ẢNH = ảnh nhúng (#VALUE!) → không trích được, bỏ qua.

QUY ƯỚC TÊN FILE (tự suy ra, khỏi phải sửa tay):
  - MODEL = tên file sau khi bỏ "Kế hoạch giao mẫu", "của", "N part", đuôi .xlsx.
      vd "Kế hoạch giao mẫu của VF5 56 Part.xlsx" → model "VF5".
  - File có chữ "CCB" trong tên  → các Part của nó là CHI TIẾT/CỤM CON (part D,
      hàn ghép vào part lớn hơn): đánh dấu ChiTietCum = Có (app hiện badge 'D').

Gộp theo MÃ Part: nếu một Part xuất hiện ở nhiều file, giữ bản có CÂY ĐẦY ĐỦ nhất.

    python duan_to_excel.py                 # Du An/*.xlsx -> Mau_DuLieu_Part.xlsx
    python excel_to_parts.py Mau_DuLieu_Part.xlsx parts.json
"""
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

from excel_to_parts import build_parts
from parts_to_excel import parts_to_rows
from tao_mau_excel import build_workbook

DU_AN = Path(__file__).with_name("Du An")


def _count(nodes):
    return sum(1 + _count(n.get("children", [])) for n in nodes)


def _walk_parts(nodes):
    """Duyệt đệ quy các nút mã con (kind == 'part')."""
    for n in nodes:
        if n.get("kind") == "part":
            yield n
            yield from _walk_parts(n.get("children", []))


def preserve_manual(new_parts, old_path):
    """Giữ các SỬA TAY từ Mau_DuLieu_Part.xlsx cũ (không có trong file Du An):
    ảnh, điểm hàn, lỗi quá khứ, mã chuẩn, bảo mật, badge, mục hồ sơ.
    Ghép theo mã Part / mã con. Trả (số P giữ, số mã con giữ, số mục hồ sơ, các P chỉ có ở Mau cũ).
    """
    if not Path(old_path).exists():
        return 0, 0, 0, []
    try:
        old = build_parts(str(old_path))
    except Exception as e:
        print(f"  (bo qua giu sua tay - khong doc duoc Mau cu: {e})")
        return 0, 0, 0, []

    old_by_id = {p["id"]: p for p in old}
    sub_enrich = {}   # mã con code -> {image, isConfidential, badge}
    docs_under = {}   # mã cha (pid hoặc mã con code) -> [nút hồ sơ]
    for p in old:
        for c in p.get("children", []):
            if c.get("kind") == "doc":
                docs_under.setdefault(p["id"], []).append(c)
        for n in _walk_parts(p.get("children", [])):
            sub_enrich.setdefault(n["code"], {
                "image": n.get("image", ""),
                "isConfidential": n.get("isConfidential", False),
                "badge": n.get("badge", ""),
            })
            for c in n.get("children", []):
                if c.get("kind") == "doc":
                    docs_under.setdefault(n["code"], []).append(c)

    n_p = n_sub = n_docs = 0
    used_docs = set()
    new_ids = {p["id"] for p in new_parts}
    for p in new_parts:
        op = old_by_id.get(p["id"])
        if op:
            touched = False
            if op.get("image"):
                p["image"] = op["image"]; touched = True
            if op.get("defectImages"):
                p["defectImages"] = op["defectImages"]; touched = True
            if op.get("hasPastDefect"):
                p["hasPastDefect"] = True; touched = True
            if op.get("spotPoints") is not None:
                p["spotPoints"] = op["spotPoints"]; touched = True
            if op.get("partCodeChuan") and op["partCodeChuan"] != p["id"]:
                p["partCodeChuan"] = op["partCodeChuan"]; touched = True
            if op.get("isConfidential"):
                p["isConfidential"] = True; touched = True
            if op.get("isComponent"):
                p["isComponent"] = True  # (ChiTietCum thủ công; CCB đã tự đặt)
            if touched:
                n_p += 1
        for node in _walk_parts(p.get("children", [])):
            es = sub_enrich.get(node["code"])
            if es:
                if es["image"]:
                    node["image"] = es["image"]; n_sub += 1
                if es["isConfidential"]:
                    node["isConfidential"] = True
                if es["badge"] and es["badge"] != "D":
                    node["badge"] = es["badge"]
            if node["code"] in docs_under and node["code"] not in used_docs:
                node.setdefault("children", []).extend(docs_under[node["code"]])
                used_docs.add(node["code"]); n_docs += len(docs_under[node["code"]])
        if p["id"] in docs_under:
            p["children"].extend(docs_under[p["id"]]); n_docs += len(docs_under[p["id"]])

    old_only = [pid for pid in old_by_id if pid not in new_ids]
    return n_p, n_sub, n_docs, old_only


def model_from_filename(name: str) -> str:
    """Suy ra model (dòng xe/cụm) từ tên file; bỏ phần boilerplate & số 'N part'."""
    s = Path(name).stem
    for junk in ("Kế hoạch giao mẫu", "Ke hoach giao mau", "của", "cua"):
        s = s.replace(junk, "")
    s = re.sub(r"\d+\s*[Pp]art", "", s)          # bỏ "56 Part", "4 part"
    s = re.sub(r"\s+", " ", s).strip(" -_")
    return s or "Khác"


def parse_file(path: Path):
    """Đọc 1 file → dict {Pcode: node cây P}, giữ STT gốc của P (để sắp xếp)."""
    wb = load_workbook(path, data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    by_stt = {}
    ptrees = {}
    for r in ws.iter_rows(values_only=True):
        vals = (list(r) + [None] * 4)[:4]
        stt, code, _img, hssd = vals
        if stt is None or code is None:
            continue
        s = str(stt).strip()
        code = str(code).strip()
        if s.upper() == "STT" or not re.match(r"^[0-9]", s) or not code:
            continue
        depth = s.count(".") + 1
        try:
            qty = max(1, int(float(str(hssd).strip())))
        except Exception:
            qty = 1
        if depth == 1:
            node = {
                "id": code, "partCodeChuan": code, "model": "",
                "hasPastDefect": False, "isConfidential": False,
                "image": "", "defectImages": [], "children": [],
                "_stt": int(re.match(r"^(\d+)", s).group(1)),
            }
            by_stt[s] = node
            ptrees[code] = node
        else:
            child = {"code": code, "kind": "part", "isConfidential": False,
                     "image": "", "qty": qty, "children": []}
            by_stt[s] = child
            parent = by_stt.get(s.rsplit(".", 1)[0])
            if parent is not None:
                parent["children"].append(child)
    return ptrees


def list_source_files():
    if not DU_AN.exists():
        return []
    out = []
    for fp in sorted(DU_AN.glob("*.xlsx")):
        n = fp.name
        if n.startswith("~$") or n.lower().startswith("mau_dulieu_part"):
            continue  # bỏ file tạm Excel & chính file đầu ra
        out.append(fp)
    # File KHÔNG phải CCB xử lý trước → model gốc thắng khi Part trùng ở nhiều file
    out.sort(key=lambda p: ("ccb" in p.name.lower(), p.name.lower()))
    return out


def main():
    files = list_source_files()
    if not files:
        print(f"Khong thay file .xlsx nao trong: {DU_AN}")
        sys.exit(1)

    merged = {}        # Pcode -> node (bản đầy đủ nhất)
    model_of = {}      # Pcode -> model
    comp_of = {}       # Pcode -> bool (chi tiết/cụm con)
    for fp in files:
        model = model_from_filename(fp.name)
        is_ccb = "ccb" in fp.name.lower()
        print(f"  + {fp.name}  (model='{model}'{', CCB→part D' if is_ccb else ''})")
        trees = parse_file(fp)
        for code, node in trees.items():
            model_of.setdefault(code, model)       # file đầu (không CCB) thắng
            comp_of[code] = comp_of.get(code, False) or is_ccb
            if code not in merged or _count(node["children"]) > _count(merged[code]["children"]):
                keep = merged.get(code, {}).get("_stt")
                merged[code] = node
                merged[code]["_stt"] = min(keep, node["_stt"]) if keep is not None else node["_stt"]

    parts = sorted(merged.values(), key=lambda p: (p["_stt"], p["id"]))
    for p in parts:
        p["model"] = model_of.get(p["id"], "Khác")
        if comp_of.get(p["id"]):
            p["isComponent"] = True
        p.pop("_stt", None)

    out = sys.argv[1] if len(sys.argv) > 1 else "Mau_DuLieu_Part.xlsx"

    # Giữ các sửa tay (ảnh, điểm hàn, badge, mục hồ sơ…) từ Mau cũ, trừ khi --fresh
    if "--fresh" in sys.argv:
        print("  (--fresh: dung lai moi, KHONG giu sua tay)")
    else:
        n_p, n_sub, n_docs, old_only = preserve_manual(parts, out)
        if n_p or n_sub or n_docs:
            print(f"  Giu sua tay: {n_p} Part (anh/diem han/loi), {n_sub} anh/badge ma con, {n_docs} muc ho so.")
        if old_only:
            print(f"  LUU Y: {len(old_only)} ma co o Mau cu nhung KHONG co trong Du An (se khong con): {old_only[:6]}")

    rows = parts_to_rows(parts)
    build_workbook(out, rows, as_example=False)
    nmc = sum(_count(p["children"]) for p in parts)
    ncomp = sum(1 for p in parts if p.get("isComponent"))
    print(f"OK: {len(files)} file -> {len(parts)} Part ({ncomp} chi tiet/cum D), "
          f"{nmc} nut con, {len(rows)} dong -> {out}")


if __name__ == "__main__":
    main()
