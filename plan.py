"""Đọc file kế hoạch điều độ (Excel do app CP-SAT ghi ra) để phục vụ 3 tab của Mini App.

Nguồn: plan_store — SharePoint qua Power Automate (PA_FLOW_URL) hoặc file đĩa PLAN_XLSX khi chạy thử.
Các sheet dùng:
  KHSX_Dong   — kế hoạch sản xuất động theo ngày (app CP-SAT đã tính và lưu)
  May         — danh sách máy + ca
  CongNhan    — công nhân, bậc thợ, ca, máy ưu tiên
  DataSetting — quy trình: Part → thao tác → máy (May1..May6), số điểm hàn
Chỉ GHI cột ThucTe (save_actuals). Có bộ nhớ đệm theo thời điểm sửa file.
"""
import os
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import plan_store

HERE = Path(__file__).parent

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
_cache: Dict[str, Any] = {"mtime": None, "data": None}


# ---------------- tiện ích ----------------
def _label(v) -> Optional[str]:
    """Chuẩn hóa nhãn ngày về dạng '06-Nov'."""
    if v is None:
        return None
    if isinstance(v, (datetime, date)):
        return f"{v.day:02d}-{MONTHS[v.month - 1]}"
    s = str(v).strip()
    m = re.match(r"^(\d{1,2})[-/ ]([A-Za-z]{3})", s)
    if m:
        return f"{int(m.group(1)):02d}-{m.group(2).title()}"
    return s or None


def _label_to_date(lbl: Optional[str], ref: date) -> Optional[date]:
    if not lbl:
        return None
    m = re.match(r"^(\d{2})-([A-Za-z]{3})$", lbl)
    if not m or m.group(2) not in MONTHS:
        return None
    mon = MONTHS.index(m.group(2)) + 1
    year = ref.year
    # nhãn không có năm: chọn năm gần ngày tham chiếu nhất
    try:
        d = date(year, mon, int(m.group(1)))
    except ValueError:
        return None
    if (d - ref).days > 180:
        d = d.replace(year=year - 1)
    elif (ref - d).days > 180:
        d = d.replace(year=year + 1)
    return d


def _num(v) -> float:
    try:
        if v is None or (isinstance(v, str) and v.strip() in ("", "-")):
            return 0.0
        return float(str(v).replace(",", "").replace("%", ""))
    except Exception:
        return 0.0


def _rows(ws) -> List[Dict[str, Any]]:
    it = ws.iter_rows(values_only=True)
    try:
        hdr = [str(h).strip() if h is not None else "" for h in next(it)]
    except StopIteration:
        return []
    out = []
    for r in it:
        if not r or all(c is None for c in r):
            continue
        out.append({hdr[i]: r[i] for i in range(min(len(hdr), len(r))) if hdr[i]})
    return out


def _split(v) -> List[str]:
    return [s.strip() for s in re.split(r"[,;/]", str(v or "")) if s.strip()]


# ---------------- nạp file ----------------
def load() -> Dict[str, Any]:
    _content, mtime = plan_store.read()
    if _cache["mtime"] == mtime and _cache["data"] is not None:
        return _cache["data"]

    wb, mtime = plan_store.open_workbook()
    names = {ws.title.lower(): ws for ws in wb.worksheets}

    # ---- KHSX_Dong ----
    ws = names.get("khsx_dong")
    if ws is None:
        raise ValueError("File kế hoạch chưa có sheet KHSX_Dong (chạy lập lịch CP-SAT và lưu trước).")
    it = ws.iter_rows(values_only=True)
    hdr = list(next(it))
    fixed = {"stt", "part", "soluong", "kehoach", "thucte", "cansx", "uutien", "batdau", "hangiao"}
    day_cols = []
    for i, h in enumerate(hdr):
        key = str(h or "").strip().lower()
        if key and key not in fixed:
            lbl = _label(h)
            if lbl and re.match(r"^\d{2}-[A-Za-z]{3}$", lbl):
                day_cols.append((i, lbl))
    col = {str(h or "").strip().lower(): i for i, h in enumerate(hdr)}

    def g(r, *keys):
        for k in keys:
            i = col.get(k)
            if i is not None and i < len(r):
                return r[i]
        return None

    khsx = []
    for r in it:
        if not r or g(r, "part") in (None, ""):
            continue
        qty = _num(g(r, "soluong", "kehoach"))
        done = _num(g(r, "thucte"))
        pr = re.sub(r"\D", "", str(g(r, "uutien") or "")) or "2"   # 1/P1 → "1"; trống → P2 như bản web
        khsx.append({
            "part": str(g(r, "part")).strip(),
            "qty": int(qty),
            "done": int(done),
            "remain": int(max(0, qty - done)),
            "priority": "P" + pr,
            "start": _label(g(r, "batdau")),
            "due": _label(g(r, "hangiao")),
            "perDay": [int(_num(r[i])) if i < len(r) else 0 for i, _ in day_cols],
        })

    # ---- May / CongNhan / DataSetting ----
    machines = [
        {"name": str(m.get("TenMay")).strip(), "type": str(m.get("KieuMay") or ""), "shift": str(m.get("Ca") or "")}
        for m in _rows(names["may"]) if m.get("TenMay")
    ] if "may" in names else []
    workers = [
        {"code": str(w.get("MaCN") or "").strip(), "name": str(w.get("HoTen") or "").strip(),
         "level": str(w.get("BacTho") or ""), "shift": str(w.get("Ca") or ""),
         "zone": str(w.get("PhanXuong") or "").strip(),
         "eff": _num(w.get("HieuSuat")) or None, "machines": _split(w.get("MayUuTien"))}
        for w in _rows(names["congnhan"]) if w.get("MaCN") or w.get("HoTen")
    ] if "congnhan" in names else []
    routing: Dict[str, List[Dict[str, Any]]] = {}
    if "datasetting" in names:
        ws = names["datasetting"]
        it = ws.iter_rows(values_only=True)
        dh = [str(h or "").strip() for h in next(it)]
        mcols = [i for i, h in enumerate(dh) if re.match(r"^May\d+$", h)]
        ci = {h: i for i, h in enumerate(dh)}
        for r in it:
            if not r or not r[ci.get("Part", 0)]:
                continue
            p = str(r[ci["Part"]]).strip()
            ms = [str(r[i]).strip() for i in mcols if i < len(r) and r[i] not in (None, "")]
            # một số dòng dồn tên thao tác vào cột máy → chỉ giữ tên máy có thật
            routing.setdefault(p, []).append({"machines": ms, "op": r[ci["ThaoTac"]] if "ThaoTac" in ci else None})

    known = {m["name"] for m in machines}
    for p, ops in routing.items():
        for op in ops:
            op["machines"] = [m for m in op["machines"] if m in known] if known else op["machines"]

    data = {
        "file": plan_store.file_name(),
        "source": plan_store.source(),
        "updated": datetime.fromtimestamp(mtime).strftime("%Y-%m-%d %H:%M") if mtime else "—",
        "days": [lbl for _, lbl in day_cols],
        "khsx": khsx,
        "machines": machines,
        "workers": workers,
        "routing": routing,
    }
    _cache.update(mtime=mtime, data=data)
    return data


def today_index(days: List[str], ref: Optional[date] = None) -> int:
    """Ngày hôm nay nếu có trong kế hoạch; không thì ngày gần nhất có kế hoạch."""
    ref = ref or date.today()
    best, best_gap = 0, None
    for i, lbl in enumerate(days):
        d = _label_to_date(lbl, ref)
        if d is None:
            continue
        gap = abs((d - ref).days)
        if best_gap is None or gap < best_gap:
            best, best_gap = i, gap
    return best


# ---------------- 3 tab ----------------
def khsx() -> Dict[str, Any]:
    d = load()
    ref = date.today()
    dates = [_label_to_date(l, ref) for l in d["days"]]
    # Ngày trước hôm nay = "Đã qua" (khóa, như bản web chế độ "Từ hôm nay")
    past_idx = sum(1 for x in dates if x and x < ref)
    rows = []
    for r in d["khsx"]:
        due = _label_to_date(r["due"], ref)
        last = max((dates[i] for i, q in enumerate(r["perDay"]) if q > 0 and i < len(dates) and dates[i]), default=None)
        late = bool(due and ((last and last > due) or (due < ref and r["remain"] > 0)))
        rows.append({**r, "late": late, "scheduled": sum(r["perDay"])})
    return {"file": d["file"], "source": d.get("source", ""), "updated": d["updated"], "days": d["days"],
            "todayIdx": today_index(d["days"], ref), "pastIdx": past_idx, "rows": rows}


def save_actuals(actuals: List[Dict[str, Any]]) -> Dict[str, Any]:
    res = plan_store.save_actuals(actuals)
    _cache.update(mtime=None, data=None)
    return res


# ---------------- Giải lại lịch (cập nhật theo Thực tế) ----------------
def _reroll_part(base: List[int], qty: int, done: int, anchor: int) -> List[int]:
    """Phân bổ phần CÒN SX (SoLuong − Thực tế) vào hôm nay + các ngày sau theo tỷ lệ
    kế hoạch gốc (base = perDay hiện có), DỒN phần quá hạn (ngày đã qua) về hôm nay (anchor).

    Hàm thuần theo (qty, done, base) nên BẤM NHIỀU LẦN cho kết quả như nhau (idempotent):
    lần sau base = kết quả lần trước đã có futureTotal = remaining nên tỷ lệ giữ nguyên.
    """
    n = len(base)
    out = [0] * n
    remaining = max(0, qty - done)
    if remaining <= 0 or n == 0:
        return out
    anchor = max(0, min(anchor, n - 1))
    future_total = sum(base[anchor:])          # phần kế hoạch của hôm nay + sau
    if future_total <= 0:                       # không còn ngày nào có kế hoạch → dồn hết về hôm nay
        out[anchor] = remaining
        return out
    assigned = 0
    for d in range(anchor + 1, n):              # chia các ngày SAU hôm nay theo tỷ lệ gốc
        share = int(round(remaining * base[d] / future_total))
        share = min(share, remaining - assigned)
        out[d] = max(0, share)
        assigned += out[d]
    out[anchor] = max(0, remaining - assigned)  # hôm nay nhận phần gốc + toàn bộ quá hạn + làm tròn
    return out


def solve_cpsat(time_limit=None) -> Dict[str, Any]:
    """Giải lại lịch bằng CP-SAT (tối ưu lại máy & chia ngày) rồi ghi lại KHSX_Dong."""
    import plan_solve
    res = plan_solve.solve_and_save(time_limit)
    _cache.update(mtime=None, data=None)
    return res


def resolve_khsx() -> Dict[str, Any]:
    """Tính lại phân bổ theo ngày của sheet KHSX_Dong từ Thực tế hiện tại rồi ghi lại file
    (cùng định dạng headers/rows như nút lưu KHSX_Dong của bản web). KHÔNG chạy CP-SAT:
    giữ nguyên tỷ lệ ngày của lịch đã giải, chỉ trừ Thực tế & dồn quá hạn về hôm nay."""
    d = load()
    days = d["days"]
    if not days:
        raise ValueError("Kế hoạch chưa có cột ngày để tính lại (sheet KHSX_Dong trống cột ngày).")
    ref = date.today()
    dates = [_label_to_date(l, ref) for l in days]
    anchor = sum(1 for x in dates if x and x < ref)        # chỉ số cột "hôm nay" (ngày đã qua = khóa)
    anchor = max(0, min(anchor, len(days) - 1))

    headers = ["Part", "SoLuong", "ThucTe", "UuTien", "BatDau", "HanGiao"] + list(days)
    rows: List[List[Any]] = []
    changed = 0
    for r in d["khsx"]:
        base = list(r["perDay"]) + [0] * (len(days) - len(r["perDay"]))
        base = base[:len(days)]
        new = _reroll_part(base, r["qty"], r["done"], anchor)
        if new != base:
            changed += 1
        pr = re.sub(r"\D", "", str(r.get("priority") or "")) or "2"
        rows.append([r["part"], r["qty"], r["done"], int(pr),
                     r.get("start") or "", r.get("due") or ""] + new)

    res = plan_store.save_khsx(headers, rows)
    _cache.update(mtime=None, data=None)
    return {**res, "rows": len(rows), "changed": changed,
            "anchor": days[anchor] if days else None,
            "source": plan_store.source()}


def _day_idx(d: Dict[str, Any], day: Optional[str]) -> int:
    if day and day in d["days"]:
        return d["days"].index(day)
    return today_index(d["days"])


def wip(parts_tree: List[Dict[str, Any]], day: Optional[str]) -> Dict[str, Any]:
    """Gọi hàng: SL kế hoạch P trong ngày × số lượng D (theo sơ đồ cây) → tổng D cần gọi."""
    d = load()
    di = _day_idx(d, day)
    bom = {}
    for p in parts_tree:
        subs = [(c["code"], int(c.get("qty") or 1)) for c in p.get("children", []) if c.get("kind") == "part"]
        for key in {p.get("id"), p.get("partCodeChuan")}:
            if key:
                bom[str(key)] = subs
    need: Dict[str, Dict[str, Any]] = {}
    no_bom = []
    for r in d["khsx"]:
        q = r["perDay"][di] if di < len(r["perDay"]) else 0
        if q <= 0:
            continue
        subs = bom.get(r["part"])
        if not subs:
            no_bom.append({"part": r["part"], "qty": q})
            continue
        for code, per in subs:
            it = need.setdefault(code, {"code": code, "need": 0, "for": []})
            it["need"] += q * per
            it["for"].append({"part": r["part"], "planQty": q, "per": per})
    items = sorted(need.values(), key=lambda x: -x["need"])
    return {"day": d["days"][di] if d["days"] else None, "days": d["days"], "dayIdx": di,
            "items": items, "noBom": sorted(no_bom, key=lambda x: -x["qty"])}


def workers(day: Optional[str]) -> Dict[str, Any]:
    """Phân công: mỗi máy → công nhân ưu tiên + mã Part chạy trên máy trong ngày."""
    d = load()
    di = _day_idx(d, day)
    on_machine: Dict[str, Dict[str, int]] = {}
    for r in d["khsx"]:
        q = r["perDay"][di] if di < len(r["perDay"]) else 0
        if q <= 0:
            continue
        for op in d["routing"].get(r["part"], []):
            for m in op["machines"]:
                on_machine.setdefault(m, {})
                on_machine[m][r["part"]] = on_machine[m].get(r["part"], 0) + q
    assigned = set()
    out = []
    for m in d["machines"]:
        ws = [w for w in d["workers"] if m["name"] in w["machines"]]
        assigned.update(w["code"] or w["name"] for w in ws)
        parts = sorted(({"part": k, "qty": v} for k, v in on_machine.get(m["name"], {}).items()), key=lambda x: -x["qty"])
        if not ws and not parts:
            continue
        out.append({**m, "workers": [{k: w[k] for k in ("code", "name", "level", "shift", "eff")} for w in ws],
                    "parts": parts})
    out.sort(key=lambda m: (-len(m["parts"]), m["name"]))
    free = [{k: w[k] for k in ("code", "name", "level", "shift", "eff")}
            for w in d["workers"] if (w["code"] or w["name"]) not in assigned]
    return {"day": d["days"][di] if d["days"] else None, "days": d["days"], "dayIdx": di,
            "machines": out, "unassigned": free, "totalWorkers": len(d["workers"])}


def ai_context(day: Optional[str]) -> str:
    """Tóm tắt kế hoạch gửi kèm câu hỏi cho AI — KHÔNG gửi tên công nhân."""
    k = khsx()
    di = _day_idx(load(), day)
    lbl = k["days"][di] if k["days"] else "?"
    today_rows = [r for r in k["rows"] if di < len(r["perDay"]) and r["perDay"][di] > 0]
    late = [r for r in k["rows"] if r["late"]]
    lines = [
        f"Nguồn: {k['file']} (cập nhật {k['updated']}). Các ngày kế hoạch: {', '.join(k['days'])}. Hôm nay đang xem: {lbl}.",
        f"Tổng {len(k['rows'])} mã Part; tổng kế hoạch {sum(r['qty'] for r in k['rows'])} pcs, "
        f"đã làm {sum(r['done'] for r in k['rows'])} pcs, còn {sum(r['remain'] for r in k['rows'])} pcs.",
        f"Ngày {lbl}: {len(today_rows)} mã, {sum(r['perDay'][di] for r in today_rows)} pcs. Top: "
        + "; ".join(f"{r['part']}={r['perDay'][di]}" for r in sorted(today_rows, key=lambda r: -r['perDay'][di])[:15]),
        f"Mã trễ hạn còn tồn ({len(late)}): "
        + "; ".join(f"{r['part']} hạn {r['due']} còn {r['remain']}" for r in sorted(late, key=lambda r: -r['remain'])[:20]),
    ]
    w = workers(day)
    lines.append(f"Công nhân: {w['totalWorkers']} người; {len(w['unassigned'])} chưa gắn máy ưu tiên.")
    lines.append("Máy bận trong ngày: " + "; ".join(
        f"{m['name']}({len(m['parts'])} mã, {sum(p['qty'] for p in m['parts'])} pcs, {len(m['workers'])} CN)"
        for m in w["machines"][:20] if m["parts"]))
    return "\n".join(lines)
