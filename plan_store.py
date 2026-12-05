"""Kho file kế hoạch cho Mini App — dùng CHUNG file với bản web điều độ.

Thứ tự ưu tiên (giống server.py của bản web):
  1. Power Automate → SharePoint  (đặt PA_FLOW_URL + PA_SECRET — cùng flow "DieuDo - SharePoint Bridge")
  2. File trên đĩa                (PLAN_XLSX; dùng khi chạy thử tại máy)

Power Automate: backend gửi JSON {secret, action, file, ...}:
  action "meta"        → {mtime}            (nhẹ, để biết file có đổi không)
  action "read"        → {content: base64}  (cả file .xlsx)
  action "save_actual" → Office Script GhiKeHoach_HanSpot ghi cột ThucTe đúng ô, giữ công thức/định dạng.
PA_FLOW_URL chứa chữ ký sig= → là BÍ MẬT: chỉ đặt ở Secrets máy chủ, không bao giờ đưa vào Mini App.
"""
import base64
import io
import json
import os
import re
import threading
import time
import unicodedata
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Tuple
from urllib import request as _ureq

HERE = Path(__file__).parent
PLAN_XLSX = Path(os.environ.get("PLAN_XLSX", str(HERE.parent.parent / "KeHoach_HanSpot.xlsx")))
PLAN_FILE_NAME = os.environ.get("PLAN_FILE", "KeHoach_HanSpot.xlsx").strip() or "KeHoach_HanSpot.xlsx"
PA_FLOW_URL = os.environ.get("PA_FLOW_URL", "").strip()
PA_SECRET = os.environ.get("PA_SECRET", "").strip()
USE_PA = bool(PA_FLOW_URL)

META_TTL = 10.0  # giây — tránh gọi flow liên tục (hạn mức Power Automate)
_lock = threading.Lock()
_meta = {"at": 0.0, "mtime": 0.0}
_file = {"mtime": None, "bytes": None}


def source() -> str:
    return "SharePoint" if USE_PA else "Máy chủ"


def file_name() -> str:
    return PLAN_FILE_NAME if USE_PA else PLAN_XLSX.name


# ---------------- Power Automate ----------------
def _parse_time(s) -> float:
    if not s:
        return 0.0
    txt = str(s).strip().replace("Z", "+00:00")
    for t in (txt, txt[:19]):
        try:
            return datetime.fromisoformat(t).timestamp()
        except Exception:
            pass
    return 0.0


def _pa_call(action: str, extra: Dict = None, timeout: int = 60) -> Dict:
    body = {"secret": PA_SECRET, "action": action, "file": PLAN_FILE_NAME}
    body.update(extra or {})
    req = _ureq.Request(PA_FLOW_URL, data=json.dumps(body).encode("utf-8"), method="POST",
                        headers={"Content-Type": "application/json"})
    with _ureq.urlopen(req, timeout=timeout) as r:
        raw = r.read()
    data = json.loads(raw.decode("utf-8")) if raw else {}
    if isinstance(data, str):  # flow trả chuỗi JSON lồng
        data = json.loads(data)
    if isinstance(data, dict) and data.get("ok") is False:
        raise RuntimeError("Power Automate: " + str(data.get("error") or "lỗi không rõ"))
    return data if isinstance(data, dict) else {}


def _pa_mtime(force: bool = False) -> float:
    now = time.time()
    with _lock:
        if not force and _meta["at"] and now - _meta["at"] < META_TTL:
            return _meta["mtime"]
    d = _pa_call("meta")
    mt = _parse_time(d.get("mtime") or d.get("Modified"))
    with _lock:
        _meta.update(at=now, mtime=mt)
    return mt


def _pa_read() -> bytes:
    d = _pa_call("read")
    content = base64.b64decode(d.get("content") or "")
    if content[:2] != b"PK":  # flow mã hóa base64 2 lần
        try:
            again = base64.b64decode(content)
            if again[:2] == b"PK":
                content = again
        except Exception:
            pass
    if content[:2] != b"PK":
        raise ValueError("Flow trả về dữ liệu không phải file Excel.")
    return content


# ---------------- Đọc (có bộ nhớ đệm theo mtime) ----------------
def read() -> Tuple[bytes, float]:
    """(bytes .xlsx, mtime epoch)."""
    if USE_PA:
        mt = _pa_mtime()
        if _file["bytes"] is not None and _file["mtime"] == mt and mt:
            return _file["bytes"], mt
        content = _pa_read()
        _file.update(mtime=mt, bytes=content)
        return content, mt
    if not PLAN_XLSX.exists():
        raise FileNotFoundError(f"Không thấy file kế hoạch: {PLAN_XLSX.name}")
    mt = PLAN_XLSX.stat().st_mtime
    if _file["bytes"] is None or _file["mtime"] != mt:
        _file.update(mtime=mt, bytes=PLAN_XLSX.read_bytes())
    return _file["bytes"], mt


# ---------------- Ghi Thực tế ----------------
def _norm(s) -> str:
    s = unicodedata.normalize("NFD", str(s if s is not None else ""))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"[^a-z0-9]", "", s.lower())


THUCTE_ALIASES = ("thucte", "actual", "thuchien", "thuctehien", "dalam")


def _save_local(actuals: List[Dict]) -> Dict:
    """Giống /api/excel/save-actual của bản web: ghi ThucTe ở MỌI sheet có cột Part + ThucTe."""
    import openpyxl
    want = {_norm(a["part"]): a["actual"] for a in actuals}
    wb = openpyxl.load_workbook(PLAN_XLSX)
    updated, parts = 0, set()
    for ws in wb.worksheets:
        hr = pc = tc = None
        for r in range(1, min(6, ws.max_row or 1) + 1):
            cols = {c: _norm(ws.cell(row=r, column=c).value) for c in range(1, (ws.max_column or 1) + 1)}
            pc = next((c for c, v in cols.items() if v == "part"), None)
            if pc:
                hr, tc = r, next((c for c, v in cols.items() if v in THUCTE_ALIASES), None)
                break
        if not hr or not tc:
            continue
        for r in range(hr + 1, (ws.max_row or hr) + 1):
            pv = _norm(ws.cell(row=r, column=pc).value)
            if pv in want:
                ws.cell(row=r, column=tc, value=want[pv])
                updated += 1
                parts.add(pv)
    tmp = PLAN_XLSX.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    os.replace(tmp, PLAN_XLSX)
    return {"updated": updated, "parts": len(parts), "missing": len(want) - len(parts)}


def save_actuals(actuals: List[Dict]) -> Dict:
    """actuals: [{part, actual}] → ghi vào file kế hoạch (SharePoint hoặc đĩa)."""
    clean = []
    for a in actuals:
        try:
            v = max(0, int(round(float(a.get("actual") or 0))))
        except (TypeError, ValueError):
            continue
        p = str(a.get("part") or "").strip()
        if p:
            clean.append({"part": p, "actual": v})
    if not clean:
        return {"updated": 0, "parts": 0, "missing": 0}
    with _lock:
        if USE_PA:
            # Không gửi tên/ID Zalo lên flow — chỉ đánh dấu nguồn sửa.
            d = _pa_call("save_actual", {"email": "zalo-mini-app", "actuals": clean}, timeout=90)
            res = {"updated": int(d.get("updated") or 0), "parts": int(d.get("parts") or 0),
                   "missing": int(d.get("missing") or 0)}
            _meta["at"] = 0.0  # buộc đọc lại lần sau
        else:
            res = _save_local(clean)
        _file.update(mtime=None, bytes=None)
    return res


# ---------------- Ghi sheet KHSX_Dong (giải lại lịch) ----------------
def _save_khsx_local(headers: List, rows: List[List]) -> Dict:
    """Ghi lại sheet KHSX_Dong trên đĩa — giống /api/excel/save-khsx-dong của bản web."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = openpyxl.load_workbook(PLAN_XLSX)
    if "KHSX_Dong" in wb.sheetnames:
        del wb["KHSX_Dong"]
    idx = 1 if "KeHoachSanXuat" in wb.sheetnames else 0
    ws = wb.create_sheet(title="KHSX_Dong", index=idx)
    hdr_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    hdr_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    center = Alignment(horizontal="center", vertical="center")
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill, cell.font, cell.alignment = hdr_fill, hdr_font, center
    for ri, row in enumerate(rows, start=2):
        for c, val in enumerate(row, start=1):
            ws.cell(row=ri, column=c, value=val)
    tmp = PLAN_XLSX.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    os.replace(tmp, PLAN_XLSX)
    return {"updated": len(rows)}


def save_khsx(headers: List, rows: List[List]) -> Dict:
    """Ghi lại toàn bộ sheet KHSX_Dong (SharePoint qua action save_khsx, hoặc đĩa)."""
    with _lock:
        if USE_PA:
            # Không gửi tên/ID Zalo lên flow — chỉ đánh dấu nguồn sửa.
            d = _pa_call("save_khsx", {"email": "zalo-mini-app", "headers": headers, "rows": rows}, timeout=90)
            res = {"updated": int(d.get("updated") or len(rows))}
            _meta["at"] = 0.0  # buộc đọc lại lần sau
        else:
            res = _save_khsx_local(headers, rows)
        _file.update(mtime=None, bytes=None)
    return res


def open_workbook():
    import openpyxl
    content, mt = read()
    return openpyxl.load_workbook(io.BytesIO(content), read_only=True, data_only=True), mt
