"""Giải lại lịch bằng CP-SAT NGAY TRONG Mini App (phần B của "Giải lại lịch").

Port từ bản web (assets/app.js):
  - build_model()   ~ parseWorkbook()        : Excel → model (máy, part, routing, ca, hạn)
  - _machine_shift()~ getMachineShiftInfo()   : mã Ca → độ dài ca + giờ nghỉ
  - compute_khsx()  ~ computeKHSXDongData()   : lịch đã giải → bảng số lượng theo ngày (chế độ auto_today)
Rồi gọi fjsp_solver.solve_fjsp() (bản sao OR-Tools) và ghi lại KHSX_Dong qua plan_store.

CP-SAT chạy tại máy chủ Mini App (không gọi /api/solve của Space vì endpoint đó khóa M365).
Giữ logic giống bản web để kết quả khớp; chỉ các thiết lập vốn lấy từ UI web (sublot, ca) dùng mặc định.
"""
import json
import os
import re
import time
import unicodedata
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

try:
    from zoneinfo import ZoneInfo
    _HANOI = ZoneInfo("Asia/Ho_Chi_Minh")
except Exception:  # pragma: no cover
    _HANOI = None

import plan_store

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
SUBLOT_DEFAULT = int(os.environ.get("SUBLOT_SIZE", "500") or "500")
TIME_LIMIT_DEFAULT = float(os.environ.get("SOLVE_TIME_LIMIT", "25") or "25")

# Lịch gọi hàng được tính từ lịch CP-SAT gần nhất → lưu cục bộ để tab "Gọi hàng tới từng máy" dùng.
SCHEDULE_FILE = Path(os.environ.get("SCHEDULE_FILE", str(Path(__file__).parent / "last_schedule.json")))


def _persist_schedule(schedule: Dict[str, Any], model: Dict[str, Any],
                      machine_shifts: List[Dict[str, Any]]) -> None:
    """Lưu lịch CP-SAT (gọn) để tính gọi hàng per-máy mà không phải giải lại."""
    parts = model.get("parts", [])
    first_op = {}
    op_desc = {}
    for p in parts:
        seqs = [o["seq"] for o in p.get("ops", [])]
        first_op[p["id"]] = min(seqs) if seqs else 1
        for o in p.get("ops", []):
            op_desc[f"{p['id']}|{o['seq']}"] = o.get("desc") or ("CĐ#" + str(o["seq"]))
    ivs = []
    for iv in schedule.get("intervals", []):
        if iv.get("mi") is None or not (iv.get("end", 0) > iv.get("start", 0)):
            continue
        ivs.append({
            "part": iv["part"], "mi": iv["mi"], "seq": iv["seq"],
            "start": int(iv["start"]), "end": int(iv["end"]),
            "lotQty": int(iv.get("lotQty") or 0), "isBatch": bool(iv.get("isBatch")),
        })
    data = {
        "savedAt": time.time(),
        "makespan": schedule.get("makespan", 0),
        "machines": model.get("machines", []),
        "machineShifts": [{"mi": ms.get("mi"), "code": ms.get("code")} for ms in machine_shifts],
        "machineZones": model.get("machineZones", []),
        "dateLabels": model.get("dateLabels", []),
        "firstOpSeq": first_op, "opDesc": op_desc, "intervals": ivs,
    }
    try:
        SCHEDULE_FILE.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass  # không chặn việc ghi KHSX nếu lưu lịch lỗi


# ---------------- tiện ích chuỗi (giống strip/col trong app.js) ----------------
def strip_key(v) -> str:
    """Bỏ dấu + ký tự không phải chữ/số, viết thường — giống strip() của bản web."""
    s = unicodedata.normalize("NFD", str(v if v is not None else ""))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"[^a-z0-9]", "", s.lower())


def _col(hdr: List, names: List[str]) -> int:
    """Chỉ số cột đầu tiên mà tên (đã strip) CHỨA một trong names (substring)."""
    keys = [strip_key(h) for h in hdr]
    for n in names:
        for i, k in enumerate(keys):
            if n in k:
                return i
    return -1


def _col_exact(hdr: List, names: List[str]) -> int:
    keys = [strip_key(h) for h in hdr]
    for n in names:
        for i, k in enumerate(keys):
            if k == n:
                return i
    return -1


def _num(v, default=0.0) -> float:
    try:
        if v is None or (isinstance(v, str) and v.strip() in ("", "-")):
            return default
        return float(str(v).replace(",", "").replace("%", "").strip())
    except Exception:
        return default


def _is_yes(v) -> bool:
    s = strip_key(v)
    return s in ("", "co", "yes", "true", "1", "x", "ok", "tuantu", "ordered")


def _fmt_excel_date(v) -> str:
    """Giá trị ô ngày → nhãn chuỗi 'DD-MMM' (giống formatExcelDateValue cho các dạng hay gặp)."""
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return f"{v.day:02d}-{MONTHS[v.month - 1]}"
    s = str(v).strip()
    m = re.match(r"^(\d{1,2})[-/ ]([A-Za-z]{3})", s)
    if m:
        return f"{int(m.group(1)):02d}-{m.group(2).title()}"
    return s


def _parse_dm(s: str) -> Optional[Tuple[int, int]]:
    """'06-Nov' / '6/11' → (day, month)."""
    if not s:
        return None
    m = re.match(r"(\d{1,2})[-/]([A-Za-z]{3}|\d{1,2})", str(s))
    if not m:
        return None
    day = int(m.group(1))
    mon_s = m.group(2).lower()
    if mon_s.isdigit():
        mon = int(mon_s)
    else:
        try:
            mon = [x.lower() for x in MONTHS].index(mon_s[:3]) + 1
        except ValueError:
            return None
    return (day, mon) if 1 <= mon <= 12 else None


def _hanoi_today() -> date:
    if _HANOI:
        return datetime.now(_HANOI).date()
    return date.today()


def _date_offset_minutes(date_str: str, date_labels: List[str], is_end: bool,
                         shift_length: int) -> Optional[int]:
    """Port convertDateStringToOffsetMinutes (các nhánh hay dùng: Nh, 48h, khớp cột ngày, DD-MMM, số)."""
    s = _fmt_excel_date(date_str)
    if not s:
        return None
    m = re.match(r"^N(\d+)\s+(\d{1,2}):(\d{2})$", s, re.I)
    if m:
        day, hh, mm = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return max(0, (day - 1) * 1440 + (hh * 60 + mm) - 480)
    m = re.match(r"^(\d+)\s*h$", s, re.I)
    if m:
        return int(m.group(1)) * 60
    clean = strip_key(s)
    if date_labels:
        for i, dh in enumerate(date_labels):
            if strip_key(dh) == clean:
                return i * 1440 + shift_length if is_end else i * 1440
        base = _parse_dm(date_labels[0])
        tgt = _parse_dm(s)
        if base and tgt:
            year = _hanoi_today().year
            diff = (date(year, tgt[1], tgt[0]) - date(year, base[1], base[0])).days
            return max(0, diff * 1440 + shift_length) if is_end else max(0, diff * 1440)
    try:
        val = float(s)
        if val > 0:
            return int(val)
    except (TypeError, ValueError):
        pass
    return None


# ---------------- Ca làm việc (port getMachineShiftInfo) ----------------
def _machine_shift(raw: str, broken_hint: bool = False) -> Dict[str, Any]:
    """Mã Ca (ô 'Ca' sheet May) → {code, shift_length, breaks, is_broken}."""
    s = strip_key(raw or "HC")
    if (broken_hint or s in ("off", "0") or any(k in s for k in
            ("hong", "dung", "baotri", "stop", "broken", "khoa"))):
        return {"code": "OFF", "shift_length": 0, "is_broken": True,
                "breaks": [{"start": 0, "end": 144000, "name": "Máy hỏng / Dừng hoạt động"}]}
    if any(k in s for k in ("247", "3ca", "allday", "lien", "24h")):
        return {"code": "ALL_DAY", "shift_length": 1440, "is_broken": False, "breaks": []}
    if "s1" in s and "s2" in s:
        return {"code": "S1_S2", "shift_length": 960, "is_broken": False, "breaks": [
            {"start": 210, "end": 220}, {"start": 360, "end": 405},
            {"start": 570, "end": 580}, {"start": 750, "end": 795}]}
    if "s6" in s and "s7" in s:
        return {"code": "S6_S7", "shift_length": 1440, "is_broken": False, "breaks": [
            {"start": 120, "end": 125}, {"start": 240, "end": 270}, {"start": 360, "end": 365},
            {"start": 480, "end": 510}, {"start": 600, "end": 605}, {"start": 720, "end": 730},
            {"start": 840, "end": 845}, {"start": 960, "end": 990}, {"start": 1080, "end": 1085},
            {"start": 1200, "end": 1230}, {"start": 1320, "end": 1325}]}
    if "s1" in s:
        return {"code": "S1", "shift_length": 480, "is_broken": False,
                "breaks": [{"start": 90, "end": 100}, {"start": 240, "end": 285}, {"start": 450, "end": 460}]}
    if "s2" in s:
        return {"code": "S2", "shift_length": 480, "is_broken": False,
                "breaks": [{"start": 90, "end": 100}, {"start": 240, "end": 285}, {"start": 450, "end": 460}]}
    if "s3" in s:
        return {"code": "S3", "shift_length": 480, "is_broken": False,
                "breaks": [{"start": 90, "end": 100}, {"start": 240, "end": 285}, {"start": 450, "end": 460}]}
    if "s6" in s:
        return {"code": "S6", "shift_length": 720, "is_broken": False,
                "breaks": [{"start": 120, "end": 150}, {"start": 360, "end": 390}]}
    if "s7" in s:
        return {"code": "S7", "shift_length": 720, "is_broken": False,
                "breaks": [{"start": 120, "end": 150}, {"start": 360, "end": 390}]}
    return {"code": "HC", "shift_length": 540, "is_broken": False,
            "breaks": [{"start": 90, "end": 100}, {"start": 240, "end": 285}, {"start": 450, "end": 460}]}


# ---------------- build_model (port parseWorkbook, trường hợp có DataSetting) ----------------
def _sheet_rows(ws) -> List[List]:
    return [list(r) for r in ws.iter_rows(values_only=True) if r and any(c is not None for c in r)]


def build_model(wb) -> Dict[str, Any]:
    names = {ws.title: ws for ws in wb.worksheets}

    def find(*subs):
        for nm in names:
            k = strip_key(nm)
            if any(sub in k for sub in subs):
                return nm
        return None

    m_sheet = find("may", "machine") or (list(names)[0] if names else None)
    ds_sheets = [nm for nm in names if any(x in strip_key(nm)
                 for x in ("datasetting", "setting", "thongso", "routing"))]
    kh_sheet = None
    for nm in names:
        k = strip_key(nm)
        if nm != m_sheet and nm not in ds_sheets and "khsxdong" not in k and any(
                x in k for x in ("kehoachsanxuat", "sanxuat", "kehoach", "plan")):
            kh_sheet = nm
            break

    # ---- Máy ----
    machines: List[str] = []
    machine_shifts_raw: List[str] = []
    machine_zones: List[str] = []
    machine_types: List[str] = []
    machine_broken: List[bool] = []
    if m_sheet:
        rows = _sheet_rows(names[m_sheet])
        if rows:
            hdr = rows[0]
            ci = _col(hdr, ["tenmay", "may", "machine", "ten"])
            ci = ci if ci >= 0 else 0
            cShift = _col(hdr, ["ca", "calamviec", "shift", "chedo"])
            cType = _col(hdr, ["kieumay", "loaimay", "type", "model", "kieu", "dongmay"])
            cZone = _col(hdr, ["khuvuc", "xuong", "phanxuong", "zone", "area"])
            cStatus = _col(hdr, ["trangthai", "status", "tinhtrang", "hoatdong"])
            for r in rows[1:]:
                v = r[ci] if ci < len(r) else None
                if v is None or not str(v).strip():
                    continue
                name = str(v).strip()
                sh_val = str(r[cShift]).strip() if cShift >= 0 and cShift < len(r) and r[cShift] else "HC"
                type_val = strip_key(r[cType]) if cType >= 0 and cType < len(r) and r[cType] else strip_key(name)
                zone_val = str(r[cZone]).strip() if cZone >= 0 and cZone < len(r) and r[cZone] else ""
                status_val = strip_key(r[cStatus]) if cStatus >= 0 and cStatus < len(r) and r[cStatus] else ""
                # Bỏ dòng khai báo KHO / WIP (không phải máy)
                if any(x in type_val for x in ("kho", "wip", "kehang", "staging", "supermarket", "linhkien")):
                    continue
                sh_norm = strip_key(sh_val)
                broken = (sh_norm in ("off", "0") or any(k in sh_norm for k in
                          ("hong", "dung", "baotri", "stop", "broken")) or
                          any(k in status_val for k in ("hong", "suco", "baotri", "broken", "stop", "dung", "off")))
                machines.append(name)
                machine_shifts_raw.append("OFF" if broken else sh_val)
                machine_broken.append(broken)
                # phân loại zone mặc định theo type (đủ cho gợi ý CN)
                if not zone_val:
                    if "lasertam" in type_val or "cattam" in type_val:
                        zone_val = "Khu Cắt Laser Tấm"
                    elif "laserong" in type_val or "catong" in type_val:
                        zone_val = "Khu Cắt Laser Ống"
                    elif "dap" in type_val or "press" in type_val or "stamp" in type_val:
                        zone_val = "Xưởng Dập"
                    elif "mag" in type_val or "robot" in type_val:
                        zone_val = "Xưởng Hàn MAG Robot"
                    else:
                        zone_val = "Xưởng Hàn Spot"
                machine_zones.append(zone_val)
                machine_types.append(type_val)

    mset = {strip_key(m) for m in machines}

    # ---- DataSetting → ops per part ----
    # ds_part[pid] = {"ordered": bool, "ops": {seq: {m: time}}}
    ds_part: Dict[str, Dict[str, Any]] = {}
    for sh_name in ds_sheets:
        rows = _sheet_rows(names[sh_name])
        if not rows:
            continue
        hdr = rows[0]
        cPart = _col(hdr, ["part", "sanpham", "ma"])
        cOp = _col(hdr, ["thaotac", "op", "buoc", "step", "seq", "congdoan"])
        cTime = _col(hdr, ["thoigian", "time", "giay", "phut", "duration", "tg"])
        cOrd = _col(hdr, ["trinhtu", "ordered", "thutu", "order"])
        cDesc = _col(hdr, ["hangmuc", "tencongdoan", "congdoan", "tenthaotac", "mota", "noidung"])
        if cPart < 0 or cTime < 0:
            continue
        # cột máy: header bắt đầu may/mach/spot/line hoặc m<digit>/l<digit>
        used = {cPart, cOp, cTime, cOrd}
        mcols = []
        for c, h in enumerate(hdr):
            if c in used:
                continue
            k = strip_key(h)
            if (k.startswith("may") or k.startswith("mach") or k.startswith("spot")
                    or re.match(r"^m\d+$", k) or k.startswith("line") or re.match(r"^l\d+", k)):
                mcols.append(c)
        if not mcols:
            ci = _col(hdr, ["may", "machine"])
            if ci >= 0:
                mcols.append(ci)
        if not mcols:
            continue
        for r in rows[1:]:
            if cPart >= len(r) or r[cPart] is None or not str(r[cPart]).strip():
                continue
            pid = str(r[cPart]).strip()
            tm = _num(r[cTime] if cTime < len(r) else None)
            if tm <= 0:
                continue
            seq = int(_num(r[cOp], 1)) if cOp >= 0 and cOp < len(r) else 1
            seq = seq if seq >= 1 else 1
            elig = []
            for mc in mcols:
                val = r[mc] if mc < len(r) else None
                if val is None or not str(val).strip():
                    continue
                for nm in re.split(r"[,/;+]", str(val).strip()):
                    nm = nm.strip()
                    if nm and nm not in elig:
                        elig.append(nm)
            if not elig:
                continue
            entry = ds_part.setdefault(pid, {"ordered": True, "ops": {}, "desc": {}})
            if cOrd >= 0 and cOrd < len(r):
                entry["ordered"] = _is_yes(r[cOrd])
            op = entry["ops"].setdefault(seq, {})
            for nm in elig:
                if nm not in op:
                    op[nm] = tm
            if seq not in entry["desc"]:
                dtxt = str(r[cDesc]).strip() if cDesc >= 0 and cDesc < len(r) and r[cDesc] is not None else ""
                # tránh lấy nhầm cột seq thuần số làm nhãn công đoạn
                if dtxt and not re.fullmatch(r"\d+(\.\d+)?", dtxt):
                    entry["desc"][seq] = dtxt

    def build_ops(entry) -> List[Dict[str, Any]]:
        ops = []
        gseq = 1
        descs = entry.get("desc") or {}
        for seq in sorted(entry["ops"].keys()):
            choices = [{"m": nm, "time": t} for nm, t in entry["ops"][seq].items()]
            desc = (descs.get(seq) or "").strip() or ("CĐ#" + str(gseq))
            ops.append({"seq": gseq, "wsTag": "_default_", "desc": desc, "choices": choices})
            gseq += 1
        return ops

    # ---- KeHoachSanXuat ----
    date_labels: List[str] = []
    plans: Dict[str, Dict[str, Any]] = {}
    shift_length = _machine_shift(machine_shifts_raw[0] if machine_shifts_raw else "HC")["shift_length"] or 540
    if kh_sheet:
        rows = _sheet_rows(names[kh_sheet])
        if rows:
            hdr = rows[0]
            kPart = _col(hdr, ["part", "sanpham", "ma"])
            kQty = _col(hdr, ["soluong", "qty", "quantity", "sl", "kehoach", "kh"])
            kAct = _col(hdr, ["thucte", "thuchien", "dasanxuat", "dalam", "actual", "tt"])
            kPri = _col(hdr, ["uutien", "priority", "capdo", "cap", "muc"])
            kStart = _col(hdr, ["batdau", "start", "ngaybatdau", "ngaybd"])
            kDue = _col(hdr, ["hangiao", "duedate", "deadline", "han", "ngaygiao"])
            kPack = _col(hdr, ["donggoi", "quycach", "packing", "pack"])
            kEff = _col(hdr, ["hieusuat", "hieuxuat", "efficiency", "eff"])
            date_cols = []
            for c, h in enumerate(hdr):
                lbl = _fmt_excel_date(h)
                if re.match(r"^\d{1,2}-[A-Za-z]{3}$", lbl) or re.match(r"^\d{1,2}/\d{1,2}", lbl):
                    date_cols.append((c, lbl))
            date_labels = [lbl for _, lbl in date_cols]
            for r in rows[1:]:
                if kPart < 0 or kPart >= len(r) or r[kPart] is None or not str(r[kPart]).strip():
                    continue
                pid = str(r[kPart]).strip()
                plan_q = max(0, round(_num(r[kQty]))) if kQty >= 0 and kQty < len(r) else 0
                act_q = max(0, round(_num(r[kAct]))) if kAct >= 0 and kAct < len(r) else 0
                pri = max(1, min(3, int(_num(r[kPri], 2)))) if kPri >= 0 and kPri < len(r) else 2
                s_start = _fmt_excel_date(r[kStart]) if kStart >= 0 and kStart < len(r) else ""
                s_due = _fmt_excel_date(r[kDue]) if kDue >= 0 and kDue < len(r) else ""
                pack = max(0, round(_num(r[kPack]))) if kPack >= 0 and kPack < len(r) else 0
                eff = _num(r[kEff], 1) if kEff >= 0 and kEff < len(r) else 1
                if eff <= 0:
                    eff = 1
                elif eff > 2:
                    eff = eff / 100
                eff = max(0.1, min(2, eff))
                daily = {}
                for c, lbl in date_cols:
                    val = _num(r[c]) if c < len(r) else 0
                    if val > 0:
                        daily[lbl] = val
                plans[pid] = {
                    "planQty": plan_q, "actualQty": act_q, "priority": pri,
                    "startDateStr": s_start, "dueDateStr": s_due,
                    "minStartTime": _date_offset_minutes(s_start, date_labels, False, shift_length) or 0,
                    "dueDate": _date_offset_minutes(s_due, date_labels, True, shift_length),
                    "pack": pack, "eff": eff, "daily": daily,
                }

    # ---- Ghép plan ∩ DataSetting ----
    parts: List[Dict[str, Any]] = []
    for pid, pl in plans.items():
        if pid not in ds_part:
            continue
        rem = max(0, pl["planQty"] - pl["actualQty"])
        parts.append({
            "id": pid, "planQty": pl["planQty"], "actualQty": pl["actualQty"], "qty": rem,
            "isDone": (pl["actualQty"] >= pl["planQty"] and pl["actualQty"] > 0),
            "ordered": ds_part[pid]["ordered"], "priority": pl["priority"],
            "startDate": pl["startDateStr"], "dueDate": pl["dueDate"], "dueDateStr": pl["dueDateStr"],
            "minStartTime": pl["minStartTime"], "pack": pl["pack"], "eff": pl["eff"],
            "daily": pl["daily"], "ops": build_ops(ds_part[pid]),
        })
    # part có trong DataSetting nhưng chưa có kế hoạch → SoLuong 0 (không xếp lịch)
    for pid, entry in ds_part.items():
        if pid not in plans:
            parts.append({
                "id": pid, "planQty": 0, "actualQty": 0, "qty": 0, "isDone": False,
                "ordered": entry["ordered"], "priority": 2, "startDate": "", "dueDate": None,
                "dueDateStr": "", "minStartTime": 0, "pack": 0, "eff": 1, "daily": {},
                "ops": build_ops(entry),
            })

    if not machines:
        machines = sorted({c["m"] for p in parts for o in p["ops"] for c in o["choices"]})
        machine_shifts_raw = ["HC"] * len(machines)
        machine_broken = [False] * len(machines)
        machine_zones = ["Xưởng Hàn Spot"] * len(machines)
        mset = {strip_key(m) for m in machines}
    else:
        # lọc choices về máy có trong sheet May
        for p in parts:
            for o in p["ops"]:
                o["choices"] = [c for c in o["choices"] if strip_key(c["m"]) in mset]

    if not parts:
        raise ValueError("Không đọc được part nào từ file Excel (cần KeHoachSanXuat + DataSetting).")

    # machine_shifts cho solver
    machine_shifts = []
    for i, nm in enumerate(machines):
        info = _machine_shift(machine_shifts_raw[i] if i < len(machine_shifts_raw) else "HC",
                              machine_broken[i] if i < len(machine_broken) else False)
        machine_shifts.append({"mi": i, "m": nm, "code": info["code"],
                               "shift_length": info["shift_length"], "breaks": info["breaks"],
                               "is_broken": info["is_broken"]})
    downtimes = [{"mi": i, "m": machines[i], "start": 0, "end": 144000, "reason": "Máy hỏng"}
                 for i, b in enumerate(machine_broken) if b]

    model = {
        "machines": machines, "parts": parts, "workers": [],
        "machineZones": machine_zones, "dateLabels": date_labels, "dsMode": "",
    }
    return {
        "model": model, "machine_shifts": machine_shifts, "downtimes": downtimes,
        "shift_length": shift_length, "date_labels": date_labels,
    }


# ---------------- Neo ngày hôm nay (port getTodayDayIndex) ----------------
def _today_day_index(date_labels: List[str], parts: List[Dict[str, Any]]) -> int:
    base = _parse_dm(date_labels[0]) if date_labels else None
    if not base:
        for p in parts:
            base = _parse_dm(_fmt_excel_date(p.get("startDate") or ""))
            if base:
                break
    if not base:
        return 0
    today = _hanoi_today()
    diff = (today - date(today.year, base[1], base[0])).days
    if diff <= 0 or diff > 90:
        return 0
    return diff


# ---------------- compute_khsx (port computeKHSXDongData, chế độ auto_today) ----------------
def compute_khsx(schedule: Dict[str, Any], model: Dict[str, Any]) -> Tuple[List[str], List[List[Any]], int]:
    parts = model["parts"]
    date_labels = list(model.get("dateLabels") or [])
    makespan = schedule.get("makespan", 0)
    max_day = -(-makespan // 1440) if makespan else 0          # ceil
    anchor = _today_day_index(date_labels, parts)

    # mở rộng cột ngày để phủ hết lịch + hạn giao muộn nhất + hôm nay
    base_dm = _parse_dm(date_labels[0]) if date_labels else None
    year = _hanoi_today().year
    base_date = date(year, base_dm[1], base_dm[0]) if base_dm else None
    max_due_idx = 0
    if base_date:
        for p in parts:
            dm = _parse_dm(_fmt_excel_date(p.get("dueDateStr") or ""))
            if dm:
                idx = (date(year, dm[1], dm[0]) - base_date).days
                max_due_idx = max(max_due_idx, idx)
    need = min(120, max(len(date_labels), 10, max_day, max_due_idx + 1, anchor + 2))
    while len(date_labels) < need:
        if base_date:
            from datetime import timedelta
            d = base_date + timedelta(days=len(date_labels))
            date_labels.append(f"{d.day:02d}-{MONTHS[d.month - 1]}")
        else:
            date_labels.append(f"Ngày {len(date_labels) + 1}")

    n = len(date_labels)
    safe_anchor = min(anchor, n - 1)

    # công đoạn cuối mỗi part (sản lượng tính tại đây)
    last_seq = {p["id"]: max((o["seq"] for o in p["ops"]), default=1) for p in parts}

    # gom interval theo (part, seq cuối)
    ivs_by_part: Dict[str, List[Dict[str, Any]]] = {}
    for iv in schedule.get("intervals", []):
        if iv.get("seq") == last_seq.get(iv.get("part")):
            ivs_by_part.setdefault(iv["part"], []).append(iv)

    headers = ["Part", "SoLuong", "ThucTe", "UuTien", "BatDau", "HanGiao"] + date_labels
    rows: List[List[Any]] = []
    for p in parts:
        plan_q = p.get("planQty", p.get("qty", 0))
        act_q = p.get("actualQty", 0)
        rem_q = max(0, plan_q - act_q)
        daily = [0] * n
        for iv in ivs_by_part.get(p["id"], []):
            q = iv.get("lotQty") or (iv.get("totalQty") or rem_q or 1 if iv.get("isBatch") else 1)
            st, et = iv["start"], iv["end"]
            dur = max(1, et - st)
            d_start, d_end = st // 1440, et // 1440
            if d_start == d_end:
                eff_d = max(safe_anchor, d_start)
                if eff_d < n:
                    daily[eff_d] += q
            else:
                assigned = 0
                for d in range(d_start, d_end + 1):
                    if d >= n:
                        continue
                    overlap = max(0, min(et, (d + 1) * 1440) - max(st, d * 1440))
                    if overlap <= 0:
                        continue
                    eff_d = max(safe_anchor, d)
                    if d == d_end:
                        q_d = max(0, q - assigned)
                    else:
                        q_d = round(q * overlap / dur)
                        assigned += q_d
                    if eff_d < n:
                        daily[eff_d] += q_d
        pr = re.sub(r"\D", "", str(p.get("priority") or "")) or "2"
        rows.append([p["id"], plan_q, act_q, int(pr),
                     _fmt_excel_date(p.get("startDate") or ""),
                     _fmt_excel_date(p.get("dueDateStr") or "")] + daily)
    return headers, rows, safe_anchor


# ---------------- điều phối: đọc → giải → chia ngày → ghi ----------------
def solve_and_save(time_limit: float = None) -> Dict[str, Any]:
    import fjsp_solver
    wb, _mt = plan_store.open_workbook()
    built = build_model(wb)
    model = built["model"]
    n_sched = sum(1 for p in model["parts"] if (p.get("qty") or 0) > 0)
    if n_sched == 0:
        raise ValueError("Không còn Part nào cần sản xuất (Thực tế đã đủ kế hoạch).")

    anchor_idx = _today_day_index(built["date_labels"], model["parts"])
    min_start = max(0, anchor_idx * 1440)      # auto_today: không xếp vào ngày đã qua
    schedule = fjsp_solver.solve_fjsp(
        model_data=model,
        time_limit=max(1.0, min(float(time_limit or TIME_LIMIT_DEFAULT), 120.0)),
        num_workers=8,
        breaks=[], downtimes=built["downtimes"], min_start_time=min_start,
        frozen_intervals=[], shift_length=built["shift_length"],
        sublot_size=SUBLOT_DEFAULT, machine_shifts=built["machine_shifts"],
    )
    headers, rows, anchor = compute_khsx(schedule, model)
    _persist_schedule(schedule, model, built["machine_shifts"])  # lưu lịch cho tab Gọi hàng
    res = plan_store.save_khsx(headers, rows)
    return {
        "updated": res.get("updated", len(rows)), "rows": len(rows), "scheduled": n_sched,
        "status": schedule.get("status"), "solver": schedule.get("solver"),
        "makespan": schedule.get("makespan"), "tardyUnits": schedule.get("tardyUnits"),
        "days": len(headers) - 6, "anchor": headers[6 + anchor] if 6 + anchor < len(headers) else None,
        "source": plan_store.source(),
    }
