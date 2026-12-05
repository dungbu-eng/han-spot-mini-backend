"""Gọi hàng & Cấp phôi — tính từ lịch CP-SAT đã lưu (plan_solve.SCHEDULE_FILE).

Port logic "Gọi hàng tới từng máy" của bản web (assets/app.js):
  - realClock()        : phút nội bộ bộ giải (ca từ 00:00) → GIỜ ĐỒNG HỒ THẬT theo ca của máy.
  - wipWaveSchedule()  : chia lô theo Buffer mỗi máy → các đợt gọi, giờ gọi muộn nhất = cần - lead.
Trạng thái "Xác nhận đợt" lưu cục bộ (call_confirms.json) theo chữ ký lịch.
"""
import json
import os
import time
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from plan_solve import MONTHS, SCHEDULE_FILE, _parse_dm, _hanoi_today

CONFIRM_FILE = Path(os.environ.get("CALL_CONFIRM_FILE", str(Path(__file__).parent / "call_confirms.json")))
BUFFER_DEFAULT = int(os.environ.get("WIP_MACHINE_BUFFER", "1000") or "1000")
LEAD_DEFAULT = int(os.environ.get("WIP_LEAD", "60") or "60")

# Giờ vào ca (phút trong ngày) theo mã Ca — khớp getMachineShiftInfo() bản web.
_SHIFT_START = {
    "HC": 480, "S1": 360, "S2": 840, "S3": 1320, "S6": 360, "S7": 1080,
    "S1_S2": 360, "S6_S7": 0, "ALL_DAY": 0, "OFF": 0,
}


def _shift_start_min(code: str) -> int:
    return _SHIFT_START.get((code or "HC").upper(), 480)


def _real_clock(start: int, shift_start: int) -> int:
    """Bộ giải xếp việc trong [0, shift_length] từ nửa đêm & bỏ qua giờ vào ca → cộng lại."""
    day_idx = start // 1440
    within = start - day_idx * 1440
    return day_idx * 1440 + shift_start + within


def _load_schedule() -> Optional[Dict[str, Any]]:
    try:
        return json.loads(SCHEDULE_FILE.read_text(encoding="utf-8"))
    except Exception:
        return None


def _load_confirms() -> Dict[str, Any]:
    try:
        return json.loads(CONFIRM_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _save_confirms(d: Dict[str, Any]) -> None:
    try:
        CONFIRM_FILE.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


def _plan_key(sched: Dict[str, Any]) -> str:
    """Chữ ký lịch: đổi lịch → xác nhận cũ không áp nhầm."""
    ivs = sched.get("intervals", [])
    tp = sum(iv.get("lotQty", 0) for iv in ivs)
    labels = sched.get("dateLabels") or []
    return "|".join(str(x) for x in [labels[0] if labels else "d",
                     len(sched.get("machines", [])), round(sched.get("makespan", 0)), len(ivs), tp])


def _anchor_date(date_labels: List[str]) -> Optional[date]:
    dm = _parse_dm(date_labels[0]) if date_labels else None
    if not dm:
        return None
    return date(_hanoi_today().year, dm[1], dm[0])


def _day_label(idx: int, date_labels: List[str], anchor: Optional[date]) -> str:
    if 0 <= idx < len(date_labels):
        return date_labels[idx]
    if anchor:
        d = anchor + timedelta(days=idx)
        return f"{d.day:02d}-{MONTHS[d.month - 1]}"
    return f"Ngày {idx + 1}"


def _clock_label(minute: int, date_labels: List[str], anchor: Optional[date]) -> str:
    """Phút timeline → 'DD-Mmm HH:MM'."""
    idx = minute // 1440
    within = minute - idx * 1440
    hh, mm = within // 60, within % 60
    return f"{_day_label(idx, date_labels, anchor)} {hh:02d}:{mm:02d}"


def _wave_schedule(lots: List[Dict[str, Any]], capacity: int, total: int, lead: int) -> List[Dict[str, Any]]:
    """Port wipWaveSchedule: chia lô theo sức chứa (buffer) → [{wave, need, call, pcs}]."""
    sorted_lots = sorted(lots, key=lambda x: x["_rs"])
    first_need = sorted_lots[0]["_rs"] if sorted_lots else 0
    if not capacity or capacity <= 0:
        return [{"wave": 1, "need": first_need, "call": max(0, first_need - lead), "pcs": total}]
    waves: List[Dict[str, Any]] = []
    cum = 0
    for iv in sorted_lots:
        cum += iv.get("lotQty", 0)
        nw = -(-cum // capacity)  # ceil
        while len(waves) < nw:
            need = iv["_rs"]
            waves.append({"wave": len(waves) + 1, "need": need, "call": max(0, need - lead), "pcs": 0})
    for w in range(len(waves)):
        waves[w]["pcs"] = min(capacity, max(0, total - w * capacity))
    return waves or [{"wave": 1, "need": first_need, "call": max(0, first_need - lead), "pcs": total}]


def machine_calls(day: Optional[str] = None, buffer: Optional[int] = None,
                  lead: Optional[int] = None) -> Dict[str, Any]:
    """Gọi hàng tới từng máy, gộp theo (ngày × máy), kèm các đợt gọi & trạng thái xác nhận."""
    sched = _load_schedule()
    buf = BUFFER_DEFAULT if buffer is None else max(0, int(buffer))
    ld = LEAD_DEFAULT if lead is None else max(0, int(lead))
    if not sched:
        return {"ready": False, "days": [], "calls": [], "buffer": buf, "lead": ld,
                "anchorDate": None, "savedAt": None}

    machines = sched.get("machines", [])
    date_labels = sched.get("dateLabels", [])
    anchor = _anchor_date(date_labels)
    shift_code = {ms["mi"]: ms.get("code", "HC") for ms in sched.get("machineShifts", [])}
    first_op = sched.get("firstOpSeq", {})
    op_desc = sched.get("opDesc", {})
    confirms_all = _load_confirms()
    key = _plan_key(sched)
    confirms = confirms_all.get(key, {})

    # Gắn giờ thật + phân loại công đoạn đầu (xuất kho) / chuyển tiếp
    ivs = []
    for iv in sched.get("intervals", []):
        mi = iv["mi"]
        ss = _shift_start_min(shift_code.get(mi, "HC"))
        rs = _real_clock(iv["start"], ss)
        is_first = iv["seq"] == first_op.get(iv["part"], 1)
        ivs.append({**iv, "_rs": rs, "_first": is_first,
                    "_desc": op_desc.get(f"{iv['part']}|{iv['seq']}", "CĐ#" + str(iv["seq"]))})

    # Gộp theo (ngày × máy)
    cells: Dict[str, Dict[str, Any]] = {}
    for iv in ivs:
        d = iv["_rs"] // 1440
        k = f"{d}|{iv['mi']}"
        o = cells.setdefault(k, {"day": d, "mi": iv["mi"], "pcs": 0, "rawPcs": 0, "transPcs": 0,
                                 "parts": set(), "opDescs": set(), "ivs": []})
        q = iv.get("lotQty", 0)
        o["pcs"] += q
        if iv["_first"]:
            o["rawPcs"] += q
        else:
            o["transPcs"] += q
        o["parts"].add(iv["part"])
        o["opDescs"].add(iv["_desc"])
        o["ivs"].append(iv)

    calls = []
    day_set = set()
    for o in cells.values():
        waves = _wave_schedule(o["ivs"], buf, o["pcs"], ld)
        mi = o["mi"]
        mname = machines[mi] if mi < len(machines) else ("Máy " + str(mi))
        code = shift_code.get(mi, "HC")
        dlabel = _day_label(o["day"], date_labels, anchor)
        day_set.add(dlabel)
        wlist = []
        for w in waves:
            ckey = f"M|{o['day']}|{mi}|{w['wave']}"
            cf = confirms.get(ckey)
            wlist.append({
                "wave": w["wave"], "pcs": w["pcs"],
                "callMin": w["call"], "needMin": w["need"],
                "callLabel": _clock_label(w["call"], date_labels, anchor),
                "needLabel": _clock_label(w["need"], date_labels, anchor),
                "confirmKey": ckey,
                "confirmedAt": cf.get("at") if cf else None,
            })
        calls.append({
            "id": f"{o['day']}|{mi}", "machine": mname, "shift": code,
            "day": dlabel, "dayIndex": o["day"],
            "parts": sorted(o["parts"]), "opDescs": sorted(o["opDescs"]),
            "pcs": o["pcs"], "rawPcs": o["rawPcs"], "transPcs": o["transPcs"],
            "fromStock": o["rawPcs"] > 0 and o["transPcs"] == 0,
            "buffer": buf, "waves": wlist,
            "firstCallMin": waves[0]["call"], "nWaves": len(waves),
        })
    calls.sort(key=lambda c: (c["firstCallMin"], c["dayIndex"], c["machine"]))

    # Danh sách ngày có gọi hàng (giữ thứ tự theo timeline)
    days = sorted(day_set, key=lambda lbl: next((c["dayIndex"] for c in calls if c["day"] == lbl), 999))
    if day:
        calls = [c for c in calls if c["day"] == day]

    return {"ready": True, "days": days, "calls": calls, "buffer": buf, "lead": ld,
            "anchorDate": anchor.isoformat() if anchor else None,
            "savedAt": sched.get("savedAt"), "planKey": key}


def confirm_wave(confirm_key: str, qty: int = 0, undo: bool = False) -> Dict[str, Any]:
    """Bật/tắt xác nhận một đợt gọi (lưu theo chữ ký lịch hiện tại)."""
    sched = _load_schedule()
    if not sched:
        return {"ok": False, "error": "Chưa có lịch — bấm Tối ưu lại máy (CP-SAT) trước."}
    key = _plan_key(sched)
    allc = _load_confirms()
    cur = allc.setdefault(key, {})
    if undo or confirm_key in cur:
        cur.pop(confirm_key, None)
        state = None
    else:
        now = datetime.now().strftime("%H:%M")
        cur[confirm_key] = {"at": now, "qty": int(qty or 0), "ts": time.time()}
        state = cur[confirm_key]
    _save_confirms(allc)
    return {"ok": True, "confirmed": state}
