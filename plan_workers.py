"""Phân công Công nhân (Dual-Resource) — gộp lịch CP-SAT theo CÔNG NHÂN.

Lấy roster từ sheet CongNhan (plan.load) + lịch CP-SAT gần nhất (plan_calls._load_schedule)
để tính cho mỗi người: máy phụ trách, số lô, pcs, tổng giờ, % tải, việc đang làm, nhật ký.
Máy do nhiều người phụ trách → chia đều (fair-share) để tổng giờ không nhân đôi.
"""
from typing import Any, Dict, List, Optional

import plan
from plan_calls import (_anchor_date, _load_schedule, _real_clock,
                        _shift_start_min, _clock_label)

_LEVEL_RANK = {"bac3": 3, "bac2": 2, "bac1": 1}


def _lvl_key(level: str) -> str:
    import re
    return "bac" + (re.sub(r"\D", "", str(level or "")) or "0")


def _sched_index(sched: Dict[str, Any]):
    machines = sched.get("machines", [])
    mi_of = {name: i for i, name in enumerate(machines)}
    shift_code = {ms["mi"]: ms.get("code", "HC") for ms in sched.get("machineShifts", [])}
    date_labels = sched.get("dateLabels", [])
    anchor = _anchor_date(date_labels)

    by_mi: Dict[int, List[Dict[str, Any]]] = {}
    horizon = 1
    for iv in sched.get("intervals", []):
        mi = iv["mi"]
        ss = _shift_start_min(shift_code.get(mi, "HC"))
        rs = _real_clock(iv["start"], ss)
        re_ = _real_clock(iv["end"], ss)
        horizon = max(horizon, re_)
        by_mi.setdefault(mi, []).append({**iv, "_rs": rs, "_re": re_})
    return machines, mi_of, by_mi, horizon, date_labels, anchor


def worker_board() -> Dict[str, Any]:
    """Bảng công nhân: KPI tổng quan + từng thẻ công nhân."""
    d = plan.load()
    roster = d.get("workers", [])
    total = len(roster)
    sched = _load_schedule()

    if not sched:
        ws = [{
            "code": w["code"], "name": w["name"], "level": w["level"], "shift": w["shift"],
            "zone": w.get("zone", ""), "eff": w["eff"], "machines": w["machines"],
            "hours": 0.0, "load": 0.0, "lots": 0, "pcs": 0, "active": None,
        } for w in roster]
        return {"ready": False, "savedAt": None, "workers": ws,
                "kpi": {"total": total, "working": 0, "totalHours": 0.0, "avgLoad": 0.0}}

    machines, mi_of, by_mi, horizon, date_labels, anchor = _sched_index(sched)

    # Tổng hợp theo máy
    mbusy: Dict[int, float] = {}
    mlots: Dict[int, int] = {}
    mpcs: Dict[int, int] = {}
    mpart_pcs: Dict[int, Dict[str, int]] = {}
    for mi, ivs in by_mi.items():
        mbusy[mi] = sum(iv["end"] - iv["start"] for iv in ivs)
        mlots[mi] = len(ivs)
        mpcs[mi] = sum(iv.get("lotQty", 0) for iv in ivs)
        agg: Dict[str, int] = {}
        for iv in ivs:
            agg[iv["part"]] = agg.get(iv["part"], 0) + iv.get("lotQty", 0)
        mpart_pcs[mi] = agg

    # Số công nhân cùng phụ trách 1 máy (để chia đều)
    mw_count: Dict[str, int] = {}
    for w in roster:
        for mn in w["machines"]:
            if mn in mi_of:
                mw_count[mn] = mw_count.get(mn, 0) + 1

    out: List[Dict[str, Any]] = []
    tot_hours = round(sum(mbusy.values()) / 60, 1)
    for w in roster:
        my = [mn for mn in w["machines"] if mn in mi_of]
        wmin = wlots = wpcs = 0.0
        for mn in my:
            mi = mi_of[mn]
            share = mw_count.get(mn, 1) or 1
            wmin += mbusy.get(mi, 0) / share
            wlots += mlots.get(mi, 0) / share
            wpcs += mpcs.get(mi, 0) / share
        # Việc đang làm = máy phụ trách có nhiều pcs nhất
        active = None
        best_mi = None
        for mn in my:
            mi = mi_of[mn]
            if mpcs.get(mi, 0) > 0 and (best_mi is None or mpcs[mi] > mpcs[best_mi]):
                best_mi = mi
                best_mn = mn
        if best_mi is not None:
            agg = mpart_pcs.get(best_mi, {})
            top_part = max(agg, key=agg.get) if agg else ""
            active = {"machine": best_mn, "part": top_part}
        out.append({
            "code": w["code"], "name": w["name"], "level": w["level"], "shift": w["shift"],
            "zone": w.get("zone", ""), "eff": w["eff"], "machines": my or w["machines"],
            "hours": round(wmin / 60, 1), "load": round(wmin / horizon * 100, 1),
            "lots": round(wlots), "pcs": round(wpcs), "active": active,
        })

    # Sắp xếp: đang làm trước, rồi tải giảm dần, rồi bậc cao
    out.sort(key=lambda x: (0 if x["active"] else 1, -x["load"],
                            -_LEVEL_RANK.get(_lvl_key(x["level"]), 0)))
    working = sum(1 for x in out if x["active"])
    avg_load = round(sum(x["load"] for x in out) / total, 1) if total else 0.0
    return {"ready": True, "savedAt": sched.get("savedAt"), "workers": out,
            "kpi": {"total": total, "working": working,
                    "totalHours": tot_hours, "avgLoad": avg_load}}


def worker_log(code: str) -> Dict[str, Any]:
    """Nhật ký phân công chi tiết của 1 công nhân (các lô trên máy phụ trách)."""
    d = plan.load()
    sched = _load_schedule()
    w = next((x for x in d.get("workers", [])
              if (x["code"] and x["code"] == code) or x["name"] == code), None)
    if not w:
        return {"ok": False, "error": "Không thấy công nhân."}
    if not sched:
        return {"ok": True, "worker": {"code": w["code"], "name": w["name"]},
                "entries": [], "ready": False}

    machines, mi_of, by_mi, horizon, date_labels, anchor = _sched_index(sched)
    op_desc = sched.get("opDesc", {})
    my = [mn for mn in w["machines"] if mn in mi_of]
    rows = []
    for mn in my:
        for iv in by_mi.get(mi_of[mn], []):
            rows.append({**iv, "_m": mn})
    rows.sort(key=lambda r: r["_rs"])
    lot_ctr: Dict[str, int] = {}
    entries = []
    for iv in rows:
        lot_ctr[iv["part"]] = lot_ctr.get(iv["part"], 0) + 1
        dur = int(iv["end"] - iv["start"])
        entries.append({
            "start": _clock_label(iv["_rs"], date_labels, anchor),
            "end": _clock_label(iv["_re"], date_labels, anchor),
            "part": iv["part"], "lot": lot_ctr[iv["part"]], "seq": iv["seq"],
            "desc": op_desc.get(f"{iv['part']}|{iv['seq']}", "CĐ#" + str(iv["seq"])),
            "machine": iv["_m"], "pcs": iv.get("lotQty", 0), "dur": dur,
        })
    return {"ok": True, "ready": True,
            "worker": {"code": w["code"], "name": w["name"], "zone": w.get("zone", ""),
                       "level": w["level"], "shift": w["shift"]},
            "entries": entries}
