"""Backend riêng cho Zalo Mini App "Hàn Spot".

- Xác thực Zalo: nhận access token của Mini App → gọi Zalo Graph API lấy user id/name
  → tra role_map.json → trả vai trò + capabilities. (Đây là CỔNG PHÂN QUYỀN.)
- Phục vụ dữ liệu Module B (Hồ sơ): /api/parts đã LỌC tài liệu bảo mật theo quyền.
- Tách biệt với backend M365 (server.py) để không trộn 2 hệ đăng nhập.
"""
import json
import os
from pathlib import Path
from typing import Dict, List, Optional

import httpx
from fastapi import FastAPI, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

HERE = Path(__file__).parent
ROLE_MAP_FILE = HERE / "role_map.json"
PARTS_FILE = HERE / "parts.json"
# Yêu cầu xin quyền + kết quả phê duyệt. Chứa Zalo ID/tên người dùng → KHÔNG commit (.gitignore).
ACCESS_FILE = Path(os.environ.get("ACCESS_FILE", str(HERE / "access_requests.json")))
DEFAULT_ROLE = os.environ.get("DEFAULT_ROLE", "khach")
# Cho phép "danh tính DEV" (X-Dev-User / devUserId) để thử trên trình duyệt. TẮT khi deploy thật.
ALLOW_DEV_LOGIN = os.environ.get("ALLOW_DEV_LOGIN", "0") == "1"
APPROVED_ROLE = "dieu_do"  # vai trò được cấp khi quản trị duyệt → mở "Điều độ sản xuất"

# Khớp ma trận quyền ở frontend src/services/rbac.ts
ROLE_CAPS = {
    "admin": ["module.dieudo", "dieudo.edit", "ai.use", "module.hoso",
              "hoso.viewPublic", "hoso.viewConfidential", "hoso.viewDefect", "admin.manage"],
    "dieu_do": ["module.dieudo", "dieudo.edit", "ai.use", "module.hoso",
                "hoso.viewPublic", "hoso.viewDefect"],
    "qa": ["ai.use", "module.hoso", "hoso.viewPublic", "hoso.viewConfidential", "hoso.viewDefect"],
    "ky_thuat": ["module.hoso", "hoso.viewPublic", "hoso.viewDefect"],
    "khach": ["module.hoso", "hoso.viewPublic"],
}

app = FastAPI(title="Han Spot Mini App Backend")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],            # dev; khi deploy có thể giới hạn origin Mini App
    allow_methods=["*"],
    allow_headers=["*"],
)


def _load_role_map() -> dict:
    # Ưu tiên biến môi trường ROLE_MAP_JSON (dùng khi deploy để KHÔNG đưa ID Zalo
    # thật vào repo/Space công khai); nếu không có thì đọc role_map.json cục bộ.
    env = os.environ.get("ROLE_MAP_JSON", "").strip()
    if env:
        try:
            return json.loads(env)
        except Exception:
            pass
    try:
        return json.loads(ROLE_MAP_FILE.read_text("utf-8"))
    except Exception:
        return {"_default": [DEFAULT_ROLE]}


def caps_of(roles: List[str]) -> List[str]:
    s = set()
    for r in roles:
        s.update(ROLE_CAPS.get(r, []))
    return sorted(s)


async def zalo_me(access_token: str) -> dict:
    """Lấy thông tin user Zalo từ access token của Mini App."""
    try:
        async with httpx.AsyncClient(timeout=10) as c:
            r = await c.get(
                "https://graph.zalo.me/v2.0/me",
                params={"access_token": access_token, "fields": "id,name"},
            )
            return r.json()
    except Exception as e:  # noqa
        return {"error": str(e)}


def _load_access() -> dict:
    try:
        return json.loads(ACCESS_FILE.read_text("utf-8"))
    except Exception:
        return {}


def _save_access(d: dict) -> None:
    ACCESS_FILE.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding="utf-8")


def _roles_for_uid(uid: Optional[str]) -> List[str]:
    rm = _load_role_map()
    roles = list(rm.get(uid) or []) if uid else []
    if not roles:
        roles = list(rm.get("_default", [DEFAULT_ROLE]))
    # Người đã được quản trị duyệt → thêm vai trò Điều độ
    if uid and _load_access().get(uid, {}).get("status") == "approved" and APPROVED_ROLE not in roles:
        roles = [r for r in roles if r != "khach"] + [APPROVED_ROLE]
    return roles


class AuthBody(BaseModel):
    accessToken: Optional[str] = None
    devUserId: Optional[str] = None   # CHỈ khi ALLOW_DEV_LOGIN=1 (thử trên trình duyệt)


@app.get("/api/health")
def health():
    return {"ok": True, "service": "han-spot-mini-backend", "devLogin": ALLOW_DEV_LOGIN}


async def _identity(token: str = "", dev: str = "") -> tuple:
    """(uid, name) từ access token Zalo; nếu không có và cho phép DEV thì từ id DEV."""
    if token:
        d = await zalo_me(token)
        uid = str(d.get("id") or "") or None
        if uid:
            return uid, d.get("name") or "Người dùng Zalo"
    if ALLOW_DEV_LOGIN and dev:
        return dev, "DEV " + dev
    return None, "Khách"


async def _identity_from_request(request: Request) -> tuple:
    auth = request.headers.get("authorization", "")
    token = auth[7:] if auth.lower().startswith("bearer ") else ""
    return await _identity(token, request.headers.get("x-dev-user", ""))


@app.post("/api/auth/zalo")
async def auth_zalo(body: AuthBody):
    uid, name = await _identity(body.accessToken or "", body.devUserId or "")
    roles = _roles_for_uid(uid)
    return {"userId": uid, "name": name, "roles": roles, "capabilities": caps_of(roles)}


async def _roles_from_request(request: Request) -> List[str]:
    uid, _ = await _identity_from_request(request)
    return _roles_for_uid(uid)


# ---------------- Xin quyền & phê duyệt "Điều độ sản xuất" ----------------
class AccessReq(BaseModel):
    loginCode: str


class AccessDecision(BaseModel):
    userId: str
    approve: bool


def _now() -> str:
    from datetime import datetime
    return datetime.now().strftime("%Y-%m-%d %H:%M")


@app.get("/api/access/me")
async def access_me(request: Request):
    uid, name = await _identity_from_request(request)
    rec = _load_access().get(uid or "", {}) if uid else {}
    return {"userId": uid, "name": name, "status": rec.get("status", "none"),
            "loginCode": rec.get("loginCode", ""), "requestedAt": rec.get("requestedAt", "")}


@app.post("/api/access/request")
async def access_request(body: AccessReq, request: Request):
    uid, name = await _identity_from_request(request)
    if not uid:
        raise HTTPException(401, "Cần mở ứng dụng trong Zalo để gửi yêu cầu.")
    code = (body.loginCode or "").strip()[:40]
    if not code:
        raise HTTPException(400, "Chưa nhập mã đăng nhập.")
    data = _load_access()
    rec = data.get(uid, {})
    if rec.get("status") != "approved":
        rec.update({"userId": uid, "name": name, "loginCode": code, "status": "pending",
                    "requestedAt": _now(), "decidedAt": ""})
        data[uid] = rec
        _save_access(data)
    return {"status": rec["status"], "loginCode": rec.get("loginCode", code)}


async def _require_admin(request: Request):
    uid, _ = await _identity_from_request(request)
    if "admin.manage" not in caps_of(_roles_for_uid(uid)):
        raise HTTPException(403, "Chỉ quản trị mới được phê duyệt.")


@app.get("/api/access/requests")
async def access_list(request: Request):
    await _require_admin(request)
    order = {"pending": 0, "approved": 1, "rejected": 2}
    items = list(_load_access().values())
    items.sort(key=lambda r: (order.get(r.get("status"), 9), r.get("requestedAt", "")), reverse=False)
    return items


@app.post("/api/access/decide")
async def access_decide(body: AccessDecision, request: Request):
    await _require_admin(request)
    data = _load_access()
    rec = data.get(body.userId)
    if not rec:
        raise HTTPException(404, "Không tìm thấy yêu cầu.")
    rec["status"] = "approved" if body.approve else "rejected"
    rec["decidedAt"] = _now()
    _save_access(data)
    return rec


@app.get("/api/parts")
async def parts(request: Request):
    """Danh sách Part + cây hồ sơ, ĐÃ lọc tài liệu bảo mật theo quyền người gọi."""
    roles = await _roles_from_request(request)
    caps = set(caps_of(roles))
    can_conf = "hoso.viewConfidential" in caps
    try:
        data = json.loads(PARTS_FILE.read_text("utf-8"))
    except Exception:
        data = []
    def _filter(nodes):
        # Đệ quy cả cây P → D → hồ sơ. Không gửi URL ảnh mục bảo mật cho người không đủ quyền.
        res = []
        for c in nodes or []:
            cc = dict(c)
            if cc.get("isConfidential") and not can_conf:
                cc["image"] = ""
                cc["locked"] = True
            if cc.get("children"):
                cc["children"] = _filter(cc["children"])
            res.append(cc)
        return res

    out = []
    for p in data:
        pp = dict(p)
        if pp.get("isConfidential") and not can_conf:
            pp["image"] = ""
            pp["locked"] = True
        pp["children"] = _filter(p.get("children", []))
        out.append(pp)
    return out


# ---------------- Điều độ sản xuất: KHSX / Gọi hàng / Phân công / AI ----------------
import time  # noqa: E402
from collections import defaultdict, deque  # noqa: E402

import gemini_ai  # noqa: E402
import plan  # noqa: E402


async def _require_cap(request: Request, cap: str) -> str:
    uid, _ = await _identity_from_request(request)
    if cap not in caps_of(_roles_for_uid(uid)):
        raise HTTPException(403, "Chưa được phê duyệt quyền Điều độ sản xuất.")
    return uid or "anon"


def _plan_call(fn, *a):
    try:
        return fn(*a)
    except FileNotFoundError as e:
        raise HTTPException(404, str(e))
    except ValueError as e:
        raise HTTPException(422, str(e))
    except Exception as e:  # lỗi mạng / Power Automate
        print("[plan] loi kho ke hoach:", type(e).__name__, e)
        raise HTTPException(502, "Không kết nối được file kế hoạch trên SharePoint. Thử lại sau.")


@app.get("/api/plan/khsx")
async def plan_khsx(request: Request):
    await _require_cap(request, "module.dieudo")
    return _plan_call(plan.khsx)


class ActualItem(BaseModel):
    part: str
    actual: int


class ActualBody(BaseModel):
    actuals: List[ActualItem]


@app.post("/api/plan/actual")
async def plan_actual(body: ActualBody, request: Request):
    """Sửa số Thực tế đã làm → ghi cột ThucTe của file kế hoạch (SharePoint), giống bản web."""
    await _require_cap(request, "dieudo.edit")
    if not body.actuals or len(body.actuals) > 200:
        raise HTTPException(400, "Danh sách Thực tế không hợp lệ.")
    known = {r["part"] for r in _plan_call(plan.khsx)["rows"]}
    items = [{"part": a.part.strip(), "actual": max(0, min(int(a.actual), 10_000_000))}
             for a in body.actuals if a.part.strip() in known]
    if not items:
        raise HTTPException(404, "Không thấy mã Part trong kế hoạch.")
    res = _plan_call(plan.save_actuals, items)
    return {**res, "source": plan.plan_store.source()}


class SolveBody(BaseModel):
    cpsat: bool = False               # True = tối ưu lại máy bằng CP-SAT; False = chỉ dồn theo Thực tế
    timeLimit: Optional[float] = None  # giới hạn thời gian CP-SAT (giây)


@app.post("/api/plan/solve")
async def plan_solve(request: Request, body: SolveBody = SolveBody()):
    """Giải lại lịch rồi ghi lại KHSX_Dong. Hai chế độ (đều cần quyền sửa Điều độ):
    - mặc định (cpsat=False): dồn nhanh theo Thực tế — giữ tỷ lệ ngày, trừ Thực tế, dồn quá hạn về hôm nay.
    - cpsat=True: tối ưu lại máy & chia ngày bằng OR-Tools CP-SAT (chạy tại máy chủ Mini App, lâu hơn)."""
    await _require_cap(request, "dieudo.edit")
    if body.cpsat:
        from fastapi.concurrency import run_in_threadpool
        return await run_in_threadpool(_plan_call, plan.solve_cpsat, body.timeLimit)
    return _plan_call(plan.resolve_khsx)


@app.get("/api/plan/wip")
async def plan_wip(request: Request, day: Optional[str] = None):
    await _require_cap(request, "module.dieudo")
    try:
        tree = json.loads(PARTS_FILE.read_text("utf-8"))
    except Exception:
        tree = []
    return _plan_call(plan.wip, tree, day)


@app.get("/api/plan/workers")
async def plan_workers(request: Request, day: Optional[str] = None):
    await _require_cap(request, "module.dieudo")
    return _plan_call(plan.workers, day)


@app.get("/api/plan/calls")
async def plan_calls(request: Request, day: Optional[str] = None):
    """Gọi hàng tới từng máy (tính từ lịch CP-SAT đã lưu). Cần quyền xem Điều độ."""
    await _require_cap(request, "module.dieudo")
    import plan_calls as pc
    return pc.machine_calls(day)


@app.get("/api/plan/workerboard")
async def plan_workerboard(request: Request):
    """Bảng phân công theo công nhân (giờ, tải, việc). Cần quyền xem Điều độ."""
    await _require_cap(request, "module.dieudo")
    import plan_workers as pw
    return _plan_call(pw.worker_board)


@app.get("/api/plan/worker/log")
async def plan_worker_log(request: Request, code: str):
    """Nhật ký phân công chi tiết của 1 công nhân. Cần quyền xem Điều độ."""
    await _require_cap(request, "module.dieudo")
    import plan_workers as pw
    r = _plan_call(pw.worker_log, code)
    if not r.get("ok"):
        raise HTTPException(404, r.get("error") or "Không thấy công nhân")
    return r


class ConfirmBody(BaseModel):
    key: str
    qty: int = 0
    undo: bool = False


@app.post("/api/plan/call/confirm")
async def plan_call_confirm(body: ConfirmBody, request: Request):
    """Bật/tắt xác nhận một đợt gọi hàng. Cần quyền sửa Điều độ."""
    await _require_cap(request, "dieudo.edit")
    import plan_calls as pc
    r = pc.confirm_wave(body.key, body.qty, body.undo)
    if not r.get("ok"):
        raise HTTPException(400, r.get("error") or "Không xác nhận được")
    return r


class AIAsk(BaseModel):
    question: str
    day: Optional[str] = None


_ai_hits: Dict[str, deque] = defaultdict(deque)
AI_LIMIT, AI_WINDOW = 20, 600  # tối đa 20 câu / 10 phút / người → giữ hạn mức Gemini


@app.get("/api/ai/status")
async def ai_status(request: Request):
    await _require_cap(request, "ai.use")
    return {"configured": gemini_ai.configured()}


@app.post("/api/ai/ask")
async def ai_ask(body: AIAsk, request: Request):
    uid = await _require_cap(request, "ai.use")
    q = (body.question or "").strip()
    if not q:
        raise HTTPException(400, "Chưa nhập câu hỏi.")
    if len(q) > 1000:
        raise HTTPException(413, "Câu hỏi quá dài (tối đa 1000 ký tự).")
    now, hits = time.time(), _ai_hits[uid]
    while hits and now - hits[0] > AI_WINDOW:
        hits.popleft()
    if len(hits) >= AI_LIMIT:
        raise HTTPException(429, "Hỏi quá nhanh — đợi vài phút rồi hỏi tiếp.")
    hits.append(now)
    try:
        ctx = plan.ai_context(body.day)
    except Exception as e:
        ctx = f"(Không đọc được file kế hoạch: {e})"
    return await gemini_ai.ask(q, ctx)


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=int(os.environ.get("PORT", "8000")))
