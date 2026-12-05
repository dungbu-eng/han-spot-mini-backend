"""Gọi Google Gemini cho tab AI của Mini App.

- Khóa API đọc từ biến môi trường GEMINI_API_KEY (đặt ở Secrets của máy chủ) — KHÔNG để trong app.
- Model: GEMINI_API_MODEL nếu có; không thì thử lần lượt danh sách dưới (hết hạn mức → model kế).
- Khóa gửi qua header x-goog-api-key (không nằm trên URL → không lọt vào log).
"""
import os
from typing import Dict, Optional

import httpx

API_BASE = "https://generativelanguage.googleapis.com/v1beta"
FALLBACK_MODELS = ["gemini-3.5-flash-lite", "gemini-3.8-flash", "gemini-3.6-flash", "gemini-flash-latest"]

SYSTEM_PROMPT = """Bạn là trợ lý AI điều hành sản xuất của Xưởng Hàn Spot, trả lời trong Zalo Mini App trên điện thoại.
- Trả lời bằng tiếng Việt, NGẮN GỌN (tối đa ~8 dòng), đúng trọng tâm câu hỏi; dùng gạch đầu dòng khi liệt kê.
- Chỉ dựa vào DỮ LIỆU KẾ HOẠCH được cung cấp; không bịa số. Thiếu dữ liệu thì nói rõ là không có.
- Mã Part viết nguyên văn. Đơn vị số lượng là pcs.
- Lời chào/cảm ơn: đáp 1 câu thân thiện, không báo cáo số liệu."""


def configured() -> bool:
    return bool(os.environ.get("GEMINI_API_KEY", "").strip())


async def ask(question: str, context: str) -> Dict[str, Optional[str]]:
    key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not key:
        return {"ok": False, "detail": "Máy chủ chưa cấu hình GEMINI_API_KEY (đặt trong Secrets)."}
    forced = os.environ.get("GEMINI_API_MODEL", "").strip()
    models = ([forced] if forced else []) + [m for m in FALLBACK_MODELS if m != forced]
    body = {
        "systemInstruction": {"parts": [{"text": SYSTEM_PROMPT}]},
        "contents": [{"role": "user", "parts": [{"text": f"DỮ LIỆU KẾ HOẠCH:\n{context}\n\nCÂU HỎI: {question}"}]}],
        "generationConfig": {"temperature": 0.3, "maxOutputTokens": 1024},
    }
    last = "Không gọi được Gemini."
    async with httpx.AsyncClient(timeout=45) as c:
        for m in models:
            try:
                r = await c.post(f"{API_BASE}/models/{m}:generateContent", json=body,
                                 headers={"x-goog-api-key": key, "Content-Type": "application/json"})
            except Exception as e:  # mạng lỗi → thử model kế
                last = f"Lỗi mạng khi gọi Gemini ({type(e).__name__})."
                continue
            if r.status_code in (400, 401, 403):
                return {"ok": False, "detail": "Khóa GEMINI_API_KEY không hợp lệ hoặc bị từ chối."}
            if r.status_code != 200:
                last = f"Gemini ({m}) trả HTTP {r.status_code}" + (" — hết hạn mức" if r.status_code == 429 else "")
                continue
            data = r.json()
            parts = (((data.get("candidates") or [{}])[0].get("content") or {}).get("parts") or [])
            text = "".join(p.get("text", "") for p in parts if not p.get("thought")).strip()
            if text:
                return {"ok": True, "model": m, "text": text}
            last = f"Gemini ({m}) trả lời rỗng."
    return {"ok": False, "detail": last}
