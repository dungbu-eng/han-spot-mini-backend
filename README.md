# Backend Mini App "Hàn Spot" (Zalo) — chạy trên Koyeb

Backend FastAPI phục vụ Zalo Mini App "Hàn Spot": xác thực Zalo, phân quyền,
Tra cứu Part, Điều độ sản xuất (CP-SAT), AI.

Chạy bằng **Docker** (xem `Dockerfile`). Koyeb tự cấp biến `PORT`; `app.py`
lắng nghe `0.0.0.0:$PORT`. Health check: `/api/health`.

## Secrets (Koyeb → service → Environment variables, kiểu *Secret*)
| Tên | Bắt buộc | Ý nghĩa |
|---|---|---|
| `ROLE_MAP_JSON` | Nên có | Nội dung `role_map.json` (map Zalo ID → vai trò). Dán cả JSON. |
| `PA_FLOW_URL` | Cho Điều độ | URL trigger Power Automate (chứa `sig=`) để đọc/ghi SharePoint. |
| `PA_SECRET` | Cho Điều độ | Khóa kiểm tra của flow. |
| `GEMINI_API_KEY` | Cho AI | Khóa Google Gemini (tab AI). |

**KHÔNG** đặt `ALLOW_DEV_LOGIN`. **KHÔNG** cần đặt `PORT` (Koyeb tự cấp).

> Koyeb free: 1 app/tài khoản, ngủ sau ~60' không có traffic, thức dậy ~1–5 giây.
> Đĩa tạm: `last_schedule.json` / xác nhận gọi hàng mất khi ngủ/khởi động lại.
> Dữ liệu thật nằm ở SharePoint nên không sao.
