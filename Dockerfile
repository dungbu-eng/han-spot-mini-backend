# Backend Mini App "Hàn Spot" (FastAPI + CP-SAT) — chạy bằng Docker.
# Dùng cho Koyeb / Render / bất kỳ host Docker nào: app.py lắng nghe 0.0.0.0:$PORT.
# Host (Koyeb/Render) tự cấp biến PORT; nếu không có thì mặc định 8000.
FROM python:3.11-slim

WORKDIR /app

# Cài thư viện trước (tận dụng cache layer)
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# CHỈ copy mã nguồn + dữ liệu Part chuẩn. KHÔNG copy .xlsx, Du An/, role_map.json,
# hay các file dữ liệu/bí mật (xem .dockerignore). role_map nạp qua Secret ROLE_MAP_JSON.
COPY *.py ./
COPY parts.json ./

EXPOSE 8000

# app.py đọc $PORT (mặc định 8000) và chạy uvicorn host 0.0.0.0
CMD ["python", "app.py"]
