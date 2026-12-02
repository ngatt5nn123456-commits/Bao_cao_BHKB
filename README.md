# Web App Tổng hợp Số liệu Quyết toán BHYT

Ứng dụng web tĩnh chạy trực tiếp trên trình duyệt (sử dụng `ExcelJS` để giữ nguyên định dạng `.xlsx`), hỗ trợ gộp nhiều file cơ sở vào `Bảng tổng hợp` theo nguyên tắc khớp mã CSKCB.

## Đưa lên GitHub & Vercel

1. Tạo repository mới trên GitHub (ví dụ: `bhyt-tong-hop-web`).
2. Kết nối và đẩy code từ thư mục `web_app`:
   ```bash
   git config user.name "Tên của bạn"
   git config user.email "email@cua-ban.com"
   git add .
   git commit -m "Initial commit: BHYT summary web app"
   git remote add origin https://github.com/<username>/<repo>.git
   git push -u origin main
   ```
3. Truy cập https://vercel.com/new → **Import** repository từ GitHub → **Deploy** (Framework Preset: `Other`, Root Directory: `./`).
