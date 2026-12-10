# Soạn Hồ Sơ ĐKDN — Pháp Lý Doanh Nghiệp Việt Nam

Ứng dụng web tĩnh (100% chạy phía trình duyệt) hỗ trợ soạn bộ hồ sơ đăng ký doanh nghiệp nộp Phòng Đăng ký kinh doanh - Sở Tài chính từ các file Word mẫu (`.docx`).

## Bảo mật dữ liệu tuyệt đối
- Toàn bộ mã nguồn chạy trực tiếp trên trình duyệt của người truy cập, không có máy chủ backend.
- Thông tin khách hàng (số định danh cá nhân 12 số, địa chỉ, vốn góp, thành viên) và file Word mẫu chỉ lưu cục bộ trong trình duyệt (**IndexedDB**) hoặc **Chế độ chỉ lưu trong phiên (RAM)** — không bao giờ gửi dữ liệu ra ngoài.

## Hướng dẫn đưa lên GitHub và chạy online miễn phí (GitHub Pages)

1. Tạo một kho chứa (Repository) mới trên GitHub và đẩy toàn bộ thư mục dự án lên nhánh `main`.
2. Trên GitHub, vào **Settings** → **Pages**.
3. Ở mục **Build and deployment → Source**, chọn **GitHub Actions**.
4. Hệ thống sẽ tự động chạy workflow `.github/workflows/deploy.yml` để đóng gói và xuất bản trang web online sau khoảng 1 phút.

## Chạy cục bộ trên máy cá nhân (Windows / macOS)

1. Cài đặt [Node.js LTS](https://nodejs.org/).
2. Mở Terminal / Command Prompt tại thư mục dự án và chạy:

```bash
npm install
npm run dev
```

3. Mở trình duyệt tại `http://localhost:3000`.
