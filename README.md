# ASSY / AUTO Production Report (Google Sheets Backend)

Giao diện WebApp nhập liệu & báo cáo sản lượng ASSY / so sánh ASSY–AUTO theo phong cách `next.erp`.
**Toàn bộ dữ liệu sản xuất được lưu trên Google Sheets riêng của bạn** — kho mã nguồn này chỉ chứa giao diện HTML/CSS/JS và mẫu `Code.gs` (không chứa dữ liệu nhà máy).

## Đường dẫn
- Báo cáo: `index.html`
- Nhập sản lượng (dành cho support): `input.html`

## Cách kết nối Google Sheets (1 phút)
1. Mở Google Sheet của bạn → **Extensions (Tiện ích mở rộng) → Apps Script**.
2. Dán nội dung file [`Code.gs`](./Code.gs) vào `Code.gs` → nhấn `Ctrl+S`.
3. (Tùy chọn) Đặt `ACCESS_PIN = 'xxxx'` để bảo vệ khi ghi dữ liệu.
4. Chọn **Deploy → New deployment → Web app**:
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
   - Copy URL dạng `https://script.google.com/macros/s/.../exec`.
5. Dán URL đó vào nút **☁ Sheets** trên WebApp, **hoặc** điền vào `config.js` để mọi người mở link tự kết nối ngay.
   - Hoặc chia sẻ link kèm tham số: `https://<user>.github.io/<repo>/input.html?api=https://script.google.com/macros/s/.../exec`

## Quy ước màu ST %
- `< 50%`: **Đỏ**
- `50% – 60%`: **Cam**
- `> 60%`: **Xanh**
