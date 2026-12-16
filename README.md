# Hệ Thống Quản Lý An Lộc Phát

Tool quản lý báo giá → thiết kế → sản xuất → giao hàng → công nợ → hoàn thành,
hợp đồng trọn bộ 5 văn bản, báo giá cạnh tranh, khách thêm, sổ quỹ và báo cáo.
Dữ liệu lưu trên Google Sheets (giữ nguyên sheet và dữ liệu hiện có).

## Cấu trúc

```
app.py                  # điểm vào (Streamlit Cloud main file)
requirements.txt
.streamlit/config.toml  # giao diện
core/
  config.py             # hồ sơ công ty, vai trò, phân quyền
  utils.py              # số tiền, đọc tiền bằng chữ, làm tròn giá cạnh tranh
  db.py                 # lớp dữ liệu Google Sheets + nhật ký thao tác
  auth.py               # đăng nhập, băm mật khẩu, quản lý tài khoản
  pdf_gen.py            # PDF báo giá / phiếu giao hàng
  docx_gen.py           # trọn bộ 5 văn bản hợp đồng Word
views/                  # từng màn hình: tổng quan, báo giá, đơn hàng,
                        # hợp đồng, báo giá cạnh tranh, khách thêm, sổ quỹ, quản trị
assets/fonts/           # font DejaVu đóng kèm để PDF luôn có tiếng Việt
arial.ttf               # (tùy chọn) font riêng của công ty — đặt ở thư mục gốc,
                        # nếu có sẽ được ưu tiên dùng cho PDF
tieu_de.png             # (tùy chọn) ảnh tiêu đề báo giá/phiếu giao — thư mục gốc
con_dau.png             # (tùy chọn) ảnh con dấu — thư mục gốc
```

## Deploy lên Streamlit Cloud

1. Đưa toàn bộ thư mục này lên một repo GitHub (giữ nguyên cấu trúc).
   Nếu có `arial.ttf`, `tieu_de.png`, `con_dau.png` thì đặt ở thư mục gốc repo.
   Kiểm tra ảnh `tieu_de.png` hiển thị đúng thông tin công ty hiện tại
   (địa chỉ Long Hưng, SĐT 0706 279 379, Techcombank) — nếu ảnh chứa thông tin
   cũ, hãy thay ảnh mới hoặc xóa file để tool tự in tiêu đề bằng chữ chuẩn.
2. Vào [share.streamlit.io](https://share.streamlit.io) → New app → chọn repo,
   branch và main file là `app.py`.
3. Trong **Advanced settings → Secrets**, dán cấu hình service account
   (giữ nguyên như app cũ):

   ```toml
   [service_account]
   type = "service_account"
   project_id = "..."
   private_key_id = "..."
   private_key = "-----BEGIN PRIVATE KEY-----\n...\n-----END PRIVATE KEY-----\n"
   client_email = "...@....iam.gserviceaccount.com"
   client_id = "..."
   auth_uri = "https://accounts.google.com/o/oauth2/auth"
   token_uri = "https://oauth2.googleapis.com/token"
   auth_provider_x509_cert_url = "https://www.googleapis.com/oauth2/v1/certs"
   client_x509_cert_url = "..."
   ```

   Tùy chọn: thêm `sheet_url = "https://docs.google.com/spreadsheets/d/..."`
   ở cấp trên cùng nếu muốn đổi Google Sheet (mặc định dùng sheet hiện tại).
   Nhớ chia sẻ quyền **Editor** của sheet cho `client_email` của service account.
4. Deploy. Đăng nhập bằng tài khoản hiện có, **đổi mật khẩu ngay** ở thanh bên trái
   (mật khẩu cũ dạng plain-text sẽ tự được nâng cấp thành bản băm khi đăng nhập).

## Vai trò & phân quyền

| Chức năng | Admin | Kế toán | Nhân viên KD |
|---|:---:|:---:|:---:|
| Tổng quan / báo cáo | Toàn bộ | Toàn bộ | Số liệu của mình |
| Tạo báo giá | ✓ | | ✓ |
| Xem đơn, chuyển trạng thái sản xuất | ✓ | Xem | ✓ |
| Thu tiền đơn hàng | ✓ | ✓ | |
| Sửa / xóa đơn, chi hoa hồng | ✓ | | |
| Hợp đồng & chứng từ | ✓ | Xem danh sách | ✓ |
| Báo giá cạnh tranh | ✓ | | |
| Khách thêm (thêm / duyệt chi) | ✓ / ✓ | ✓ / ✓ | ✓ / |
| Sổ quỹ (nhập thu chi, tiền mặt) | ✓ | ✓ | |
| Quản trị tài khoản, nhật ký | ✓ | | |

Tạo tài khoản kế toán tại **Quản trị → Tạo tài khoản mới → Vai trò: Kế toán**.
Phân quyền chi tiết nằm trong `core/config.py` (biến `PERMISSIONS`).

## Báo giá cạnh tranh (chỉ Admin)

Nhập một giỏ hàng với đơn giá An Lộc Phát (hoặc nạp từ đơn hàng có sẵn),
tool tự sinh 2 bản còn lại với đơn giá ×1.1 và ×1.15, làm tròn theo độ lớn
(≥100.000 làm tròn nghìn; ≥10.000 làm tròn 500; ≥1.000 làm tròn 100) và đảm bảo
giá tăng dần nghiêm ngặt. Thông tin 2 đơn vị để trống để nhập tay mỗi lần,
không lưu vào Google Sheets. Xuất 3 file PDF riêng hoặc 1 file .zip.

## Ghi chú vận hành

- Mọi thao tác quan trọng (tạo/sửa/xóa đơn, thu tiền, chi hoa hồng, duyệt chi,
  xuất báo giá cạnh tranh, quản lý tài khoản...) đều ghi vào sheet `AuditLog`,
  xem tại **Quản trị → Nhật ký thao tác**.
- Khi chi hoa hồng, mặc định ghi khoản Chi vào sổ quỹ (có thể bỏ chọn).
  Nếu trước nay bạn tự ghi hoa hồng vào sổ quỹ bằng tay, hãy bỏ chọn ô này
  để tránh ghi trùng.
- Mã đơn và số hợp đồng được kiểm tra trùng khi lưu; nếu 2 người lưu cùng lúc,
  mã đơn tự tăng số, số hợp đồng sẽ báo để lấy số mới.
- Dữ liệu được cache 30 giây để tránh vượt quota Google Sheets;
  sau mỗi thao tác ghi, cache tự làm mới.
