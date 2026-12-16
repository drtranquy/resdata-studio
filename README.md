# ResData Studio — Hệ thống Nhập liệu Nghiên cứu Đa người dùng (Supabase) & Xuất Excel

Ứng dụng web cho phép **nhiều người cùng nhập dữ liệu trực tuyến** vào **nhiều đề tài nghiên cứu tách biệt**, mỗi nghiên cứu có:
- **Bộ biến số (Codebook)** và biểu mẫu nhập liệu riêng
- **Link truy cập riêng** (`?study=MA-DE-TAI`) và **2 mã truy cập riêng** (Mã Quản trị & Mã Cộng tác viên)
- **File Excel (`.xlsx`) xuất riêng biệt** gồm tối đa 4 sheet chuẩn phân tích cho **Excel, IBM SPSS Statistics, R, Stata, Python**

## Dùng thử nhanh ngay bây giờ (Nghiên cứu mẫu trên Cloud)

- **Mã nghiên cứu**: `NC-THA-2026`
- **Quyền Quản trị (Trưởng nhóm)**: Mã `ADMIN2026` *(xem toàn bộ dữ liệu nhóm, thiết kế biến, thống kê nhanh, xuất Excel tổng, chia sẻ link)*
- **Quyền Cộng tác viên (Nhập liệu)**: Mã `NHAP2026` *(nhập mẫu mới, chỉ xem/sửa các bản ghi do chính mình nhập — ví dụ dùng tên `BS. Trần Lan` để thấy 3 bản ghi của cô ấy)*

## Cách đưa ứng dụng lên link web công khai (`https://...`) miễn phí cho cả nhóm

Thư mục `research-data-app` là web tĩnh thuần HTML/CSS/JS đã kết nối sẵn Supabase Cloud (`lonszmhkwtewkuhsiulq.supabase.co`), nên **không cần cài đặt server hay build phức tạp**:

1. **Cách nhanh nhất (30 giây — Netlify Drop)**:
   - Truy cập https://app.netlify.com/drop
   - Kéo-thả toàn bộ thư mục `research-data-app` vào trình duyệt → nhận ngay đường dẫn `https://...netlify.app` để gửi cho cả nhóm!
2. **Hoặc dùng Vercel / GitHub Pages / Cloudflare Pages**:
   - Đẩy thư mục lên GitHub hoặc kéo thả vào Vercel/Cloudflare Pages là có link `https://...` miễn phí vĩnh viễn.
3. **Cách chia sẻ từng nghiên cứu**:
   - Sau khi đăng nhập quyền Quản trị, bấm nút **Chia sẻ link** để lấy đường dẫn riêng cho từng nghiên cứu (VD: `https://your-app.netlify.app/?study=NC-THA-2026`) gửi qua Zalo/Email kèm **Mã Cộng tác viên**.

## Cơ chế bảo mật & phân tách dữ liệu trên Supabase

- Hai bảng `public.studies` và `public.research_records` đều bật **Row Level Security (RLS)** và khóa truy cập trực tiếp từ `anon` (không ai có thể đọc trộm danh sách nghiên cứu hay dữ liệu bảng qua API công khai).
- Cả **Mã Quản trị** và **Mã Cộng tác viên** đều được băm bằng **bcrypt (`pgcrypto`)** ở phía máy chủ Postgres, không bao giờ lưu dạng văn bản thuần hay gửi về trình duyệt.
- Mọi thao tác đọc/ghi đều đi qua các hàm RPC xác thực mã truy cập ở phía server và tách biệt tuyệt đối theo `study_id`.
