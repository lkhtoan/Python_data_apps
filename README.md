# Python Data Apps — Code ví dụ

Bộ bài thực hành xử lý dữ liệu Excel bằng **pandas** và **openpyxl**, đi từ đọc/lọc file cơ bản đến web app **Streamlit** hợp nhất, đối soát và tách báo cáo kiểm kê tài sản. Toàn bộ dữ liệu dùng trong bài đều là dữ liệu giả lập, được sinh ra bằng code.

## Cài đặt

Yêu cầu Python 3.10 trở lên (Windows hoặc Linux).

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# Linux / macOS
source .venv/bin/activate

pip install -r requirements.txt
```

## Lộ trình bài học

| Bài | File | Nội dung |
|---|---|---|
| Chuẩn bị | [tao_file_mau.py](tao_file_mau.py) | Tạo `bao_cao_giao_dich.xlsx` (sheet `Du_lieu_2026`, dữ liệu bắt đầu từ dòng 3) |
| 1 | [read_Excel_into_DataFrame.py](read_Excel_into_DataFrame.py), [bai_1_doc_excel.py](bai_1_doc_excel.py) | Đọc Excel: `sheet_name`, `skiprows`, `usecols`, `dtype` |
| 1 | [bai_1_thuc_hanh_loc.py](bai_1_thuc_hanh_loc.py), [Kich_ban_mau_hoan_thanh.py](Kich_ban_mau_hoan_thanh.py) | Lọc dữ liệu nhiều điều kiện (`isin`, `&`, `|`) |
| 2 | [bai_2_du_lieu_ban_dau.py](bai_2_du_lieu_ban_dau.py), [bai_2_nhom_tinh_toan_tong_hop.ipynb](bai_2_nhom_tinh_toan_tong_hop.ipynb) | `groupby`, `.agg()`, xuất báo cáo tổng hợp |
| 3 | [bai_3_gop_du_lieu_merge_concat.ipynb](bai_3_gop_du_lieu_merge_concat.ipynb) | Gộp bảng: `merge` (inner/outer/left) và `concat` |
| 4 | [bai_4_dinh_dang_excel_openpyxl.ipynb](bai_4_dinh_dang_excel_openpyxl.ipynb) | Định dạng Excel: tiêu đề, header, viền, định dạng số, công thức `SUM` |
| 5 | [bai_5_quet_thu_muc_va_gop_file_excel.ipynb](bai_5_quet_thu_muc_va_gop_file_excel.ipynb) | Quét thư mục bằng `pathlib`, bỏ qua file tạm `~$`, gộp hàng loạt với `try/except` |
| 6 | [bai_6_doi_soat_cau_truc_cot_va_ghi_log.ipynb](bai_6_doi_soat_cau_truc_cot_va_ghi_log.ipynb) | Chuẩn hóa tên cột, kiểm tra cột bắt buộc, xử lý file rỗng, ghi log (`batch_process.log`) |
| 7 | [bai_7_tach_file_tu_dong_va_xu_ly_du_lieu_lon.ipynb](bai_7_tach_file_tu_dong_va_xu_ly_du_lieu_lon.ipynb) | Tách báo cáo theo đơn vị; đọc file CSV 100.000 dòng theo `chunksize` |
| 8 | [bai_8_app_streamlit.py](bai_8_app_streamlit.py) | Web app đầu tiên: tải 1 file Excel, lọc, xem và xuất báo cáo |
| 9 | [bai_9_batch_upload_streamlit.py](bai_9_batch_upload_streamlit.py) | Tải nhiều file `.xlsx`/`.csv` cùng lúc, ánh xạ tên cột, nhật ký đối soát |
| 10 | [bai_10_web_app_kiem_ke_hoan_chinh.py](bai_10_web_app_kiem_ke_hoan_chinh.py) | App hoàn chỉnh: hợp nhất, báo cáo tổng hợp, tách file theo đơn vị và nén `.zip` |
| 11 | [bai_11_app_cau_hinh_dong.py](bai_11_app_cau_hinh_dong.py) + [config.json](config.json) | Như bài 10, nhưng tham số đọc từ file cấu hình |

## Chạy code

Chạy các lệnh **từ thư mục dự án**: `tao_file_mau.py` ghi file vào thư mục hiện tại, còn các bài 1 đọc file nằm cạnh script.

```bash
# Bài 1–2: script thường
python tao_file_mau.py
python bai_1_doc_excel.py
python bai_1_thuc_hanh_loc.py

# Bài 2–7: notebook
jupyter lab

# Bài 8–11: web app
streamlit run bai_10_web_app_kiem_ke_hoan_chinh.py
```

Các app Streamlit có sẵn dữ liệu mẫu (bài 9 còn cho tải về một file `.zip` gồm file chuẩn, file `.csv` dùng tên cột tiếng Việt và file thiếu cột), nên chạy thử được ngay mà không cần chuẩn bị file.

> **Lưu ý:** `Kich_ban_mau_hoan_thanh.py` cũng ghi ra `bao_cao_giao_dich.xlsx`, nhưng không có sheet `Du_lieu_2026`. Nếu đã chạy nó, hãy chạy lại `tao_file_mau.py` trước khi làm bài 1.

## Cấu hình động (bài 11)

`bai_11_app_cau_hinh_dong.py` đọc [config.json](config.json) nằm cùng thư mục (khi đóng gói `.exe` thì là thư mục chứa file `.exe`). Nếu file chưa có, app sẽ tự tạo file với giá trị mặc định.

| Khóa | Ý nghĩa |
|---|---|
| `app_settings` | Tiêu đề trang, icon, banner, có nạp dữ liệu mẫu mặc định hay không (`default_sample`) |
| `schema.required_cols` | Các cột bắt buộc trong mỗi file tải lên |
| `schema.column_mapping` | Ánh xạ tên cột thực tế (ví dụ `"Nguyên giá"`) về tên chuẩn (`"Gia_tri"`) |
| `excel_style` | Màu nền và màu chữ header, font, định dạng tiền tệ của file xuất |

Muốn nhận thêm một biến thể tên cột, chỉ cần thêm một dòng vào `column_mapping`, không phải sửa code.

## File được sinh ra

Các file `.xlsx`, `.csv`, `.log` và các thư mục `du_lieu_chi_nhanh/`, `du_lieu_nang_cao/`, `bao_cao_tach_don_vi/` đều do code tạo ra trong lúc chạy và đã nằm trong `.gitignore`. Có thể xóa đi bất cứ lúc nào; chạy lại bài tương ứng sẽ tạo lại.
