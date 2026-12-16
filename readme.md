# TÀI LIỆU BÀN GIAO
## DOCX DOCUMENT PROCESSING PIPELINE

**Hệ thống:** DOCX Document Processing Pipeline  
**Mục đích:** Chuyển tài liệu DOCX có bảng phức tạp thành Markdown có ngữ nghĩa, phục vụ hệ thống RAG/Chatbot.  
**Nguồn dữ liệu:** Azure Blob Storage  
**Phiên bản:** UAT  
**Ngày bàn giao:** 07/10/2026  
**Cập nhật tài liệu:** 16/12/2026

---

# 1. MỤC ĐÍCH HỆ THỐNG

Pipeline đồng bộ một chiều từ container INPUT (DOCX) sang container OUTPUT (Markdown):

1. Phát hiện tài liệu mới, thay đổi, không đổi hoặc đã bị xóa.
2. Chỉ parse những tài liệu thực sự cần xử lý.
3. Chuyển bảng (kể cả bảng có ô gộp) thành text có ngữ nghĩa.
4. Giữ metadata của file nguồn trên file output.
5. Ghi log cho mỗi lần chạy.

Pipeline **không gọi LLM**. Bảng được xử lý bằng `python-docx`, Docling và các quy tắc trong code.

---

# 2. KIẾN TRÚC TỔNG QUAN

```text
Azure Blob INPUT (.docx + metadata)
        │
        ▼
Change detection (format, ETag, MD5)
        │
        ├── UNCHANGED / METADATA_ONLY ──► Bỏ qua hoặc cập nhật metadata
        │
        ▼ NEW / MODIFIED / FORMAT_CHANGED
Download ──► temp/<hash>.docx
        │
        ▼
DocxProcessor (python-docx + Docling)
        │
        ▼
temp_processed/<hash>.md
        │
        ▼
Azure Blob OUTPUT (.md + metadata)
        │
        ▼
Xóa .md không còn .docx tương ứng
```

---

# 3. CẤU TRÚC SOURCE CODE

```text
document-pipeline/
├── run_uat.py                  # Entry point
├── src/
│   ├── pipeline.py             # Điều phối, change detection
│   ├── docx_processor.py       # DOCX -> Markdown
│   └── blob_storage.py         # Giao tiếp Azure Blob Storage
├── tests/                      # Test, chạy: python -m unittest tests.test_sync_delete
├── requirements.txt
├── local.settings.json.sample  # Mẫu cấu hình
├── local.settings.json         # Cấu hình thật, không commit
├── logs/                       # Log mỗi lần chạy
├── temp/                       # DOCX tải về
├── temp_processed/             # Markdown trước khi upload
└── docs/                       # Code cũ, notebook, ghi chú (không dùng khi chạy)
```

---

# 4. CÀI ĐẶT VÀ CHẠY

```bash
pip install -r requirements.txt
```

Tạo `local.settings.json` từ `local.settings.json.sample`, điền cấu hình trong `Values`:

| Biến | Bắt buộc | Ý nghĩa |
|---|---|---|
| `AZURE_STORAGE_CONNECTION_STRING` | Có | Chuỗi kết nối Azure Storage |
| `AZURE_STORAGE_INPUT_CONTAINER` | Có | Container chứa DOCX nguồn |
| `AZURE_STORAGE_OUTPUT_CONTAINER` | Có | Container chứa Markdown |
| `DOCUMENT_FORMAT` | Không | `VBLQ` (mặc định) hoặc `SILA` |
| `AZURE_STORAGE_PREFIX` | Không | Chỉ xử lý blob có tiền tố này; để trống là tất cả. Xem mục 10 trước khi dùng |

Các biến `AZURE_OPENAI_*` trong file mẫu hiện không được code sử dụng.

Chạy từ thư mục gốc của project:

```bash
python run_uat.py
```

---

# 5. CHANGE DETECTION

Các điều kiện được kiểm tra theo thứ tự:

| Trạng thái | Điều kiện | Hành động |
|---|---|---|
| `NEW` | Chưa có `.md` tương ứng | Parse và upload |
| `FORMAT_CHANGED` | `source_format` khác `DOCUMENT_FORMAT` hiện tại | Parse lại |
| `UNCHANGED` | ETag của INPUT bằng `source_etag` | Bỏ qua; nếu metadata lệch thì cập nhật |
| `METADATA_ONLY` | ETag khác, MD5 nội dung giống | Chỉ cập nhật metadata |
| `MODIFIED` | Các trường hợp còn lại | Tải về và kiểm tra lại MD5 |

Với `MODIFIED`, nếu output đã có `source_content_md5`, pipeline tính MD5 của file vừa tải. MD5 giống nhau thì chỉ cập nhật metadata; khác nhau thì mới parse.

Không so sánh ETag của INPUT với ETag của chính blob OUTPUT.

**File bị xóa:** sau khi xử lý xong INPUT, pipeline xóa các `.md` có sẵn từ đầu lần chạy mà không tìm thấy `.docx` tương ứng. Việc so khớp dựa trên tên file, không tính thư mục của INPUT.

---

# 6. METADATA VÀ TÊN FILE

Output giữ toàn bộ metadata của INPUT và thêm:

| Key | Ý nghĩa |
|---|---|
| `source_etag` | ETag của blob INPUT khi output được tạo hoặc đồng bộ |
| `source_content_md5` | MD5 nội dung file DOCX nguồn |
| `source_format` | `VBLQ` hoặc `SILA` |

Output nằm ở thư mục gốc của container, giữ tên file và đổi đuôi:

```text
INPUT : Knowledge/0003.docx
OUTPUT: 0003.md
```

File tạm trên máy dùng tên hash để tránh giới hạn độ dài đường dẫn của Windows.

---

# 7. XỬ LÝ DOCX

```text
DOCX
  ├── Đoạn văn ─► giữ text; Heading 1-6 thành # đến ######
  └── Bảng
        ├── Dưới 2 dòng hoặc rỗng ─► giữ text gốc
        └── Còn lại ─► HTML ─► Docling Markdown ─► nhận diện loại ─► semantic text
```

Đoạn văn và bảng được ghi ra đúng thứ tự trong tài liệu. HTML giữ thông tin ô gộp bằng `colspan` và `rowspan`.

## 7.1. Nhận diện bảng VBLQ

Kiểm tra theo thứ tự ưu tiên:

| Loại | Điều kiện | Nguồn chuyển đổi |
|---|---|---|
| `JOB_DESCRIPTION` | Có ít nhất 1 cụm như `MÔ TẢ CHỨC DANH`, `THẨM QUYỀN`, `NHIỆM VỤ TRỌNG TÂM` | HTML |
| `BLOCK` | Có ít nhất 2 cụm như `TÊN CHỨC DANH`, `PHÂN LUỒNG`, `PHÂN LOẠI` | Markdown của Docling |
| `LIST` | Có `GIÁ TRỊ CỐT LÕI`, hoặc có dòng dạng số thứ tự + nội dung | HTML |

## 7.2. Nhận diện bảng SILA

Bảng là `SILA_CASE` khi có đủ: ít nhất 3 dòng, ít nhất 2 dòng có 2 ô, có ô gộp ngang và có ít nhất 1 ô dài từ 120 ký tự.

## 7.3. Bảng không nhận diện được

Bảng `UNKNOWN` làm **cả file thất bại**. HTML và Markdown của bảng được ghi vào log để bổ sung quy tắc nhận diện.

---

# 8. LOG VÀ XỬ LÝ LỖI

Log được in ra terminal và lưu tại `logs/pipeline_YYYYMMDD_HHMMSS.txt`.

- Lỗi khi tải, parse hoặc upload một file không làm dừng các file còn lại.
- File parse lỗi không được upload; `.md` cũ (nếu có) không bị ghi đè.
- File tạm được xóa sau khi upload thành công và giữ lại khi lỗi để debug.

Lưu ý khi đọc summary:

- File lỗi vẫn được tính vào `New`, `Modified` hoặc `Format changed`, đồng thời tính vào `Failed`.
- File chỉ cập nhật metadata không được tính vào `Unchanged`.

---

# 9. QUY TRÌNH KIỂM TRA SAU KHI CHẠY

1. Xem summary; `Failed` phải bằng 0.
2. Nếu có lỗi, tìm `✗ Failed` và `TABLE PROCESSING ERROR` trong log.
3. Đối chiếu số `.md` ở OUTPUT với số `.docx` ở INPUT.
4. Kiểm tra các dòng `DELETED INPUT → DELETE OUTPUT` có đúng là file nguồn đã bị xóa.

---

# 10. HẠN CHẾ ĐÃ BIẾT

1. **Prefix áp dụng cho cả OUTPUT.** Output nằm ở thư mục gốc, nên khi dùng prefix dạng thư mục, pipeline không thấy `.md` cũ: mọi file thành `NEW` và output thừa không được dọn.
2. **Trùng tên file.** `A/x.docx` và `B/x.docx` cùng ghi vào `x.md`, file sau ghi đè file trước.
3. **Bảng `UNKNOWN` làm hỏng cả file** (mục 7.3).
4. **Lỗi cập nhật metadata có thể dừng cả lần chạy.** Với `UNCHANGED` và `METADATA_ONLY`, bước này nằm ngoài phần bắt lỗi theo từng file.
