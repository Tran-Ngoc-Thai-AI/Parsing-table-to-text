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
│   ├── word_layout.py          # Dựng lại bố cục bảng từ vị trí trong Word
│   └── blob_storage.py         # Giao tiếp Azure Blob Storage
├── tests/                      # Test, chạy: python -m unittest tests.test_sync_delete tests.test_table_layout tests.test_equation tests.test_word_layout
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

## 7.1. Nhận diện bảng theo layout

Loại bảng được xác định từ cấu trúc HTML (dòng, cột, ô gộp), không dựa vào từ khóa nghiệp vụ:

| Loại | Dấu hiệu | Kết quả |
|---|---|---|
| `DATA` | Có tiêu đề cột rõ ràng, 1 hoặc nhiều tầng, và có dữ liệu bên dưới (biểu mẫu trống có ô gộp chỉ ghi tên cột) | Mỗi dòng một đoạn kèm tên cột |
| `FORM` | Ít nhất 2 dòng và 30% số dòng là cặp nhãn - giá trị (nhãn bắt đầu bằng `-` hoặc có ` :`) hoặc mục đánh số; hoặc bảng có ô gộp mà tiêu đề không rõ | Từng dòng: `- **nhãn:** giá trị`, `1. nội dung`, còn lại là `a \| b`; ô gộp chỉ ghi một lần |
| `TEXT` | Không có dòng nào dưới tiêu đề (đầu biểu mẫu, công thức) | Text theo thứ tự dòng |
| `UNKNOWN` | Còn lại: tiêu đề không rõ và không có ô gộp | Bảng Markdown của Docling |

Ví dụ `DATA`:

```text
**Khối: Bán lẻ**
- **Đơn vị:** Phòng Phát triển đối tác
- **Chức năng:**
  - Quản lý và phát triển đối tác
  - Quản lý hoạt động phát sinh trong quá trình hợp tác
```

Quy tắc chuyển bảng `DATA`:

- Tiêu đề nhiều tầng được nối bằng ` / `, ví dụ `Số dư / Nợ`. Dòng đánh số cột `(1) | (2)` cũng được nối vào tên cột.
- Ô gộp dọc và ô trống ở các cột đầu lấy giá trị của dòng phía trên.
- Dòng gộp hết chiều ngang thành tiêu đề nhóm cho các dòng bên dưới.
- Ô có nhiều đoạn thành danh sách con. Đoạn viết tiếp câu phía trên (bắt đầu bằng chữ thường, hoặc phía trên kết thúc bằng `/`) được nối lại.
- Dòng không có đường kẻ phía trên, ô đầu trống và chỉ chứa phần nối tiếp được ghép vào dòng trên. Quy tắc này chỉ áp dụng khi bảng có kẻ đường giữa các dòng khác.
- Bảng nằm trong một ô được giữ đúng vị trí, mỗi dòng của bảng con thành một ý: `Mức: Cao; Điểm: 3`.
- Công thức dạng phân số vẽ bằng bảng 2 dòng có đường kẻ ở giữa được viết thành phép chia: `KOR = (A + B) / (2) x 15%`.
- Công thức Equation của Word (trong bảng và ngoài bảng) được viết thành text một dòng: `VIF_k=1 / (1-R_k^2)`, với `_` là chỉ số dưới, `^` là số mũ hoặc chỉ số trên.
- Nếu có cột không chứa dữ liệu, thêm dòng `**Các cột:**` để không mất tên cột.

Tiêu đề chỉ có một dòng được coi là rõ ràng khi các tên cột không trùng nhau, không dài quá 60 ký tự, không chứa dấu `:`, không bắt đầu bằng `-` và không chỉ gồm số. Một ô tiêu đề trống được hiểu là dùng chung tên với cột bên trái.

Bảng chuyển từ PDF sang Word thường sai cấu trúc ô dù nhìn vẫn đúng. `src/word_layout.py` dựng lại bố cục từ vị trí in (thụt lề, tab, khoảng cách, đường kẻ) trước khi tạo HTML:

- Hai cột gõ bằng tab trong một ô được tách ra: `- nhiệm vụ | TÊN CỘT PHẢI: sản phẩm`. Điểm xuống dòng được tính theo độ rộng chữ Times New Roman.
- Nhãn xếp chồng trong ô gộp được ghép với giá trị in cùng độ cao.
- Ô bị cắt thành nhiều dòng được nối lại khi giữa các phần không có đường kẻ và các ô khác cho thấy vẫn là cùng một dòng.
- Bảng nối trang không có dòng tiêu đề lấy tên cột phải từ các bảng cùng layout trong file, nếu cả file chỉ dùng một tên.
- Ô sản phẩm gộp cho nhiều nhiệm vụ được ghi lại ở từng nhiệm vụ.
- Cột có hai tên gõ bằng tab trong một ô tiêu đề được tách thành hai cột theo vị trí chữ.
- Số thứ tự tự động của Word trong bảng (`1.`, `a)`, `i.`) được ghi vào text. Dấu `-` chỉ thêm ở dòng có một ô.
- Ô tích dạng hình được ghi thành `☑` hoặc `☐`.

## 7.2. Định dạng SILA

Bảng là `SILA_CASE` khi có đủ: ít nhất 3 dòng, ít nhất 2 dòng có 2 ô, có ô gộp ngang và có ít nhất 1 ô dài từ 120 ký tự. Các bảng khác được nhận diện theo mục 7.1.

## 7.3. Kiểm tra bảng `UNKNOWN`

Bảng `UNKNOWN` không làm file thất bại. Log ghi `WARNING: unclear table layout` ngay sau dòng `[TABLE n]` của bảng đó.

Khi thay đổi quy tắc nhận diện, file đã có output sẽ không tự parse lại. Cần xóa `.md` tương ứng trước khi chạy.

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

1. **Prefix áp dụng cho cả OUTPUT.** Output nằm ở thư mục gốc, nên khi dùng prefix dạng thư mục, pipeline không thấy `.md` cũ: mọi file thành `NEW` và output thừa không được dọn. Prefix không phải thư mục còn có thể gây **xóa nhầm**: với prefix `4`, pipeline thấy `4001.md` nhưng không thấy `Knowledge/4001.docx`, nên xóa `4001.md`. Nên để trống prefix.
2. **Trùng tên file.** `A/x.docx` và `B/x.docx` cùng ghi vào `x.md`, file sau ghi đè file trước.
3. **Lỗi cập nhật metadata có thể dừng cả lần chạy.** Với `UNCHANGED` và `METADATA_ONLY`, bước này nằm ngoài phần bắt lỗi theo từng file.
