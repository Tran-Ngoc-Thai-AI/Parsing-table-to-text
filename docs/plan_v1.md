# Plan V1: bảng trong DOCX -> Markdown có ngữ nghĩa

**Ngày chốt:** 17/12/2026
**Nhánh:** `dev-parsing-table` (phần lớn thay đổi sau commit `d1f2e73`, chưa commit)

## 1. Mục tiêu

Chuyển bảng trong DOCX thành text có ngữ nghĩa làm tài liệu đầu vào cho chatbot. Loại bảng được nhận diện theo **layout**, không theo từ khóa hay theo từng file. File khác có cùng layout sẽ ra Markdown cùng kiểu.

## 2. Luồng xử lý

```text
DOCX
  -> chuẩn bị: công thức, ô tích, số thứ tự tự động thành text
  -> dựng lại cột, dòng từ vị trí chữ trong Word
  -> HTML (colspan, rowspan)
  -> nhận diện loại bảng: DATA, FORM, TEXT, UNKNOWN (SILA có thêm SILA_CASE)
  -> Markdown
```

Docling chuyển HTML thành bảng Markdown, kết quả này chỉ được dùng cho bảng `UNKNOWN`.

## 3. Đã thực hiện

### Dọn dẹp và sửa lỗi pipeline

- [x] Chuyển file không dùng khi chạy vào `docs/`.
- [x] Viết lại `readme.md` theo logic hiện tại.
- [x] Sửa lỗi xóa nhầm `.md` khi dọn output.

### Nhận diện và chuyển bảng (`src/docx_processor.py`)

- [x] Nhận diện loại bảng từ cấu trúc HTML thay cho từ khóa.
- [x] `DATA`: mỗi dòng một đoạn kèm tên cột, tiêu đề nhiều tầng, ô gộp, dòng nhóm.
- [x] `FORM`: cặp nhãn - giá trị, mục đánh số, ô gộp chỉ ghi một lần.
- [x] `UNKNOWN`: giữ bảng Markdown của Docling và ghi cảnh báo, không làm file lỗi.
- [x] Nối dòng bị ngắt tay, đọc bảng lồng trong ô.
- [x] Phân số vẽ bằng bảng thành phép chia, Equation của Word thành text một dòng.
- [x] Text box chỉ đọc một lần, không lặp chữ.

### Dựng lại layout (`src/word_layout.py`)

| Layout trong Word | Markdown |
|---|---|
| Hai cột gõ bằng tab trong một ô | `- nhiệm vụ \| TÊN CỘT PHẢI: sản phẩm` |
| Bảng nối trang, không có tiêu đề | Lấy tên cột phải từ bảng cùng layout, nếu cả file chỉ dùng một tên |
| Một ô sản phẩm gộp cho nhiều nhiệm vụ | Ghi lại ở từng nhiệm vụ |
| Nhãn xếp chồng trong ô gộp | Ghép với giá trị in cùng độ cao: `- **Khối:** Khối Bán lẻ` |
| Một ô bị cắt thành nhiều dòng | Nối lại, không sinh bản ghi trùng |
| Hai tên cột trong một ô tiêu đề | Tách thành hai cột |
| Số thứ tự tự động trong bảng | Ghi thành `1.`, `a)`, `i.` như Word in ra |
| Ô tích dạng hình | `☑` hoặc `☐` |

Chi tiết từng luật nằm ở [readme.md](../readme.md) mục 7.

## 4. Kết quả kiểm tra

| Phạm vi | Kết quả |
|---|---|
| Test tự động | 35/35 đạt |
| File gốc `4051.LND.2026(3).docx`, 1388 bảng | Không mất chữ; `UNKNOWN` từ 550 còn 0 |
| 27 file mẫu cũ, 403 bảng từ 2 dòng trở lên | Chuyển được hết; còn 8 bảng `UNKNOWN` |
| 17 bảng có layout khác nhau | Đã sửa 11 bảng; 6 bảng đúng từ trước |
| Số thứ tự tự động, 3 file in bằng Word | 111/111 số khớp |

File dùng để kiểm tra lại (nằm trên máy, không có trong git):

- `temp/4051.LND.2026(3)_layout17.docx`: 17 bảng có layout khác nhau.
- `output/4051.LND.2026(3)_layout17.md`: Markdown của 17 bảng.
- `output/so_sanh_17_bang.html`: ảnh bảng trong Word đặt cạnh Markdown.

Chạy test:

```bash
python -m unittest -b tests.test_equation tests.test_sync_delete tests.test_table_layout tests.test_word_layout
```

## 5. Giới hạn của V1

Về nội dung bảng:

- Khoảng 1% trong 5638 dòng nhiệm vụ của file gốc có dấu hiệu còn lẫn hai cột.
- Chỗ xuống dòng được tính theo độ rộng chữ Times New Roman; phông khác có thể kém chính xác hơn.
- Khoảng 60 dòng có nhiệm vụ và sản phẩm ở hai ô riêng, không có tiêu đề, chưa có tên cột.
- Số thứ tự tự động của đoạn văn ngoài bảng chưa được ghi.
- Ma trận trong Equation chỉ giữ phần chữ.

Về pipeline (chi tiết ở [readme.md](../readme.md) mục 10):

- Prefix có thể gây xóa nhầm output, nên để trống.
- Hai file trùng tên ở hai thư mục ghi đè lên nhau.
- Lỗi cập nhật metadata có thể dừng cả lần chạy.

## 6. Chưa kiểm tra

- [ ] Chạy thật với Azure Blob Storage.
- [ ] File SILA thật.
- [ ] Chất lượng trả lời của chatbot với Markdown mới.

## 7. Việc cần làm khi đưa V1 vào chạy

1. Commit các thay đổi của V1.
2. Xóa `.md` cũ ở OUTPUT của những file cần parse lại. File không đổi sẽ không tự chạy lại theo luật mới.
3. Chạy `python run_uat.py`, kiểm tra theo [readme.md](../readme.md) mục 9.

## 8. Đề xuất cho V2

- [ ] Gán tên cột cho nhiệm vụ và sản phẩm nằm ở hai ô riêng.
- [ ] Ghi số thứ tự của đoạn văn ngoài bảng.
- [ ] Xử lý ba giới hạn của pipeline ở mục 5.
- [ ] Bỏ thư viện không dùng trong `requirements.txt` (`openai`, `tqdm`).
