---
name: open-book-exam-docx
description: Tạo tài liệu Word (.docx) ôn thi đề mở đại học (bản siêu cô đọng 10-15 trang để chép nhanh trong 90 phút, hoặc bản phân tích 4 lớp A4 dọc chuẩn in đen trắng) từ slide/giáo trình nguồn, kiểm tra lỗi tự động bằng LibreOffice + PDF/PNG và đẩy lên GitHub. Kích hoạt khi người dùng muốn làm đề cương/tài liệu ôn thi đề mở, tóm tắt slide, hoặc chuẩn bị tài liệu cho môn học mới.
---
# Quy trình tạo Tài liệu Ôn thi Đề mở (.docx) — Chuẩn Thực Chiến 90 Phút

Skill này đóng gói toàn bộ quy trình từ đọc slide nguồn → biên soạn nội dung chống bẫy thi → dàn trang `python-docx` không lỗi → kiểm tra 2-pass LibreOffice/PDF/PNG → đẩy lên GitHub.

---

## Bước 1: Chốt chế độ & kiểm soát tốc độ chép tay (90 phút)

Thực tế phòng thi 90 phút: tốc độ viết tay trung bình là **20–25 từ/phút** (tổng tối đa ~**1.600–2.000 từ** cho cả bài). Nếu tài liệu quá dài và không phân tầng từ khóa, thí sinh sẽ không chép kịp câu cuối.

Hỏi hoặc xác nhận với người dùng chọn **1 trong 2** (hoặc **cả 2**):

### Chế độ A — Bản Siêu Cô Đọng ("Cứu giờ thi 90 phút" | Strictly 10–15 trang A4)
- **Mục đích:** Mang vào phòng thi chép trực tiếp kịp 100% các câu tự luận + tra nhanh câu Đúng/Sai.
- **Thông số trang:** A4 đứng (`21.0 × 29.7 cm`), lề **1.0 cm** bốn cạnh, Times New Roman **9.5pt** (hoặc 10pt), giãn dòng **1.0**, khoảng cách đoạn **1.5pt**, **0 bảng** (chuyển toàn bộ bảng đối chiếu thành gạch đầu dòng in đậm từ khóa), **KHÔNG ngắt trang** giữa các phần.
- **Cấu trúc nội dung:**
  1. **Phần lý thuyết trọng tâm:** `Từ khóa nguyên văn slide (in đậm)` → `Phân tích bản chất (1–2 câu súc tích)` → `Khung Liên hệ thực tế & Giải pháp` (3–4 gạch đầu dòng gọn cuối mỗi chương, sẵn sàng chép trong 10–15 phút).
  2. **Phần Đúng/Sai bẫy chữ (20–25 câu dễ ra thi nhất):** Mỗi câu đủ 3 ý ngắn: `(1) ĐÚNG/SAI → (2) Căn cứ & sửa từ khóa bẫy → (3) Giải thích ngắn tại sao`.

### Chế độ B — Bản 4 Lớp A4 Dọc ("Thừa giấy vẽ voi" | ~35–55 trang A4)
- **Mục đích:** Bổ trợ 100% slide để chép bài tự luận mức điểm 8.5–9.5, tối ưu in đen trắng.
- **Thông số trang:** A4 đứng (`21.0 × 29.7 cm`), **1 cột**, **0 bảng**, Times New Roman **13.0pt** (công thức `12.0pt`, ví dụ `12.5pt`), giãn dòng **1.15**, `space_after = 1.8pt`, lề Trái **2.0 cm** (đóng gáy), Phải **1.6 cm**, Trên/Dưới **1.5 cm**. Mỗi Chương sang trang mới (`WD_SECTION.NEW_PAGE`).
- **Cấu trúc 4 lớp bắt buộc cho MỌI ý:**
  1. **Lớp 1 — Ý slide gốc (`- ` in đậm, `keep_with_next = True`):** Giữ nguyên văn từng ý slide theo tỷ lệ **1–1** (KHÔNG gộp nhiều ý thành 1 câu tóm tắt; KHÔNG dùng ký tự `▪ `; thụt lề trái `0.35 cm`).
  2. **Lớp 2 — Câu nối + Phân tích (xuống dòng, thụt lề `0.6 cm`):** Bắt đầu bằng *<u>câu nối in nghiêng gạch chân</u>* rồi nối thẳng vào phân tích bản chất (13pt thường). **Kỷ luật độ dài: 18–32 từ/ý** (tối đa 45–60 từ với ý trụ cột) để thí sinh chép kịp tay; gắn `Lưu ý bẫy thi:` (in nghiêng) khi có bẫy từ khóa.
  3. **Lớp 3 — Ví dụ inline (`12.5pt` in nghiêng, nhãn `Ví dụ:` đậm-nghiêng, không đóng khung):** Đặt riêng cho từng mục `x.x.x.x` (nếu trong `x.x.x.x` có `a, b, c` hoặc `*` thì tách 1 ví dụ cho mỗi ý `a, b, c`/`*`; nếu `x.x.x` không có `x.x.x.x` thì đặt ở cuối `x.x.x`). Mọi công thức phải kèm `Ví dụ tính toán:` có số cụ thể.
  4. **Lớp 4 — Hộp `★ LIÊN HỆ THỰC TIỄN THỜI SỰ & GIẢI PHÁP` (nền xám nhạt `#EFEFEF`, viền mảnh):** Đặt ở cuối **MỌI mục `x.x.x`** (và mục `x.x` đứng độc lập). Độ dài **45–60 từ (2–3 câu)**: gồm **1–2 câu thực trạng/số liệu thời sự** + **1 câu giải pháp đề xuất cụ thể** (vì đề tự luận luôn hỏi cặp *Liên hệ thực tế → Đề xuất giải pháp*).

---

## Bước 2: Đọc nguồn tiết kiệm token & Làm sạch dữ liệu

1. **Ưu tiên file text/Word/PPTX:** Nếu có `.docx`, `.pptx`, `.txt`, dùng Python (`python-docx`, `python-pptx`) trích xuất theo từng Chương/Slide ra file tạm trong thư mục scratch. **Tuyệt đối không** dùng vision đọc từng trang PDF ảnh nếu đã có nguồn text.
2. **Loại bỏ nhiễu:** Bỏ trang bìa lặp, số slide, *Câu hỏi ôn tập*, *Bài tập tính cước cuối chương* (nhưng giữ lại toàn bộ công thức và ví dụ minh họa số).
3. **Bù slide trống & sửa lỗi slide:**
   - Gặp tiêu đề có khung trống (giảng viên giảng miệng) → chèn hộp `★ BỔ SUNG CHUẨN — ...` cung cấp kiến thức chuẩn xác.
   - Gặp lỗi đánh máy trên slide (sai năm, sai từ khóa, sai tên công thức) → giữ cụm gốc để nhận diện khi tra phòng thi và ghi chú sửa ngay bên cạnh, VD: `Nghị định thư Hague 1955 (slide gõ nhầm “1995”)`.
   - Gặp ảnh chứng từ/sơ đồ mẫu → tóm tắt các trường cốt lõi vào hộp `◆ ĐỌC MẪU CHỨNG TỪ / SƠ ĐỒ — ...`.
4. **Xác minh số liệu thời sự:** Dùng tìm kiếm web kiểm chứng các mốc/số liệu hiện hành trước khi đưa vào hộp Liên hệ; không bịa số liệu.

---

## Bước 3: Kỹ thuật `python-docx` chuẩn (Tránh toàn bộ lỗi dàn trang)

### 3.1. Khởi tạo thư mục scratch sạch
Đặt toàn bộ script (`doc_engine.py`, `ch*_data.py`, `build_all.py`), file PDF và ảnh PNG trong thư mục scratch. File `.docx` thành phẩm xuất thẳng vào thư mục repo đích.

### 3.2. Chống kéo giãn dòng trước `<w:br/>` trong hộp callout
LibreOffice và Word mặc định kéo thưa khoảng trắng ở dòng có dấu xuống dòng mềm (`Shift+Enter` / `run.add_break()`) khi căn đều `JUSTIFY`. Bắt buộc thêm cài đặt sau vào `doc.settings.element`:
```python
from docx.oxml import OxmlElement

NS_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
compat = doc.settings.element.find(f"{NS_W}compat")
if compat is None:
    compat = OxmlElement("w:compat")
    doc.settings.element.append(compat)
if compat.find(f"{NS_W}doNotExpandShiftReturn") is None:
    compat.append(OxmlElement("w:doNotExpandShiftReturn"))
```

### 3.3. Tạo hộp callout không dùng Table (`0 tables`)
Dùng `w:shd` (`w:fill="EFEFEF"`) và `w:pBdr` (`left/top/bottom/right`) trực tiếp trên `paragraph._p.get_or_add_pPr()` kèm `paragraph_format.keep_together = True`. Nhờ vậy tài liệu **0 bảng biểu**, không bị lỗi ngắt trang vỡ bảng khi in hoặc copy.

### 3.4. Mục lục 2-Pass khớp số trang thật 100% & không cắt chữ
- **Tab phải chuẩn A4 (lề 2.0 + 1.6 cm):** `w:pos="9800"` (twips), `w:val="right"`, `w:leader="dot"`.
- **Chống tràn dòng tiêu đề dài:** Nếu tiêu đề mục `x.x` dài > 64 ký tự, hạ cỡ chữ dòng Mục lục đó từ `10.5pt` xuống `9.7pt` để luôn nằm gọn trên 1 dòng, giữ toàn bộ Mục lục gói trong **Trang 1**.
- **Quy trình 2-Pass:**
  1. **Pass 1:** Build `.docx` với số trang mặc định → chạy `libreoffice --headless --convert-to pdf` → dùng `pdftotext file.pdf -` tách theo `\x0c` (page break) để tìm đúng số trang thật của từng `CHƯƠNG X` và mục `x.x`.
  2. **Pass 2:** Cập nhật map số trang vừa tìm vào Mục lục Trang 1 → build lại `.docx` → convert PDF lại và kiểm tra `Stable: True` (số trang từng mục không lệch so với Pass 1).

### 3.5. Footer đánh số trang `Trang X / Y`
Chèn field `PAGE` và `NUMPAGES` trong footer (`Times New Roman`, `9.5pt`, căn phải), đặt `different_first_page_header_footer = False` hoặc bật nhất quán cho mọi section để người thi lật trang theo Mục lục trong 2 giây.

---

## Bước 4: Kiểm tra tự động & Soi PNG trước khi giao bài

Chạy script audit sau khi Pass 2 hoàn tất:
1. **Kiểm tra XML & Bố cục:**
   - `len(doc.tables) == 0`
   - Tất cả các section đúng `21.0 × 29.7 cm`, `cols = 1`, đúng lề.
   - `doNotExpandShiftReturn` có mặt trong `doc.settings.element.xml`.
2. **Kiểm tra 4 lớp (nếu dùng Chế độ B):**
   - Số đoạn gạch đầu dòng `- ` in đậm **bằng đúng** số đoạn ngay sau nó có *<u>câu nối in nghiêng gạch chân</u>*.
   - `0` ký tự `▪ `, `0` rác `[Slide `, `CÂU HỎI ÔN TẬP`, `BÀI TẬP`.
3. **Soi trực quan bằng `pdftoppm`:**
   ```bash
   pdftoppm -png -r 100 -f 1 -l 1 out.pdf pngs/page
   # Render thêm Trang 2 (đầu Chương 1), 2-3 trang giữa (hộp callout, công thức), và Trang cuối
   ```
   Mở các ảnh PNG bằng `view_file` để kiểm tra:
   - Trang 1: Mục lục nằm gọn 1 trang, không cắt chữ, tab chấm thẳng hàng.
   - Các hộp xám: Không bị kéo giãn chữ thưa bất thường.
   - Trang cuối: Độ phủ hợp lý, không bị rớt 1–2 dòng cộc lốc.

---

## Bước 5: Lưu trữ & Đẩy GitHub

1. Kiểm tra `git status -s`: Đảm bảo trong repo **chỉ có file `.docx` thành phẩm**, không lọt file `.py`, `.pdf`, `.png` vào repo.
2. Thực hiện `git add <ten_file>.docx && git commit -m "..." && git push origin HEAD`.
3. Báo cáo ngắn gọn cho người dùng: đường dẫn file, số trang thực tế, thống kê số ý/ví dụ/hộp liên hệ, bảng Mục lục rút gọn và commit hash/nhánh đã push.