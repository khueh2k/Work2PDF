# Folder2PDF

Xuất **cả một thư mục** chứa Word, Excel, PowerPoint, draw.io… sang PDF. Cấu trúc thư mục con được giữ nguyên, và có thể gộp tất cả thành một file PDF có bookmark.

| Loại file | Đuôi | Chuyển bằng |
|---|---|---|
| Word | doc, docx, docm, dot, dotx, odt, rtf, txt | LibreOffice / MS Office |
| Excel | xls, xlsx, xlsm, xlsb, ods, csv (**tất cả các sheet**) | LibreOffice / MS Office |
| PowerPoint | ppt, pptx, pptm, pps, ppsx, odp | LibreOffice / MS Office |
| Visio / Draw | vsd, vsdx, odg | LibreOffice |
| draw.io | .drawio, .dio, .drawio.xml/.svg/.png (**tất cả các trang**) | draw.io Desktop |
| Ảnh (tuỳ chọn) | png, jpg, bmp, gif, tiff, webp | Pillow |
| PDF (tuỳ chọn) | pdf | sao chép nguyên bản |

## 1. Cài đặt

1. **Python 3.9+**: https://www.python.org/downloads/ (trên Windows, nhớ tick *Add Python to PATH*)
2. **LibreOffice** (miễn phí, để chuyển Word/Excel/PowerPoint): https://www.libreoffice.org/download
   *Trên Windows có cài Microsoft Office thì có thể dùng Office thay LibreOffice (xem mục 4).*
3. **draw.io Desktop** (để chuyển file .drawio): https://github.com/jgraph/drawio-desktop/releases
4. Thư viện Python:
   ```bash
   pip install -r requirements.txt
   ```

Kiểm tra xem các chương trình đã được tìm thấy chưa:
```bash
python run.py --check
```

## 2. Dùng giao diện

- **Windows**: nhấp đúp `Folder2PDF.bat`
- **macOS / Linux**: `python3 run.py`

Chọn thư mục nguồn, rồi bấm **Bắt đầu chuyển đổi**. PDF mặc định được lưu vào `<thư_mục>_pdf` nằm cạnh thư mục nguồn.

## 3. Dùng dòng lệnh

```bash
python run.py "D:\TaiLieu" -o "D:\TaiLieu_PDF"
```

Ví dụ hay dùng:

```bash
# Gộp tất cả thành 1 file (mỗi file gốc là một bookmark)
python run.py "D:\TaiLieu" --merge "D:\TaiLieu_TONG_HOP.pdf"

# Chuyển lại toàn bộ, 4 luồng song song, kèm ảnh và PDF có sẵn
python run.py "D:\TaiLieu" --force -j 4 --images --copy-pdf

# Chỉ thư mục gốc, bỏ qua draw.io
python run.py "D:\TaiLieu" --no-recursive --no-drawio
```

| Tuỳ chọn | Ý nghĩa |
|---|---|
| `-o, --output` | Thư mục đích (mặc định `<nguồn>_pdf`) |
| `--merge FILE.pdf` | Gộp mọi PDF thành 1 file có bookmark |
| `--force` | Chuyển lại cả file đã có PDF mới hơn (mặc định thì bỏ qua) |
| `-j N` | Số file xử lý song song |
| `--engine auto\|libreoffice\|msoffice` | Engine cho file Office |
| `--images`, `--copy-pdf` | Chuyển thêm ảnh / sao chép PDF có sẵn |
| `--no-recursive`, `--no-office`, `--no-drawio` | Giới hạn phạm vi |
| `--crop` | Cắt sát nội dung khi xuất draw.io |
| `--soffice PATH`, `--drawio PATH` | Đường dẫn chương trình nếu không tự dò được |
| `--timeout S` | Thời gian tối đa cho mỗi file (mặc định 300 giây) |

Mã thoát là `0` khi mọi file đều thành công, `1` khi có file lỗi (danh sách lỗi được in ở cuối).

## 4. Dùng Microsoft Office (Windows)

Nếu file được dàn trang phức tạp, Office cho kết quả giống bản gốc nhất:
```bash
pip install pywin32
python run.py "D:\TaiLieu" --engine msoffice
```
Với `--engine auto`, chương trình dùng LibreOffice nếu có, và chỉ dùng Office khi không tìm thấy LibreOffice. Office chạy tuần tự từng file vì nó không ổn định khi chạy song song.

## 5. Đóng gói thành file .exe

Nhấp đúp `build_exe.bat`, sẽ tạo ra `dist\Folder2PDF.exe`. Máy dùng file exe không cần cài Python, nhưng vẫn cần LibreOffice hoặc Office, và draw.io Desktop.

## Ghi chú

- Hai file trùng tên khác đuôi trong cùng thư mục (vd. `bao_cao.docx` và `bao_cao.xlsx`) sẽ thành `bao_cao_docx.pdf` và `bao_cao_xlsx.pdf`.
- Các file khoá tạm của Office (`~$...`, `.~lock...`) và thư mục `.git`, `node_modules`, `__pycache__` được bỏ qua.
- Với Excel, vùng in (Print Area) và thiết lập trang trong file sẽ được dùng. Nếu bảng bị cắt sang nhiều trang, hãy đặt *Fit to page width* trong Excel trước khi chuyển.
- Trên Linux không có màn hình, draw.io được chạy qua `xvfb-run` nếu máy có cài.
