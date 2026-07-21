# PDF Studio - Streamlit v1.1.0

Ung dung co 3 nhom tinh nang:

1. Cat/trich xuat trang PDF hoac tach tung pham vi thanh file ZIP.
2. Ghep PDF, Word (`.doc`, `.docx`, `.odt`, `.rtf`) va anh (`jpg`, `png`, `tiff`, `bmp`, `webp`) thanh PDF.
3. Chuyen PDF sang Word, co OCR tieng Viet/Anh va chuan hoa font.

## Cap nhat v1.1.0

- Sua loi `download_button() got an unexpected keyword argument 'width'` tren cac ban Streamlit cu.
- Nut tai xuong tu dong dung `width="stretch"` hoac `use_container_width=True` tuy phien ban Streamlit dang cai.
- Them xem truoc trang PDF trong muc Cat PDF.
- Trang duoc chon co vien xanh va nhan `DA CHON`; trang khong chon co vien xam.
- Co the xem tat ca trang hoac chi cac trang da chon.
- Co phan trang xem truoc 4, 8, 12 hoac 16 trang moi luot de tranh cham voi PDF dai.
- Tu dong an ket qua cu khi tai len mot PDF khac.

## 1. Cai tren Windows

### Buoc 1 - Cai Python
Khuyen dung Python 3.11 hoac 3.12. Python 3.13 co the chua tuong thich tot voi mot so thu vien PDF/OCR.

### Buoc 2 - Cai LibreOffice
LibreOffice duoc dung de chuyen Word/ODT/RTF sang PDF truoc khi ghep.

### Buoc 3 - Cai OCR (neu can PDF scan)
Cai:
- Tesseract OCR, kem language pack Vietnamese (`vie`) va English (`eng`).
- Ghostscript.
- qpdf.

Bao dam cac chuong trinh tren co trong bien moi truong `PATH`.

### Buoc 4 - Cai hoac cap nhat thu vien Python

```bash
python -m venv .venv
.venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt --upgrade
```

### Buoc 5 - Chay app

```bash
streamlit run app.py
```

## 2. Cach xem truoc trang truoc khi cat

1. Tai PDF len.
2. Nhap pham vi, vi du `1-3,5,8-10`.
3. Mo muc `Xem truoc trang PDF`.
4. Trang co vien xanh va nhan `DA CHON` se duoc dua vao file dau ra.
5. Chon `Chi cac trang da chon` de kiem tra nhanh noi dung truoc khi bam `Xu ly PDF`.

## 3. Cai tren Ubuntu/Debian

```bash
sudo apt update
sudo apt install -y libreoffice tesseract-ocr tesseract-ocr-vie ghostscript qpdf unpaper
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
pip install -r requirements.txt --upgrade
streamlit run app.py
```

## 4. Streamlit Community Cloud

- Day toan bo thu muc len GitHub.
- Chon `app.py` lam main file.
- `packages.txt` se yeu cau cac goi he thong.
- LibreOffice va OCR kha nang, nen deploy co the cham hoac vuot tai nguyen tuy he thong.
- Voi nhu cau noi bo/on dinh, nen deploy bang Docker, VPS hoac chay tren may cong ty.

## 5. Luu y ve "khong loi font/ky tu"

- App giu Unicode va co tuy chon OCR `vie + eng`.
- Chuan hoa font sang Arial/Times New Roman/Calibri giup giam loi glyph tren may khac.
- Khong co bo chuyen doi nao dam bao tuyet doi voi tat ca PDF. Cac truong hop kho gom: font subset/ma hoa rieng, PDF bi hong, cong thuc, bang phuc tap, chu viet tay, scan mo/nghieng, va bo cuc nhieu cot.
- PDF dien tu nen thu chuyen khong OCR truoc. PDF scan moi bat OCR.
