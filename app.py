from __future__ import annotations

import hashlib
import io
import inspect
import math
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Iterable

import streamlit as st
from PIL import Image, ImageOps
from pypdf import PdfReader, PdfWriter
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas


APP_TITLE = "PDF Studio - Cat, ghep va chuyen doi tai lieu"
APP_VERSION = "1.2.0"
SUPPORTED_MERGE_TYPES = [
    "pdf",
    "doc",
    "docx",
    "odt",
    "rtf",
    "jpg",
    "jpeg",
    "png",
    "bmp",
    "tif",
    "tiff",
    "webp",
]
IMAGE_TYPES = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}
OFFICE_TYPES = {".doc", ".docx", ".odt", ".rtf"}

st.set_page_config(page_title=APP_TITLE, page_icon="📄", layout="wide")

st.markdown(
    """
    <style>
        .block-container {max-width: 1180px; padding-top: 1.5rem;}
        .small-note {font-size: 0.9rem; color: #5f6368;}
        div[data-testid="stAlert"] {border-radius: 12px;}
        div.stButton > button, div.stDownloadButton > button {border-radius: 10px;}
    </style>
    """,
    unsafe_allow_html=True,
)


def safe_filename(name: str) -> str:
    """Return a filesystem-safe file name while keeping Unicode letters."""
    name = Path(name).name.strip()
    name = re.sub(r"[\\/:*?\"<>|]+", "_", name)
    name = re.sub(r"\s+", " ", name)
    return name or "uploaded_file"


def save_uploaded_file(uploaded_file, folder: Path, index: int = 0) -> Path:
    name = safe_filename(uploaded_file.name)
    path = folder / f"{index:03d}_{name}"
    path.write_bytes(uploaded_file.getvalue())
    return path


def read_bytes(path: Path) -> bytes:
    return path.read_bytes()


def parse_page_ranges(spec: str, total_pages: int) -> list[list[int]]:
    """
    Parse: 1-3,5,8- or -4.
    Return a list of zero-based page groups, preserving the user's group order.
    """
    if total_pages <= 0:
        raise ValueError("PDF khong co trang nao.")

    spec = spec.strip().replace(" ", "")
    if not spec:
        raise ValueError("Vui long nhap pham vi trang, vi du: 1-3,5,8-10.")

    groups: list[list[int]] = []
    for token in spec.split(","):
        if not token:
            continue

        if "-" in token:
            if token.count("-") != 1:
                raise ValueError(f"Pham vi khong hop le: {token}")
            left, right = token.split("-", 1)
            start = int(left) if left else 1
            end = int(right) if right else total_pages
        else:
            start = end = int(token)

        if start < 1 or end < 1 or start > total_pages or end > total_pages:
            raise ValueError(
                f"Trang {token} nam ngoai PDF. File hien co {total_pages} trang."
            )
        if start > end:
            raise ValueError(f"Pham vi dao nguoc: {token}")

        groups.append(list(range(start - 1, end)))

    if not groups:
        raise ValueError("Khong tim thay trang hop le.")
    return groups


def decrypt_reader(reader: PdfReader, password: str | None) -> PdfReader:
    if not reader.is_encrypted:
        return reader
    if not password:
        raise ValueError("PDF duoc bao ve bang mat khau. Vui long nhap mat khau.")
    result = reader.decrypt(password)
    if result == 0:
        raise ValueError("Mat khau PDF khong dung.")
    return reader


def extract_pdf_pages(
    source: Path,
    page_indices: Iterable[int],
    output: Path,
    password: str | None = None,
) -> None:
    reader = decrypt_reader(PdfReader(str(source)), password)
    writer = PdfWriter()
    for index in page_indices:
        writer.add_page(reader.pages[index])
    with output.open("wb") as handle:
        writer.write(handle)


def merge_pdf_paths(
    pdf_paths: list[Path], output: Path, password: str | None = None
) -> None:
    writer = PdfWriter()
    for pdf_path in pdf_paths:
        reader = decrypt_reader(PdfReader(str(pdf_path)), password)
        for page in reader.pages:
            writer.add_page(page)
    with output.open("wb") as handle:
        writer.write(handle)


def find_libreoffice() -> str | None:
    candidates = [shutil.which("libreoffice"), shutil.which("soffice")]

    if platform.system() == "Windows":
        candidates.extend(
            [
                r"C:\Program Files\LibreOffice\program\soffice.exe",
                r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
            ]
        )
    elif platform.system() == "Darwin":
        candidates.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")

    for candidate in candidates:
        if candidate and Path(candidate).exists():
            return str(candidate)
    return None


def office_to_pdf(source: Path, output_dir: Path) -> Path:
    """Convert DOC/DOCX/ODT/RTF to PDF via LibreOffice, with Word fallback on Windows."""
    output_dir.mkdir(parents=True, exist_ok=True)
    soffice = find_libreoffice()

    if soffice:
        command = [
            soffice,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            str(output_dir),
            str(source),
        ]
        result = subprocess.run(
            command,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            timeout=180,
            check=False,
        )
        expected = output_dir / f"{source.stem}.pdf"
        if result.returncode == 0 and expected.exists():
            return expected
        raise RuntimeError(
            "LibreOffice khong chuyen duoc file. "
            f"Chi tiet: {(result.stderr or result.stdout).strip()}"
        )

    if platform.system() == "Windows" and source.suffix.lower() == ".docx":
        try:
            from docx2pdf import convert

            expected = output_dir / f"{source.stem}.pdf"
            convert(str(source), str(expected))
            if expected.exists():
                return expected
        except Exception as exc:  # noqa: BLE001
            raise RuntimeError(
                "Khong tim thay LibreOffice, va Microsoft Word/docx2pdf cung khong chuyen duoc DOCX."
            ) from exc

    raise RuntimeError(
        "Can cai LibreOffice de ghep file Word/ODT/RTF. "
        "Tren Windows, DOCX co the dung Microsoft Word + docx2pdf."
    )


def image_to_a4_pdf(source: Path, output: Path) -> None:
    """Place one image on one A4 page without cropping."""
    with Image.open(source) as original:
        image = ImageOps.exif_transpose(original)
        if image.mode in ("RGBA", "LA") or "transparency" in image.info:
            rgba = image.convert("RGBA")
            background = Image.new("RGB", rgba.size, "white")
            background.paste(rgba, mask=rgba.getchannel("A"))
            image = background
        else:
            image = image.convert("RGB")

        page_size = landscape(A4) if image.width > image.height else A4
        page_width, page_height = page_size
        margin = 24
        available_width = page_width - 2 * margin
        available_height = page_height - 2 * margin
        scale = min(available_width / image.width, available_height / image.height)
        draw_width = image.width * scale
        draw_height = image.height * scale
        x = (page_width - draw_width) / 2
        y = (page_height - draw_height) / 2

        pdf = canvas.Canvas(str(output), pagesize=page_size)
        pdf.drawImage(
            ImageReader(image),
            x,
            y,
            width=draw_width,
            height=draw_height,
            preserveAspectRatio=True,
            mask="auto",
        )
        pdf.showPage()
        pdf.save()


def convert_input_to_pdf(source: Path, workdir: Path) -> Path:
    suffix = source.suffix.lower()
    if suffix == ".pdf":
        return source
    if suffix in IMAGE_TYPES:
        output = workdir / f"{source.stem}_image.pdf"
        image_to_a4_pdf(source, output)
        return output
    if suffix in OFFICE_TYPES:
        return office_to_pdf(source, workdir / "office_pdf")
    raise ValueError(f"Dinh dang chua duoc ho tro: {suffix}")


def run_ocr(
    source: Path,
    output: Path,
    languages: list[str],
    force_ocr: bool,
) -> None:
    """Run OCRmyPDF in a child process to isolate OCR worker processes."""
    executable = shutil.which("ocrmypdf")
    command = [executable] if executable else [sys.executable, "-m", "ocrmypdf"]
    command.extend(
        [
            "--deskew",
            "--rotate-pages",
            "--optimize",
            "1",
            "--output-type",
            "pdf",
            "-l",
            "+".join(languages),
            "--force-ocr" if force_ocr else "--skip-text",
            str(source),
            str(output),
        ]
    )

    try:
        result = subprocess.run(
            command,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            timeout=900,
            check=False,
        )
    except FileNotFoundError as exc:
        raise RuntimeError(
            "Chua cai OCRmyPDF. Hay cai requirements.txt va cac goi he thong Tesseract, Ghostscript, qpdf."
        ) from exc

    if result.returncode != 0 or not output.exists():
        details = (result.stderr or result.stdout).strip()
        raise RuntimeError(
            "OCR that bai. Kiem tra Tesseract, goi ngon ngu vie/eng, Ghostscript va qpdf. "
            f"Chi tiet: {details}"
        )


def pdf_to_docx(source: Path, output: Path, start: int = 0, end: int | None = None) -> None:
    try:
        from pdf2docx import Converter
    except ImportError as exc:
        raise RuntimeError("Chua cai pdf2docx.") from exc

    converter = Converter(str(source))
    try:
        converter.convert(str(output), start=start, end=end, multi_processing=False)
    finally:
        converter.close()


def iter_table_paragraphs(table):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                yield paragraph
            for nested_table in cell.tables:
                yield from iter_table_paragraphs(nested_table)


def normalize_docx_fonts(docx_path: Path, font_name: str) -> None:
    """Set a widely available Unicode font, including East Asian font mapping."""
    from docx import Document
    from docx.oxml.ns import qn

    document = Document(str(docx_path))

    for style in document.styles:
        try:
            style.font.name = font_name
            style._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), font_name)
        except (AttributeError, ValueError):
            continue

    paragraphs = list(document.paragraphs)
    for table in document.tables:
        paragraphs.extend(iter_table_paragraphs(table))
    for section in document.sections:
        paragraphs.extend(section.header.paragraphs)
        paragraphs.extend(section.footer.paragraphs)
        for table in section.header.tables:
            paragraphs.extend(iter_table_paragraphs(table))
        for table in section.footer.tables:
            paragraphs.extend(iter_table_paragraphs(table))

    for paragraph in paragraphs:
        for run in paragraph.runs:
            run.font.name = font_name
            run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), font_name)

    document.save(str(docx_path))


def merge_docx_paths(
    docx_paths: list[Path],
    output: Path,
    page_break_between_files: bool = True,
) -> None:
    """Merge DOCX files while preserving styles, numbering, images, and relations."""
    if not docx_paths:
        raise ValueError("Vui long tai len it nhat mot file DOCX.")

    try:
        from docx import Document
        from docxcompose.composer import Composer
    except ImportError as exc:
        raise RuntimeError(
            "Chua cai docxcompose. Hay cai lai cac goi trong requirements.txt."
        ) from exc

    try:
        master = Document(str(docx_paths[0]))
        composer = Composer(master)

        for docx_path in docx_paths[1:]:
            if page_break_between_files:
                master.add_page_break()
            composer.append(Document(str(docx_path)))

        composer.save(str(output))
    except Exception as exc:  # noqa: BLE001
        raise RuntimeError(
            "Khong doc hoac ghep duoc mot trong cac file DOCX. "
            "Hay dam bao file khong bi hong va khong duoc bao ve bang mat khau."
        ) from exc


def zip_paths(paths: list[Path], output: Path) -> None:
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for path in paths:
            archive.write(path, arcname=path.name)


def human_size(byte_count: int) -> str:
    units = ["B", "KB", "MB", "GB"]
    size = float(byte_count)
    for unit in units:
        if size < 1024 or unit == units[-1]:
            return f"{size:.1f} {unit}"
        size /= 1024
    return f"{byte_count} B"



def file_fingerprint(data: bytes) -> str:
    """Create a short stable identifier used to avoid showing stale results."""
    return hashlib.sha256(data).hexdigest()[:16]


def _function_accepts_parameter(function, parameter_name: str) -> bool:
    """Check Streamlit API parameters without depending on one exact version."""
    try:
        return parameter_name in inspect.signature(function).parameters
    except (TypeError, ValueError):
        return False


def full_width_download_button(
    label: str,
    data: bytes,
    file_name: str,
    mime: str,
    *,
    key: str,
    button_type: str = "primary",
):
    """
    Render a download button compatible with old and new Streamlit versions.

    Newer Streamlit releases accept width="stretch". Older releases use
    use_container_width=True and raise TypeError when width is supplied.
    """
    kwargs = {
        "label": label,
        "data": data,
        "file_name": file_name,
        "mime": mime,
        "key": key,
    }
    if _function_accepts_parameter(st.download_button, "type"):
        kwargs["type"] = button_type
    if _function_accepts_parameter(st.download_button, "on_click"):
        kwargs["on_click"] = "ignore"
    if _function_accepts_parameter(st.download_button, "width"):
        kwargs["width"] = "stretch"
    elif _function_accepts_parameter(st.download_button, "use_container_width"):
        kwargs["use_container_width"] = True
    return st.download_button(**kwargs)


def show_responsive_image(image_data: bytes, caption: str) -> None:
    """Render an image using the width option supported by the installed Streamlit."""
    kwargs = {"image": image_data, "caption": caption}
    if _function_accepts_parameter(st.image, "use_container_width"):
        kwargs["use_container_width"] = True
    elif _function_accepts_parameter(st.image, "use_column_width"):
        kwargs["use_column_width"] = True
    else:
        kwargs["width"] = 240
    st.image(**kwargs)


@st.cache_data(show_spinner=False, max_entries=512)
def render_pdf_page_preview(
    pdf_bytes: bytes,
    page_index: int,
    password: str,
    selected: bool,
    zoom: float = 1.15,
) -> bytes:
    """Render one PDF page to a bordered PNG thumbnail using PyMuPDF."""
    try:
        import fitz
    except ImportError as exc:
        raise RuntimeError("Chua cai PyMuPDF. Hay chay: pip install PyMuPDF") from exc

    document = fitz.open(stream=pdf_bytes, filetype="pdf")
    try:
        if document.needs_pass:
            if not password or document.authenticate(password) <= 0:
                raise ValueError("Can mat khau dung de xem truoc PDF.")
        if page_index < 0 or page_index >= document.page_count:
            raise ValueError("Trang xem truoc nam ngoai PDF.")

        page = document.load_page(page_index)
        pixmap = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        raw_png = pixmap.tobytes("png")
    finally:
        document.close()

    with Image.open(io.BytesIO(raw_png)) as image:
        image = image.convert("RGB")
        border_color = "#22c55e" if selected else "#6b7280"
        bordered = ImageOps.expand(image, border=8 if selected else 4, fill=border_color)
        output = io.BytesIO()
        bordered.save(output, format="PNG", optimize=True)
        return output.getvalue()


def unique_pages_from_groups(groups: list[list[int]]) -> list[int]:
    """Flatten page groups while preserving order and removing duplicates."""
    selected_pages: list[int] = []
    seen: set[int] = set()
    for group in groups:
        for page in group:
            if page not in seen:
                selected_pages.append(page)
                seen.add(page)
    return selected_pages


def render_cut_preview(
    pdf_bytes: bytes,
    total_pages: int,
    selected_pages: list[int],
    password: str,
    file_key: str,
) -> None:
    """Show paginated thumbnails and mark the pages included in the cut range."""
    with st.expander("👁️ Xem truoc trang PDF", expanded=True):
        selected_set = set(selected_pages)
        if selected_pages:
            page_numbers = ", ".join(str(page + 1) for page in selected_pages[:40])
            suffix = "..." if len(selected_pages) > 40 else ""
            st.success(
                f"Da chon **{len(selected_pages)}/{total_pages} trang**: "
                f"{page_numbers}{suffix}"
            )
        else:
            st.warning("Chua co trang hop le de xem truoc.")

        preview_filter = st.radio(
            "Trang hien thi",
            ["Tat ca trang", "Chi cac trang da chon"],
            horizontal=True,
            key=f"preview_filter_{file_key}",
        )
        page_indices = (
            selected_pages if preview_filter.startswith("Chi") else list(range(total_pages))
        )
        if not page_indices:
            return

        controls = st.columns([2, 2, 3])
        with controls[0]:
            thumbnails_per_batch = st.selectbox(
                "So trang moi luot",
                [4, 8, 12, 16],
                index=1,
                key=f"preview_size_{file_key}",
            )
        batch_count = max(1, math.ceil(len(page_indices) / thumbnails_per_batch))
        with controls[1]:
            batch_key = (
                f"preview_batch_{file_key}_{preview_filter}_{thumbnails_per_batch}"
            )
            current_batch = int(st.session_state.get(batch_key, 1))
            if current_batch > batch_count:
                st.session_state[batch_key] = batch_count
            elif current_batch < 1:
                st.session_state[batch_key] = 1
            batch_number = st.number_input(
                "Luot xem",
                min_value=1,
                max_value=batch_count,
                value=1,
                step=1,
                key=batch_key,
            )
        with controls[2]:
            first_position = (batch_number - 1) * thumbnails_per_batch + 1
            last_position = min(batch_number * thumbnails_per_batch, len(page_indices))
            st.markdown(
                f"<div style='padding-top:2rem'>Dang hien thi muc "
                f"<b>{first_position}-{last_position}</b> / {len(page_indices)}</div>",
                unsafe_allow_html=True,
            )

        start = (batch_number - 1) * thumbnails_per_batch
        visible_pages = page_indices[start : start + thumbnails_per_batch]
        columns = st.columns(min(4, len(visible_pages)))
        for position, page_index in enumerate(visible_pages):
            with columns[position % len(columns)]:
                is_selected = page_index in selected_set
                try:
                    preview_png = render_pdf_page_preview(
                        pdf_bytes,
                        page_index,
                        password,
                        is_selected,
                    )
                    status = "DA CHON" if is_selected else "Khong chon"
                    show_responsive_image(
                        preview_png,
                        caption=f"Trang {page_index + 1} - {status}",
                    )
                except Exception as exc:  # noqa: BLE001
                    st.error(f"Khong xem truoc duoc trang {page_index + 1}: {exc}")


st.title("📄 PDF Studio")
st.caption(
    f"Cat PDF • Ghep PDF/Word/anh • Ghep DOCX • PDF sang Word • "
    f"OCR tieng Viet va tieng Anh • v{APP_VERSION}"
)

with st.expander("Luu y de han che loi font va ky tu", expanded=False):
    st.markdown(
        """
        - PDF dien tu: chuyen truc tiep bang `pdf2docx`, thuong giu bo cuc va Unicode tot.
        - PDF scan/anh: bat OCR va chon `Vietnamese + English`.
        - Tuy chon chuan hoa font se doi Word sang Arial/Times New Roman/Calibri de tranh thieu glyph.
        - Khong cong cu nao dam bao 100% bo cuc voi moi PDF, nhat la file co font ma hoa rieng, cong thuc, bang phuc tap hoac chu viet tay.
        """
    )

cut_tab, merge_tab, docx_merge_tab, convert_tab = st.tabs(
    [
        "✂️ Cat / tach PDF",
        "🧩 Ghep file thanh PDF",
        "📚 Ghep DOCX",
        "📝 PDF sang Word",
    ]
)

with cut_tab:
    st.subheader("Cat hoac tach trang PDF")
    cut_file = st.file_uploader("Tai len mot file PDF", type=["pdf"], key="cut_pdf")

    if cut_file:
        try:
            reader = PdfReader(io.BytesIO(cut_file.getvalue()))
            encrypted = reader.is_encrypted
            total_pages = len(reader.pages) if not encrypted else None
        except Exception as exc:  # noqa: BLE001
            st.error(f"Khong doc duoc PDF: {exc}")
            total_pages = None
            encrypted = False

        password = st.text_input(
            "Mat khau PDF (neu co)", type="password", key="cut_password"
        )

        if encrypted and password:
            try:
                reader = decrypt_reader(PdfReader(io.BytesIO(cut_file.getvalue())), password)
                total_pages = len(reader.pages)
            except Exception as exc:  # noqa: BLE001
                st.warning(str(exc))

        if total_pages:
            pdf_bytes = cut_file.getvalue()
            cut_file_key = file_fingerprint(pdf_bytes)

            # Remove an old result when a different source PDF is uploaded.
            if st.session_state.get("cut_active_file") != cut_file_key:
                st.session_state["cut_active_file"] = cut_file_key
                st.session_state.pop("cut_result", None)
                st.session_state.pop("cut_result_name", None)

            st.info(f"File co **{total_pages} trang** • {human_size(cut_file.size)}")
            ranges = st.text_input(
                "Pham vi trang",
                value=f"1-{total_pages}",
                help="Vi du: 1-3,5,8-10. Co the dung 8- de lay tu trang 8 den het.",
                key=f"cut_ranges_{cut_file_key}",
            )

            preview_groups: list[list[int]] = []
            selected_preview_pages: list[int] = []
            try:
                preview_groups = parse_page_ranges(ranges, total_pages)
                selected_preview_pages = unique_pages_from_groups(preview_groups)
            except Exception as exc:  # noqa: BLE001
                st.warning(f"Pham vi trang chua hop le: {exc}")

            render_cut_preview(
                pdf_bytes,
                total_pages,
                selected_preview_pages,
                password or "",
                cut_file_key,
            )

            cut_mode = st.radio(
                "Kieu dau ra",
                ["Gop cac trang da chon vao 1 PDF", "Moi pham vi thanh 1 PDF va tai ZIP"],
                horizontal=True,
            )

            if st.button("Xu ly PDF", type="primary", key="cut_action"):
                try:
                    groups = parse_page_ranges(ranges, total_pages)
                    with tempfile.TemporaryDirectory() as tmp:
                        workdir = Path(tmp)
                        source = save_uploaded_file(cut_file, workdir)

                        if cut_mode.startswith("Gop"):
                            selected_pages = unique_pages_from_groups(groups)
                            output = workdir / f"{Path(cut_file.name).stem}_selected.pdf"
                            extract_pdf_pages(source, selected_pages, output, password or None)
                            st.session_state["cut_result"] = read_bytes(output)
                            st.session_state["cut_result_name"] = output.name
                        else:
                            outputs: list[Path] = []
                            for index, group in enumerate(groups, start=1):
                                first = group[0] + 1
                                last = group[-1] + 1
                                output = workdir / (
                                    f"{Path(cut_file.name).stem}_part_{index}_{first}-{last}.pdf"
                                )
                                extract_pdf_pages(source, group, output, password or None)
                                outputs.append(output)
                            zip_output = workdir / f"{Path(cut_file.name).stem}_split.zip"
                            zip_paths(outputs, zip_output)
                            st.session_state["cut_result"] = read_bytes(zip_output)
                            st.session_state["cut_result_name"] = zip_output.name
                    st.success("Da xu ly xong.")
                except Exception as exc:  # noqa: BLE001
                    st.error(f"Khong the cat PDF: {exc}")

            if "cut_result" in st.session_state:
                output_name = st.session_state["cut_result_name"]
                full_width_download_button(
                    "⬇️ Tai ket qua",
                    data=st.session_state["cut_result"],
                    file_name=output_name,
                    mime="application/zip" if output_name.endswith(".zip") else "application/pdf",
                    key=f"download_cut_{cut_file_key}_{output_name}",
                )

with merge_tab:
    st.subheader("Ghep PDF, Word va anh thanh mot PDF")
    merge_files = st.file_uploader(
        "Tai len nhieu file",
        type=SUPPORTED_MERGE_TYPES,
        accept_multiple_files=True,
        key="merge_files",
        help="Ho tro PDF, DOC, DOCX, ODT, RTF, JPG, PNG, TIFF, BMP, WEBP.",
    )

    if merge_files:
        st.caption("Dat thu tu xuat hien cua tung file. So nho hon se duoc ghep truoc.")
        ordered_items = []
        for index, uploaded in enumerate(merge_files, start=1):
            col_name, col_order = st.columns([4, 1])
            with col_name:
                st.write(f"**{uploaded.name}**  ·  {human_size(uploaded.size)}")
            with col_order:
                order = st.number_input(
                    "Thu tu",
                    min_value=1,
                    max_value=len(merge_files),
                    value=index,
                    step=1,
                    key=f"merge_order_{index}_{uploaded.name}",
                    label_visibility="collapsed",
                )
            ordered_items.append((order, index, uploaded))

        merge_password = st.text_input(
            "Mat khau chung cho cac PDF duoc bao ve (neu co)",
            type="password",
            key="merge_password",
        )

        if st.button("Ghep thanh PDF", type="primary", key="merge_action"):
            try:
                ordered_items.sort(key=lambda item: (item[0], item[1]))
                with tempfile.TemporaryDirectory() as tmp:
                    workdir = Path(tmp)
                    pdf_paths: list[Path] = []
                    progress = st.progress(0, text="Dang chuan bi file...")

                    for position, (_, original_index, uploaded) in enumerate(
                        ordered_items, start=1
                    ):
                        source = save_uploaded_file(uploaded, workdir, original_index)
                        pdf_paths.append(convert_input_to_pdf(source, workdir))
                        progress.progress(
                            position / (len(ordered_items) + 1),
                            text=f"Dang chuyen doi: {uploaded.name}",
                        )

                    output = workdir / "merged_document.pdf"
                    merge_pdf_paths(pdf_paths, output, merge_password or None)
                    progress.progress(1.0, text="Hoan tat")
                    st.session_state["merge_result"] = read_bytes(output)
                st.success("Da ghep xong tat ca file.")
            except Exception as exc:  # noqa: BLE001
                st.error(f"Khong the ghep file: {exc}")

        if "merge_result" in st.session_state:
            full_width_download_button(
                "⬇️ Tai PDF da ghep",
                data=st.session_state["merge_result"],
                file_name="merged_document.pdf",
                mime="application/pdf",
                key="download_merged_pdf",
            )

with docx_merge_tab:
    st.subheader("Ghep nhieu file DOCX thanh mot file DOCX")
    docx_merge_files = st.file_uploader(
        "Tai len nhieu file DOCX",
        type=["docx"],
        accept_multiple_files=True,
        key="docx_merge_files",
        help="Noi dung, bang, anh, style va danh sach danh so se duoc giu lai toi da.",
    )

    if docx_merge_files:
        st.caption("Dat thu tu xuat hien cua tung file. So nho hon se duoc ghep truoc.")
        docx_ordered_items = []
        for index, uploaded in enumerate(docx_merge_files, start=1):
            col_name, col_order = st.columns([4, 1])
            with col_name:
                st.write(f"**{uploaded.name}**  ·  {human_size(uploaded.size)}")
            with col_order:
                order = st.number_input(
                    "Thu tu",
                    min_value=1,
                    max_value=len(docx_merge_files),
                    value=index,
                    step=1,
                    key=f"docx_merge_order_{index}_{uploaded.name}",
                    label_visibility="collapsed",
                )
            docx_ordered_items.append((order, index, uploaded))

        page_break_between_files = st.checkbox(
            "Bat dau moi file tren mot trang moi",
            value=True,
            key="docx_merge_page_break",
        )

        current_upload_fingerprint = hashlib.sha256()
        for uploaded in docx_merge_files:
            current_upload_fingerprint.update(uploaded.name.encode("utf-8"))
            current_upload_fingerprint.update(uploaded.getvalue())
        for order, original_index, _ in docx_ordered_items:
            current_upload_fingerprint.update(f"{order}:{original_index}".encode("ascii"))
        current_upload_fingerprint.update(str(page_break_between_files).encode("ascii"))
        docx_merge_key = current_upload_fingerprint.hexdigest()[:16]

        if st.session_state.get("docx_merge_active_config") != docx_merge_key:
            st.session_state["docx_merge_active_config"] = docx_merge_key
            st.session_state.pop("docx_merge_result", None)

        if st.button("Ghep thanh DOCX", type="primary", key="docx_merge_action"):
            try:
                docx_ordered_items.sort(key=lambda item: (item[0], item[1]))
                with tempfile.TemporaryDirectory() as tmp:
                    workdir = Path(tmp)
                    docx_paths: list[Path] = []
                    progress = st.progress(0, text="Dang chuan bi file DOCX...")

                    for position, (_, original_index, uploaded) in enumerate(
                        docx_ordered_items, start=1
                    ):
                        docx_paths.append(
                            save_uploaded_file(uploaded, workdir, original_index)
                        )
                        progress.progress(
                            position / (len(docx_ordered_items) + 1),
                            text=f"Dang doc: {uploaded.name}",
                        )

                    output = workdir / "merged_document.docx"
                    merge_docx_paths(
                        docx_paths,
                        output,
                        page_break_between_files=page_break_between_files,
                    )
                    progress.progress(1.0, text="Hoan tat")
                    st.session_state["docx_merge_result"] = read_bytes(output)
                st.success("Da ghep xong tat ca file DOCX.")
            except Exception as exc:  # noqa: BLE001
                st.error(f"Khong the ghep DOCX: {exc}")

        if "docx_merge_result" in st.session_state:
            full_width_download_button(
                "⬇️ Tai DOCX da ghep",
                data=st.session_state["docx_merge_result"],
                file_name="merged_document.docx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "wordprocessingml.document"
                ),
                key=f"download_merged_docx_{docx_merge_key}",
            )

with convert_tab:
    st.subheader("Chuyen PDF sang Word (.docx)")
    convert_file = st.file_uploader(
        "Tai len mot file PDF", type=["pdf"], key="convert_pdf"
    )

    if convert_file:
        convert_password = st.text_input(
            "Mat khau PDF (neu co)", type="password", key="convert_password"
        )

        try:
            reader = PdfReader(io.BytesIO(convert_file.getvalue()))
            if reader.is_encrypted and convert_password:
                reader = decrypt_reader(reader, convert_password)
            page_count = len(reader.pages) if not reader.is_encrypted else None
        except Exception as exc:  # noqa: BLE001
            page_count = None
            st.warning(f"Chua doc duoc so trang: {exc}")

        if page_count:
            st.info(f"File co **{page_count} trang** • {human_size(convert_file.size)}")

        use_ocr = st.checkbox(
            "Bat OCR cho PDF scan/anh",
            value=False,
            help="OCR se lam file co lop van ban Unicode truoc khi chuyen sang Word.",
        )

        col_lang, col_force = st.columns(2)
        with col_lang:
            language_option = st.selectbox(
                "Ngon ngu OCR",
                ["Vietnamese + English", "Vietnamese", "English"],
                disabled=not use_ocr,
            )
        with col_force:
            force_ocr = st.checkbox(
                "OCR lai toan bo trang",
                value=False,
                disabled=not use_ocr,
                help="Chi bat khi PDF co lop text loi. OCR lai co the lam giam do net chu goc.",
            )

        normalize_font = st.checkbox(
            "Chuan hoa font trong Word",
            value=True,
            help="Giup han che loi ky tu do font hiem/khong co tren may nguoi doc.",
        )
        font_name = st.selectbox(
            "Font Word",
            ["Arial", "Times New Roman", "Calibri"],
            disabled=not normalize_font,
        )

        if page_count:
            convert_range = st.text_input(
                "Trang can chuyen",
                value=f"1-{page_count}",
                help="pdf2docx xu ly lien tuc tu trang dau den trang cuoi. Nhap mot pham vi, vi du 2-15.",
            )
        else:
            convert_range = ""

        if st.button("Chuyen sang Word", type="primary", key="convert_action"):
            try:
                with tempfile.TemporaryDirectory() as tmp:
                    workdir = Path(tmp)
                    source = save_uploaded_file(convert_file, workdir)

                    reader = decrypt_reader(PdfReader(str(source)), convert_password or None)
                    total = len(reader.pages)

                    if convert_range.strip():
                        groups = parse_page_ranges(convert_range, total)
                        if len(groups) != 1:
                            raise ValueError(
                                "Muc PDF sang Word chi nhan mot pham vi lien tuc, vi du 1-10."
                            )
                        selected = groups[0]
                        if selected != list(range(selected[0], selected[-1] + 1)):
                            raise ValueError("Pham vi trang phai lien tuc.")
                        start = selected[0]
                        end = selected[-1] + 1
                    else:
                        start, end = 0, total

                    # Write a decrypted/selected PDF first so downstream tools do not need a password.
                    prepared_pdf = workdir / "prepared.pdf"
                    extract_pdf_pages(source, range(start, end), prepared_pdf, convert_password or None)

                    input_for_conversion = prepared_pdf
                    progress = st.progress(0.15, text="Dang chuan bi PDF...")

                    if use_ocr:
                        language_map = {
                            "Vietnamese + English": ["vie", "eng"],
                            "Vietnamese": ["vie"],
                            "English": ["eng"],
                        }
                        ocr_pdf = workdir / "ocr.pdf"
                        progress.progress(0.35, text="Dang OCR van ban...")
                        run_ocr(
                            prepared_pdf,
                            ocr_pdf,
                            language_map[language_option],
                            force_ocr,
                        )
                        input_for_conversion = ocr_pdf

                    output = workdir / f"{Path(convert_file.name).stem}.docx"
                    progress.progress(0.65, text="Dang tao file Word...")
                    pdf_to_docx(input_for_conversion, output, start=0, end=None)

                    if normalize_font:
                        progress.progress(0.9, text=f"Dang chuan hoa font {font_name}...")
                        normalize_docx_fonts(output, font_name)

                    progress.progress(1.0, text="Hoan tat")
                    st.session_state["docx_result"] = read_bytes(output)
                    st.session_state["docx_result_name"] = output.name
                st.success("Da chuyen sang Word.")
            except Exception as exc:  # noqa: BLE001
                st.error(f"Khong the chuyen PDF sang Word: {exc}")

        if "docx_result" in st.session_state:
            full_width_download_button(
                "⬇️ Tai file Word",
                data=st.session_state["docx_result"],
                file_name=st.session_state["docx_result_name"],
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key="download_docx_result",
            )

st.divider()
st.caption(
    "Xu ly trong thu muc tam cua phien lam viec. File khong duoc luu co dinh boi ma nguon nay."
)
