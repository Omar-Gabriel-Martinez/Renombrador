import os
import re
import fitz  # PyMuPDF
import tempfile
import contextlib

import config

try:
    # Evita que MuPDF imprima "MuPDF error: ..." y "MuPDF warning: ..."
    fitz.TOOLS.mupdf_display_errors(False)
    fitz.TOOLS.mupdf_display_warnings(False)
except Exception:
    pass

# Utilidad: suprimir mensajes nativos en stderr durante operaciones críticas
@contextlib.contextmanager
def _suppress_mupdf_stderr():
    try:
        devnull = open(os.devnull, 'w')
        old_stderr_fd = os.dup(2)
        os.dup2(devnull.fileno(), 2)
        try:
            yield
        finally:
            try:
                os.dup2(old_stderr_fd, 2)
            finally:
                os.close(old_stderr_fd)
                devnull.close()
    except Exception:
        yield


def _normalize_text(text: str) -> str:
    text = text.replace('\r', ' ').replace('\n', ' ').replace('\t', ' ')
    return re.sub(r'\s+', ' ', text).strip()


def get_page_text(pdf_path: str, page_index: int = 0, normalize: bool = True) -> str:
    """Devuelve el texto de la página indicada (0-based). Mensajes MuPDF suprimidos."""
    with _suppress_mupdf_stderr():
        with fitz.open(pdf_path) as doc:
            if page_index < 0 or page_index >= doc.page_count:
                return ""
            page = doc.load_page(page_index)
            txt = page.get_text("text") or ""
    return _normalize_text(txt) if normalize else txt


def iterate_pages_texts(pdf_path: str, normalize: bool = True):
    """Itera todas las páginas de un PDF (mensajes MuPDF suprimidos)."""
    out = []
    with _suppress_mupdf_stderr():
        with fitz.open(pdf_path) as doc:
            for i in range(doc.page_count):
                page = doc.load_page(i)
                txt = page.get_text("text") or ""
                out.append(_normalize_text(txt) if normalize else txt)
    return out


def get_page_count(pdf_path: str) -> int:
    """Devuelve el número de páginas del PDF con mensajes MuPDF suprimidos."""
    with _suppress_mupdf_stderr():
        with fitz.open(pdf_path) as doc:
            return doc.page_count


def _to_zero_based_index(doc, page_ref):
    if 1 <= page_ref <= doc.page_count:
        return page_ref - 1
    if 0 <= page_ref < doc.page_count:
        return page_ref
    raise ValueError(f"Página fuera de rango: {page_ref} (doc tiene {doc.page_count} páginas)")


def extract_single_page_to(src_pdf: str, page_ref: int, dest_pdf: str, raster_dpi: int = None):
    if raster_dpi is None:
        raster_dpi = getattr(config, "DEFAULT_RASTER_DPI", 150)

    # Intento 1: insert_pdf directo
    try:
        with _suppress_mupdf_stderr():
            with fitz.open(src_pdf) as src, fitz.open() as out:
                idx0 = _to_zero_based_index(src, page_ref)
                out.insert_pdf(src, from_page=idx0, to_page=idx0)
                out.save(dest_pdf)
                return
    except Exception as e1:
        last_err = e1

    # Intento 2: reparar y reintentar
    tmp_path = None
    try:
        with _suppress_mupdf_stderr():
            with fitz.open(src_pdf) as src:
                with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmpf:
                    tmp_path = tmpf.name
                src.save(tmp_path, garbage=3, clean=True)

            with fitz.open(tmp_path) as repaired, fitz.open() as out:
                idx0 = _to_zero_based_index(repaired, page_ref)
                out.insert_pdf(repaired, from_page=idx0, to_page=idx0)
                out.save(dest_pdf)
                return
    except Exception as e2:
        last_err = e2
    finally:
        try:
            if tmp_path and os.path.exists(tmp_path):
                os.remove(tmp_path)
        except Exception:
            pass

    # Intento 3: raster
    try:
        with _suppress_mupdf_stderr():
            with fitz.open(src_pdf) as src, fitz.open() as out:
                idx0 = _to_zero_based_index(src, page_ref)
                page = src.load_page(idx0)
                pix = page.get_pixmap(dpi=raster_dpi)
                rect = page.rect
                outpage = out.new_page(width=rect.width, height=rect.height)
                outpage.insert_image(rect, pixmap=pix)
                out.save(dest_pdf)
                return
    except Exception as e3:
        raise RuntimeError(f"Falló la extracción (insert/repair/raster). Último error: {e3}") from last_err


def extraer_numero_archivo(filepath: str) -> str:
    name = os.path.splitext(os.path.basename(filepath))[0]

    # 1) Paréntesis
    m = re.search(r'\((\d+)\)', name)
    if m:
        return m.group(1)
    # 2) Corchetes
    m = re.search(r'\[(\d+)\]', name)
    if m:
        return m.group(1)
    # 3) Número inicial
    m = re.match(r'^(\d+)(?:[_\-\s]|$)', name)
    if m:
        return m.group(1)
    return ""
'''
def extraer_numero_archivo(filepath: str) -> str:
    name = os.path.splitext(os.path.basename(filepath))[0]
    m = re.match(r'^(\d+)(?:[_\-\s]|$)', name)
    return m.group(1) if m else ""
'''