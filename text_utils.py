import os
import re
import sys
import unicodedata
import subprocess
import config

def strip_accents(s: str) -> str:
    return ''.join(c for c in unicodedata.normalize('NFKD', s) if not unicodedata.combining(c))

def sanitize_filename(name: str, keep_spaces=True) -> str:
    """Limpia un nombre de archivo eliminando caracteres ilegales y acentos.
    Si keep_spaces=True, conserva espacios (sin convertir a '_').
    """
    if not isinstance(name, str):
        name = str(name or "")
    name = strip_accents(name)
    # Quitar caracteres ilegales
    name = re.sub(r'[\\/:*?"<>|]', '', name)
    # Normalizar espacios
    name = re.sub(r'\s+', ' ', name).strip()
    if not keep_spaces:
        name = name.replace(' ', '_')
        name = re.sub(r'_+', '_', name).strip('._ ')
    # Limitar longitud
    if len(name) > getattr(config, "MAX_NOMBRE", 180):
        name = name[:config.MAX_NOMBRE].rstrip(' ._')
    # Nombre por defecto si queda vacío
    return name or "SIN_NOMBRE"


def unique_path(path: str) -> str:
    """Si path existe, genera ' (2)', ' (3)', ..."""
    base, ext = os.path.splitext(path)
    i = 2
    new_path = path
    while os.path.exists(new_path):
        new_path = f"{base} ({i}){ext}"
        i += 1
    return new_path


def open_folder(path: str):
    """Abre el folder en el explorador de archivos según el OS."""
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore
        elif sys.platform == "darwin":
            subprocess.call(["open", path])
        else:
            subprocess.call(["xdg-open", path])
    except Exception:
        pass


# Limpieza de cadenas: eliminar "palabras exactas"
def parse_terms_list(raw: str):

    if not isinstance(raw, str):
        raw = str(raw or "")
    parts = re.split(r"[,\n;]+", raw)
    return [p.strip() for p in parts if isinstance(p, str) and p.strip()]


def _compile_term_pattern(term: str, case_sensitive: bool):
    if not term:
        return None
    # \w en modo Unicode cubre letras con acentos y Ñ.
    whole_word = bool(re.match(r"^\w+$", term, flags=re.UNICODE))
    escaped = re.escape(term)
    pattern = rf"\b{escaped}\b" if whole_word else escaped
    flags = 0 if case_sensitive else re.IGNORECASE
    return re.compile(pattern, flags)

def remove_exact_terms(text: str, terms, case_sensitive: bool = False) -> str:

    if not isinstance(text, str):
        text = str(text or "")
    if not terms:
        return text
    out = text
    for t in terms:
        if not t:
            continue
        pat = _compile_term_pattern(t, case_sensitive)
        if pat is None:
            continue
        out = pat.sub(" ", out)
    # Normalizar espacios
    out = re.sub(r"\s+", " ", out).strip()
    return out
