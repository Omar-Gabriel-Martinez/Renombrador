# app.py
# -*- coding: utf-8 -*-

import os
import re
import threading
import queue
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext

# Dependencias del proyecto
import config
import pdf_utils
import text_utils
import ui_dialogs

import pandas as pd
import shutil


class LogConsole(scrolledtext.ScrolledText):
    def __init__(self, master, **kwargs):
        super().__init__(master, state="disabled", wrap="word", height=14, **kwargs)

    def write(self, msg):
        self.configure(state="normal")
        self.insert(tk.END, msg)
        self.see(tk.END)
        self.configure(state="disabled")

    def clear(self):
        self.configure(state="normal")
        self.delete(1.0, tk.END)
        self.configure(state="disabled")


def _set_children_enabled(container, enabled: bool):
    """Enable/disable all direct children in a container (ttk/tk widgets)."""
    try:
        children = container.winfo_children()
    except Exception:
        children = []
    for w in children:
        try:
            if hasattr(w, "state"):
                if enabled:
                    w.state(["!disabled"])
                else:
                    w.state(["disabled"])
            else:
                w.configure(state=("normal" if enabled else "disabled"))
        except Exception:
            pass


# Pestaña: Varios PDFs 
class FolderTab(ttk.Frame):
    def __init__(self, master):
        super().__init__(master, padding=10)
        self._build_ui()
        self.worker = None
        self.msg_q = queue.Queue()
        self.cancel_flag = threading.Event()
        self.after(100, self._poll_queue)

    def _build_ui(self):
        # Vars
        self.var_folder = tk.StringVar()
        self.var_sep = tk.StringVar(value=getattr(config, "SEPARADOR_CAMPOS", " - "))
        self.var_out_subdir = tk.StringVar(value=getattr(config, "SUBCARPETA_RENOMBRADOS", "Renombrados"))

        # Numerador
        self.var_use_prefix = tk.BooleanVar(value=True)
        self.var_use_extracted_number = tk.BooleanVar(value=True)

        # Tokens
        self.var_token_start = tk.StringVar(value="")
        self.var_token_end = tk.StringVar(value="")
        self.var_case_sensitive = tk.BooleanVar(value=False)
        self.var_trim_spaces = tk.BooleanVar(value=True)
        self.var_title_case = tk.BooleanVar(value=False)

        # Limpieza opcional de salida
        self.var_enable_clean = tk.BooleanVar(value=False)
        self.var_terms_clean = tk.StringVar(value="")

        # Limpieza opcional de salida
        self.var_enable_clean = tk.BooleanVar(value=False)
        self.var_terms_clean = tk.StringVar(value="")

        # Row 0: Carpeta
        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        ttk.Label(row, text="Carpeta con PDFs:").pack(side="left")
        ttk.Entry(row, textvariable=self.var_folder).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(row, text="Seleccionar...", command=self._pick_folder).pack(side="left")

        # Row 1: Ajustes generales
        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        ttk.Label(row, text="Separador:").pack(side="left")
        ttk.Entry(row, textvariable=self.var_sep, width=10).pack(side="left", padx=(4, 12))
        ttk.Label(row, text="Subcarpeta de salida:").pack(side="left")
        ttk.Entry(row, textvariable=self.var_out_subdir, width=24).pack(side="left", padx=(4, 12))

        # Row 1.5: Numerador
        box_num = ttk.Frame(self)
        box_num.pack(fill="x", pady=(0, 6))
        chk_prefix = ttk.Checkbutton(box_num, text="Añadir numerador al inicio (#_)", variable=self.var_use_prefix, command=self._toggle_prefix_options)
        chk_prefix.pack(side="left")
        self.chk_use_extracted = ttk.Checkbutton(box_num, text="Usar número extraído del archivo (si no, consecutivo)", variable=self.var_use_extracted_number)
        self.chk_use_extracted.pack(side="left", padx=(12, 0))

        # Row 2: Extracción (solo tokens)
        box = ttk.LabelFrame(self, text="Extracción (por tokens)")
        box.pack(fill="x", pady=(4, 6))

        self.tokens_panel = ttk.Frame(box)
        self.tokens_panel.pack(fill="x", pady=(2, 4))
        ttk.Label(self.tokens_panel, text="Inicio:").grid(row=0, column=0, sticky="w")
        ttk.Entry(self.tokens_panel, textvariable=self.var_token_start, width=28).grid(row=0, column=1, sticky="w", padx=(4, 12))
        ttk.Label(self.tokens_panel, text="Fin:").grid(row=0, column=2, sticky="w")
        ttk.Entry(self.tokens_panel, textvariable=self.var_token_end, width=28).grid(row=0, column=3, sticky="w", padx=(4, 12))

        ttk.Checkbutton(self.tokens_panel, text="Distinguir mayúsculas/minúsculas", variable=self.var_case_sensitive).grid(row=1, column=0, columnspan=2, sticky="w", pady=(6,0))
        ttk.Checkbutton(self.tokens_panel, text="Quitar espacios extra", variable=self.var_trim_spaces).grid(row=1, column=2, sticky="w", pady=(6,0))
        ttk.Checkbutton(self.tokens_panel, text="Poner en Título (Title Case)", variable=self.var_title_case).grid(row=1, column=3, sticky="w", pady=(6,0))

        # Panel de limpieza opcional
        self.clean_panel = ttk.Frame(box)
        self.clean_panel.pack(fill="x", pady=(2, 4))
        ttk.Checkbutton(self.clean_panel, text="Eliminar palabras exactas del resultado", variable=self.var_enable_clean, command=self._toggle_clean_options).grid(row=0, column=0, sticky="w")
        ttk.Label(self.clean_panel, text="Lista (separa por comas o saltos de línea):").grid(row=1, column=0, sticky="w", pady=(4, 0))
        self.ent_terms_clean = ttk.Entry(self.clean_panel, textvariable=self.var_terms_clean, width=64)
        self.ent_terms_clean.grid(row=1, column=1, sticky="we", padx=(4, 12))
        self.clean_panel.columnconfigure(1, weight=1)

        # Row 3: Acciones
        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        ttk.Button(row, text="Ver texto de la primera página", command=self._show_first_text).pack(side="left")
        ttk.Button(row, text="Previsualizar", command=self._preview).pack(side="left", padx=6)
        ttk.Button(row, text="Renombrar", command=self._run).pack(side="left", padx=6)
        self.btn_cancel = ttk.Button(row, text="Cancelar", command=self._cancel, state="disabled")
        self.btn_cancel.pack(side="left")

        # Row 4: Progreso
        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        self.pb = ttk.Progressbar(row, mode="determinate")
        self.pb.pack(fill="x", expand=True)

        # Row 5: Log
        ttk.Label(self, text="Registro:").pack(anchor="w")
        self.log = LogConsole(self)
        self.log.pack(fill="both", expand=True)

        # Inicializar estado de limpieza
        self._toggle_clean_options()

        self._toggle_prefix_options()
        self._toggle_clean_options()

    # ---------- UI handlers ----------

    def _toggle_prefix_options(self):
        enabled = bool(self.var_use_prefix.get())
        _set_children_enabled(self.chk_use_extracted.master, enabled)  # enable/disable only the second checkbox

    def _toggle_clean_options(self):
        # Habilita/Deshabilita el campo de términos según el checkbox
        try:
            if self.var_enable_clean.get():
                self.ent_terms_clean.state(["!disabled"])
            else:
                self.ent_terms_clean.state(["disabled"])
        except Exception:
            pass

    def _apply_cleaning(self, extracted: str) -> str:
        if not self.var_enable_clean.get():
            return extracted
        terms = text_utils.parse_terms_list(self.var_terms_clean.get())
        return text_utils.remove_exact_terms(extracted, terms, case_sensitive=self.var_case_sensitive.get())

    def _pick_folder(self):
        path = ui_dialogs.ask_directory_topmost("Selecciona la carpeta con los PDFs")
        if path:
            self.var_folder.set(path)

    def _collect_pdfs(self, folder):
        pdfs = []
        for root, dirs, files in os.walk(folder):
            for f in files:
                if f.lower().endswith(".pdf"):
                    pdfs.append(os.path.join(root, f))
        # Ordenar por número extraído si el usuario lo pidió
        if getattr(self, "var_use_prefix", None) and self.var_use_prefix.get() \
        and getattr(self, "var_use_extracted_number", None) and self.var_use_extracted_number.get():
            def _key(p):
                ident = pdf_utils.extraer_numero_archivo(p)
                return (0, int(ident)) if ident.isdigit() else (1, p.lower())
            pdfs.sort(key=_key)
        else:
            pdfs.sort()

        return pdfs

    def _show_first_text(self):
        folder = self.var_folder.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showerror("Carpeta no válida", "Selecciona una carpeta con PDFs.")
            return
        pdfs = self._collect_pdfs(folder)
        if not pdfs:
            messagebox.showerror("Sin PDFs", "No se encontraron PDFs en la carpeta.")
            return
        txt = pdf_utils.get_page_text(pdfs[0], page_index=0, normalize=True)
        self.log.clear()
        self.log.write("--- Texto de la primera página (primer PDF) ---\n")
        self.log.write(txt + "\n")
        self.log.write("-----------------------------------------------\n")

    def _extract_from_text(self, text):
        # Extracción por tokens
        t1 = self.var_token_start.get()
        t2 = self.var_token_end.get()
        if not t1 and not t2:
            return ""
        haystack = text
        needle1 = t1 or ""
        needle2 = t2 or ""
        if not self.var_case_sensitive.get():
            haystack_low = haystack.lower()
            i1 = haystack_low.find(needle1.lower()) if needle1 else 0
        else:
            i1 = haystack.find(needle1) if needle1 else 0
        if i1 < 0:
            return ""
        start = i1 + len(needle1)
        if needle2:
            segment = haystack[start:]
            if not self.var_case_sensitive.get():
                j = segment.lower().find(needle2.lower())
            else:
                j = segment.find(needle2)
            if j < 0:
                end = len(haystack)
            else:
                end = start + j
        else:
            end = len(haystack)
        extracted = haystack[start:end]

        # Limpieza opcional de palabras exactas
        extracted = self._apply_cleaning(extracted)

        # Limpieza opcional de palabras exactas
        extracted = self._apply_cleaning(extracted)

        if self.var_trim_spaces.get():
            extracted = re.sub(r"\s+", " ", extracted).strip()
        if self.var_title_case.get():
            extracted = extracted.title()
        return extracted or "SIN_DATOS"

    def _preview(self):
        folder = self.var_folder.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showerror("Carpeta no válida", "Selecciona una carpeta con PDFs.")
            return
        pdfs = self._collect_pdfs(folder)
        if not pdfs:
            messagebox.showerror("Sin PDFs", "No se encontraron PDFs en la carpeta.")
            return
        self.log.clear()
        self.log.write("--- Previsualización (primeros 10) ---\n")
        for i, path in enumerate(pdfs[:10]):
            text = pdf_utils.get_page_text(path, page_index=0, normalize=True)
            sample = self._extract_from_text(text)

            # Determinar prefijo según checkboxes
            prefix = ""
            if self.var_use_prefix.get():
                if self.var_use_extracted_number.get():
                    ident = pdf_utils.extraer_numero_archivo(path) or str(i+1)
                else:
                    ident = str(i+1)
                prefix = f"{ident}_"

            name = f"{prefix}{sample}"
            name = text_utils.sanitize_filename(name)
            self.log.write(f"{i+1:>3}. {os.path.basename(path)} -> {name}.pdf\n")
        self.log.write("--------------------------------------\n")

    def _run(self):
        if self.worker and self.worker.is_alive():
            messagebox.showwarning("En progreso", "Ya hay una tarea ejecutándose.")
            return
        folder = self.var_folder.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showerror("Carpeta no válida", "Selecciona una carpeta con PDFs.")
            return
        self.log.clear()
        self.pb.configure(value=0, maximum=100)
        self.cancel_flag.clear()
        self.btn_cancel.configure(state="normal")
        self.worker = threading.Thread(target=self._worker_run, daemon=True)
        self.worker.start()

    def _cancel(self):
        if self.worker and self.worker.is_alive():
            self.cancel_flag.set()
            self.log.write("Cancelando...\n")
        self.btn_cancel.configure(state="disabled")

    def _worker_run(self):
        try:
            folder = self.var_folder.get().strip()
            pdfs = self._collect_pdfs(folder)
            if not pdfs:
                self.msg_q.put(("log", "No hay PDFs para procesar.\n"))
                self.msg_q.put(("done", (0, 0, "")))
                return

            out_dir = os.path.join(folder, self.var_out_subdir.get().strip() or getattr(config, "SUBCARPETA_RENOMBRADOS", "Renombrados"))
            os.makedirs(out_dir, exist_ok=True)

            ok = 0
            fail = 0
            fallback_counter = 1
            export_rows = []

            for i, path in enumerate(pdfs):
                if self.cancel_flag.is_set():
                    self.msg_q.put(("log", "Operación cancelada por el usuario.\n"))
                    break

                text = pdf_utils.get_page_text(path, page_index=0, normalize=True)
                extracted = self._extract_from_text(text)

                prefix = ""
                used_id = ""

                if self.var_use_prefix.get():
                    if self.var_use_extracted_number.get():
                        ident = pdf_utils.extraer_numero_archivo(path)
                        if not ident:
                            ident = str(fallback_counter)
                            fallback_counter += 1
                    else:
                        ident = str(fallback_counter)
                        fallback_counter += 1
                    prefix = f"{ident}_"
                    used_id = ident

                name_base = f"{prefix}{extracted}" if prefix else extracted
                safe_base = text_utils.sanitize_filename(name_base)
                dest_path = text_utils.unique_path(os.path.join(out_dir, safe_base + ".pdf"))

                try:
                    shutil.copyfile(path, dest_path)
                    ok += 1
                    self.msg_q.put(("log", f"[OK] {os.path.basename(path)} → {os.path.basename(dest_path)}\n"))
                except Exception as e:
                    fail += 1
                    self.msg_q.put(("log", f"[ERROR] {os.path.basename(path)}: {e}\n"))

                export_rows.append([used_id, extracted, path, dest_path])

                progress = int((i + 1) * 100 / max(1, len(pdfs)))
                self.msg_q.put(("progress", progress))

            # Exportar Excel
            try:
                cols = ["ID", "EXTRACTO", "SRC_FILE", "DEST_FILE"]
                xls_path = os.path.join(folder, getattr(config, "SALIDA_EXCEL_DEF", "Cadenas de texto exportadas.xlsx"))
                pd.DataFrame(export_rows, columns=cols).to_excel(xls_path, index=False)
            except Exception as e:
                self.msg_q.put(("log", f"[WARN] No se pudo exportar Excel: {e}\n"))

            self.msg_q.put(("done", (ok, fail, out_dir)))
        except Exception as e:
            self.msg_q.put(("error", str(e)))

    def _poll_queue(self):
        try:
            while True:
                event, payload = self.msg_q.get_nowait()
                if event == "log":
                    self.log.write(payload)
                elif event == "progress":
                    self.pb.configure(value=int(payload))
                elif event == "done":
                    ok, fail, out_dir = payload
                    self.btn_cancel.configure(state="disabled")
                    self.pb.configure(value=100)
                    summary = f"Listo. Exitosos: {ok} | Fallidos: {fail}\nCarpeta:\n{out_dir}"
                    self.log.write(summary + "\n")
                    try:
                        ui_dialogs.show_info_topmost("Renombramiento completado", summary)
                    except Exception:
                        messagebox.showinfo("Renombramiento completado", summary)
                elif event == "error":
                    self.btn_cancel.configure(state="disabled")
                    msg = f"Error: {payload}"
                    self.log.write(msg + "\n")
                    try:
                        ui_dialogs.show_error_topmost("Error", msg)
                    except Exception:
                        messagebox.showerror("Error", msg)
        except queue.Empty:
            pass
        finally:
            self.after(100, self._poll_queue)


# Pestaña: Un PDF multipágina
class SinglePDFTab(ttk.Frame):
    """
    Un PDF multipágina: extrae todas las páginas con cadenas.
    Extracción por tokens únicamente.
    Renombra cada página a:
      - Con numerador: <N>_<Extracto>.pdf
      - Sin numerador: <Extracto>.pdf
    """
    def __init__(self, master):
        super().__init__(master, padding=10)
        self._build_ui()
        self.worker = None
        self.msg_q = queue.Queue()
        self.cancel_flag = threading.Event()
        self.after(100, self._poll_queue)

    def _build_ui(self):
        # Vars
        self.var_pdf = tk.StringVar()
        self.var_sep = tk.StringVar(value=getattr(config, "SEPARADOR_CAMPOS", " - "))
        self.var_out_subdir = tk.StringVar(value=getattr(config, "SUBCARPETA_PAGINAS", "Paginas extraidas"))

        # Numerador
        self.var_use_prefix = tk.BooleanVar(value=True)

        # Tokens
        self.var_token_start = tk.StringVar(value="")
        self.var_token_end = tk.StringVar(value="")
        self.var_case_sensitive = tk.BooleanVar(value=False)
        self.var_trim_spaces = tk.BooleanVar(value=True)
        self.var_title_case = tk.BooleanVar(value=False)

        # Limpieza opcional de salida
        self.var_enable_clean = tk.BooleanVar(value=False)
        self.var_terms_clean = tk.StringVar(value="")

        # Row 0: PDF
        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        ttk.Label(row, text="PDF multipágina:").pack(side="left")
        ttk.Entry(row, textvariable=self.var_pdf).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(row, text="Seleccionar...", command=self._pick_pdf).pack(side="left")

        # Row 1: Ajustes generales
        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        ttk.Label(row, text="Separador:").pack(side="left")
        ttk.Entry(row, textvariable=self.var_sep, width=10).pack(side="left", padx=(4, 12))
        ttk.Label(row, text="Subcarpeta de salida:").pack(side="left")
        ttk.Entry(row, textvariable=self.var_out_subdir, width=24).pack(side="left", padx=(4, 12))

        # Numerador
        box_num = ttk.Frame(self)
        box_num.pack(fill="x", pady=(0, 6))
        ttk.Checkbutton(box_num, text="Añadir numerador al inicio (#_)", variable=self.var_use_prefix).pack(side="left")

        # Extracción (solo tokens)
        box = ttk.LabelFrame(self, text="Extracción (por tokens)")
        box.pack(fill="x", pady=(4, 6))

        self.tokens_panel = ttk.Frame(box)
        self.tokens_panel.pack(fill="x", pady=(2, 4))
        ttk.Label(self.tokens_panel, text="Inicio:").grid(row=0, column=0, sticky="w")
        ttk.Entry(self.tokens_panel, textvariable=self.var_token_start, width=28).grid(row=0, column=1, sticky="w", padx=(4, 12))
        ttk.Label(self.tokens_panel, text="Fin:").grid(row=0, column=2, sticky="w")
        ttk.Entry(self.tokens_panel, textvariable=self.var_token_end, width=28).grid(row=0, column=3, sticky="w", padx=(4, 12))

        ttk.Checkbutton(self.tokens_panel, text="Distinguir mayúsculas/minúsculas", variable=self.var_case_sensitive).grid(row=1, column=0, columnspan=2, sticky="w", pady=(6,0))
        ttk.Checkbutton(self.tokens_panel, text="Quitar espacios extra", variable=self.var_trim_spaces).grid(row=1, column=2, sticky="w", pady=(6,0))
        ttk.Checkbutton(self.tokens_panel, text="Poner en Título (Title Case)", variable=self.var_title_case).grid(row=1, column=3, sticky="w", pady=(6,0))

        # Panel de limpieza opcional
        self.clean_panel = ttk.Frame(box)
        self.clean_panel.pack(fill="x", pady=(2, 4))
        ttk.Checkbutton(self.clean_panel, text="Eliminar palabras exactas del resultado", variable=self.var_enable_clean, command=self._toggle_clean_options).grid(row=0, column=0, sticky="w")
        ttk.Label(self.clean_panel, text="Lista (separa por comas o saltos de línea):").grid(row=1, column=0, sticky="w", pady=(4, 0))
        self.ent_terms_clean = ttk.Entry(self.clean_panel, textvariable=self.var_terms_clean, width=64)
        self.ent_terms_clean.grid(row=1, column=1, sticky="we", padx=(4, 12))
        self.clean_panel.columnconfigure(1, weight=1)

        # Row 3: Acciones
        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        ttk.Button(row, text="Ver texto de la primera página", command=self._show_first_text).pack(side="left")
        ttk.Button(row, text="Previsualizar", command=self._preview).pack(side="left", padx=6)
        ttk.Button(row, text="Extraer & Renombrar", command=self._run).pack(side="left", padx=6)
        self.btn_cancel = ttk.Button(row, text="Cancelar", command=self._cancel, state="disabled")
        self.btn_cancel.pack(side="left")

        # Row 4: Progreso
        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        self.pb = ttk.Progressbar(row, mode="determinate")
        self.pb.pack(fill="x", expand=True)

        # Row 5: Log
        ttk.Label(self, text="Registro:").pack(anchor="w")
        self.log = LogConsole(self)
        self.log.pack(fill="both", expand=True)

    # ---------- UI handlers ----------

    def _pick_pdf(self):
        path = ui_dialogs.choose_file_topmost("Selecciona el PDF multipágina", [("Archivos PDF", "*.pdf")])
        if path:
            self.var_pdf.set(path)

    def _toggle_clean_options(self):
        try:
            if self.var_enable_clean.get():
                self.ent_terms_clean.state(["!disabled"])
            else:
                self.ent_terms_clean.state(["disabled"])
        except Exception:
            pass

    def _apply_cleaning(self, extracted: str) -> str:
        if not self.var_enable_clean.get():
            return extracted
        terms = text_utils.parse_terms_list(self.var_terms_clean.get())
        return text_utils.remove_exact_terms(extracted, terms, case_sensitive=self.var_case_sensitive.get())

    def _extract_from_text(self, text):
        # Extracción por tokens
        t1 = self.var_token_start.get()
        t2 = self.var_token_end.get()
        if not t1 and not t2:
            return ""
        haystack = text
        needle1 = t1 or ""
        needle2 = t2 or ""
        if not self.var_case_sensitive.get():
            haystack_low = haystack.lower()
            i1 = haystack_low.find(needle1.lower()) if needle1 else 0
        else:
            i1 = haystack.find(needle1) if needle1 else 0
        if i1 < 0:
            return ""
        start = i1 + len(needle1)
        if needle2:
            segment = haystack[start:]
            if not self.var_case_sensitive.get():
                j = segment.lower().find(needle2.lower())
            else:
                j = segment.find(needle2)
            if j < 0:
                end = len(haystack)
            else:
                end = start + j
        else:
            end = len(haystack)
        extracted = haystack[start:end]

        # Limpieza opcional de palabras exactas
        extracted = self._apply_cleaning(extracted)

        if self.var_trim_spaces.get():
            extracted = re.sub(r"\s+", " ", extracted).strip()
        if self.var_title_case.get():
            extracted = extracted.title()
        return extracted or "SIN_DATOS"

    def _show_first_text(self):
        pdf = self.var_pdf.get().strip()
        if not pdf or not os.path.isfile(pdf):
            messagebox.showerror("PDF no válido", "Selecciona un PDF multipágina.")
            return
        txt = pdf_utils.get_page_text(pdf, page_index=0, normalize=True)
        self.log.clear()
        self.log.write("--- Texto de la primera página ---\n")
        self.log.write(txt + "\n")
        self.log.write("----------------------------------\n")

    def _preview(self):
        pdf = self.var_pdf.get().strip()
        if not pdf or not os.path.isfile(pdf):
            messagebox.showerror("PDF no válido", "Selecciona un PDF multipágina.")
            return
        try:
            total_pages = pdf_utils.get_page_count(pdf)
        except Exception as e:
            messagebox.showerror("Error PDF", str(e)); return

        n = min(10, total_pages)
        self.log.clear()
        self.log.write(f"--- Previsualización (primeras {n} páginas) ---\n")
        for i in range(n):
            text = pdf_utils.get_page_text(pdf, page_index=i, normalize=True)
            sample = self._extract_from_text(text)
            prefix = f"{i+1}_" if self.var_use_prefix.get() else ""
            name = f"{prefix}{sample}"
            name = text_utils.sanitize_filename(name)
            self.log.write(f"{i+1:>3}. {name}.pdf\n")
        self.log.write("----------------------------------------------\n")

    def _run(self):
        if self.worker and self.worker.is_alive():
            messagebox.showwarning("En progreso", "Ya hay una tarea ejecutándose.")
            return
        pdf = self.var_pdf.get().strip()
        if not pdf or not os.path.isfile(pdf):
            messagebox.showerror("PDF no válido", "Selecciona un PDF multipágina.")
            return

        self.log.clear()
        self.pb.configure(value=0, maximum=100)
        self.cancel_flag.clear()
        self.btn_cancel.configure(state="normal")
        self.worker = threading.Thread(target=self._worker_run, daemon=True)
        self.worker.start()

    def _cancel(self):
        if self.worker and self.worker.is_alive():
            self.cancel_flag.set()
            self.log.write("Cancelando...\n")
        self.btn_cancel.configure(state="disabled")

    def _worker_run(self):
        try:
            pdf = self.var_pdf.get().strip()
            out_sub = self.var_out_subdir.get().strip() or getattr(config, "SUBCARPETA_PAGINAS", "Paginas extraidas")
            base_dir = os.path.dirname(pdf)
            out_dir = os.path.join(base_dir, out_sub)
            os.makedirs(out_dir, exist_ok=True)

            total = pdf_utils.get_page_count(pdf)
            ok = 0
            fail = 0
            export_rows = []

            for i in range(total):
                if self.cancel_flag.is_set():
                    self.msg_q.put(("log", "Operación cancelada por el usuario.\n"))
                    break

                page_no = i + 1
                text = pdf_utils.get_page_text(pdf, page_index=i, normalize=True)
                extracted = self._extract_from_text(text)
                prefix = f"{page_no}_" if self.var_use_prefix.get() else ""
                name_base = f"{prefix}{extracted}"
                safe_base = text_utils.sanitize_filename(name_base)
                dest_path = text_utils.unique_path(os.path.join(out_dir, safe_base + ".pdf"))

                try:
                    pdf_utils.extract_single_page_to(pdf, page_no, dest_path)
                    ok += 1
                    self.msg_q.put(("log", f"[OK] Pág {page_no} → {os.path.basename(dest_path)}\n"))
                except Exception as e:
                    fail += 1
                    self.msg_q.put(("log", f"[ERROR] Pág {page_no}: {e}\n"))

                export_rows.append([page_no, extracted, dest_path])

                progress = int((i + 1) * 100 / max(1, total))
                self.msg_q.put(("progress", progress))

            # Exportar Excel
            try:
                cols = ["PAGE", "EXTRACTO", "DEST_FILE"]
                xls_path = os.path.join(base_dir, getattr(config, "SALIDA_EXCEL_DEF", "Cadenas de texto exportadas.xlsx"))
                pd.DataFrame(export_rows, columns=cols).to_excel(xls_path, index=False)
            except Exception as e:
                self.msg_q.put(("log", f"[WARN] No se pudo exportar Excel: {e}\n"))

            self.msg_q.put(("done", (ok, fail, out_dir)))
        except Exception as e:
            self.msg_q.put(("error", str(e)))

    def _poll_queue(self):
        try:
            while True:
                event, payload = self.msg_q.get_nowait()
                if event == "log":
                    self.log.write(payload)
                elif event == "progress":
                    self.pb.configure(value=int(payload))
                elif event == "done":
                    ok, fail, out_dir = payload
                    self.btn_cancel.configure(state="disabled")
                    self.pb.configure(value=100)
                    summary = f"Listo. Exitosos: {ok} | Fallidos: {fail}\nCarpeta:\n{out_dir}"
                    self.log.write(summary + "\n")
                    try:
                        ui_dialogs.show_info_topmost("Renombramiento completado", summary)
                    except Exception:
                        messagebox.showinfo("Renombramiento completado", summary)
                elif event == "error":
                    self.btn_cancel.configure(state="disabled")
                    msg = f"Error: {payload}"
                    self.log.write(msg + "\n")
                    try:
                        ui_dialogs.show_error_topmost("Error", msg)
                    except Exception:
                        messagebox.showerror("Error", msg)
        except queue.Empty:
            pass
        finally:
            self.after(100, self._poll_queue)


# Pestaña: Multipágina desde Excel (Opción 3) - sin cambios
class ExcelTab(ttk.Frame):
    def __init__(self, master):
        super().__init__(master, padding=10)
        self._build_ui()
        self.worker = None
        self.msg_q = queue.Queue()
        self.cancel_flag = threading.Event()
        self.after(100, self._poll_queue)

    def _build_ui(self):
        self.var_pdf = tk.StringVar()
        self.var_excel = tk.StringVar()
        self.excel_selection = {"sheet": None, "cols": [], "header": True}
        self.var_sep = tk.StringVar(value=getattr(config, "SEPARADOR_CAMPOS", " - "))
        self.var_out_subdir = tk.StringVar(value=getattr(config, "SUBCARPETA_PAGINAS", "Paginas extraidas"))

        # Numerador
        self.var_use_prefix = tk.BooleanVar(value=True)

        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        ttk.Label(row, text="PDF multipágina:").pack(side="left")
        ttk.Entry(row, textvariable=self.var_pdf).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(row, text="Seleccionar...", command=self._pick_pdf).pack(side="left")

        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        ttk.Label(row, text="Excel con nombres:").pack(side="left")
        ttk.Entry(row, textvariable=self.var_excel).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(row, text="Seleccionar...", command=self._pick_excel).pack(side="left")

        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        self.lab_sel = ttk.Label(row, text="Hoja/Columnas: (sin seleccionar)")
        self.lab_sel.pack(side="left")
        ttk.Button(row, text="Elegir hoja y columnas...", command=self._pick_sheet_cols).pack(side="left", padx=(8, 0))

        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        ttk.Label(row, text="Separador:").pack(side="left")
        ttk.Entry(row, textvariable=self.var_sep, width=10).pack(side="left", padx=(4, 12))
        ttk.Label(row, text="Subcarpeta de salida:").pack(side="left")
        ttk.Entry(row, textvariable=self.var_out_subdir, width=24).pack(side="left", padx=(4, 12))

        # Numerador
        box_num = ttk.Frame(self)
        box_num.pack(fill="x", pady=(0, 6))
        ttk.Checkbutton(box_num, text="Añadir numerador al inicio (#_)", variable=self.var_use_prefix).pack(side="left")

        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        ttk.Button(row, text="Previsualizar", command=self._preview).pack(side="left")
        ttk.Button(row, text="Renombrar", command=self._run).pack(side="left", padx=6)
        self.btn_cancel = ttk.Button(row, text="Cancelar", command=self._cancel, state="disabled")
        self.btn_cancel.pack(side="left")

        row = ttk.Frame(self)
        row.pack(fill="x", pady=(0, 6))
        self.pb = ttk.Progressbar(row, mode="determinate")
        self.pb.pack(fill="x", expand=True)

        ttk.Label(self, text="Registro:").pack(anchor="w")
        self.log = LogConsole(self)
        self.log.pack(fill="both", expand=True)

    def _pick_pdf(self):
        path = ui_dialogs.choose_file_topmost("Selecciona el PDF multipágina", [("Archivos PDF", "*.pdf")])
        if path:
            self.var_pdf.set(path)

    def _pick_excel(self):
        path = ui_dialogs.choose_file_topmost("Selecciona el archivo de Excel", [("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if path:
            self.var_excel.set(path)

    def _pick_sheet_cols(self):
        xl = self.var_excel.get().strip()
        if not xl or not os.path.isfile(xl):
            messagebox.showerror("Excel no válido", "Selecciona primero el archivo de Excel.")
            return
        sheet, cols, header = ui_dialogs.pick_excel_sheet_and_columns(xl)
        if sheet and cols:
            self.excel_selection = {"sheet": sheet, "cols": cols, "header": bool(header)}
            cols_txt = ", ".join(cols)
            self.lab_sel.configure(text=f"Hoja/Columnas: {sheet} | {cols_txt} | encabezado={'Sí' if header else 'No'}")

    def _preview(self):
        pdf = self.var_pdf.get().strip()
        xl = self.var_excel.get().strip()
        if not (pdf and os.path.isfile(pdf)):
            messagebox.showerror("PDF no válido", "Selecciona un PDF multipágina.")
            return
        if not (xl and os.path.isfile(xl)):
            messagebox.showerror("Excel no válido", "Selecciona el archivo de Excel.")
            return
        if not self.excel_selection["sheet"] or not self.excel_selection["cols"]:
            messagebox.showerror("Falta selección", "Elige la hoja y las columnas primero.")
            return

        try:
            total_pages = pdf_utils.get_page_count(pdf)
        except Exception as e:
            messagebox.showerror("Error PDF", str(e))
            return

        try:
            usecols_spec = ",".join(self.excel_selection["cols"])
            header = 0 if self.excel_selection["header"] else None
            df = pd.read_excel(xl, sheet_name=self.excel_selection["sheet"], usecols=usecols_spec, header=header)
            df = df.dropna(how="all")
        except Exception as e:
            messagebox.showerror("Error Excel", str(e))
            return

        if df.empty:
            messagebox.showerror("Sin datos", "La hoja/columnas seleccionadas no contienen datos.")
            return

        n = min(10, min(total_pages, len(df)))
        sep = self.var_sep.get()
        self.log.clear()
        self.log.write("--- Previsualización (primeros {} elementos) ---\n".format(n))
        for i in range(n):
            page_no = i + 1
            row_vals = df.iloc[i].tolist()
            joined = self._join_row_values(row_vals, sep)
            prefix = f"{page_no}_" if self.var_use_prefix.get() else ""
            self.log.write(f"{page_no:>3}. {prefix}{joined}\n")
        self.log.write("-----------------------------------------------\n")

    def _run(self):
        if self.worker and self.worker.is_alive():
            messagebox.showwarning("En progreso", "Ya hay una tarea ejecutándose.")
            return

        pdf = self.var_pdf.get().strip()
        xl = self.var_excel.get().strip()
        if not (pdf and os.path.isfile(pdf)):
            messagebox.showerror("PDF no válido", "Selecciona un PDF multipágina.")
            return
        if not (xl and os.path.isfile(xl)):
            messagebox.showerror("Excel no válido", "Selecciona el archivo de Excel.")
            return
        if not self.excel_selection["sheet"] or not self.excel_selection["cols"]:
            messagebox.showerror("Falta selección", "Elige la hoja y las columnas primero.")
            return

        self.log.clear()
        self.pb.configure(value=0, maximum=100)
        self.cancel_flag.clear()
        self.btn_cancel.configure(state="normal")
        self.worker = threading.Thread(target=self._worker_run, daemon=True)
        self.worker.start()

    def _cancel(self):
        if self.worker and self.worker.is_alive():
            self.cancel_flag.set()
            self.log.write("Cancelando...\n")
        self.btn_cancel.configure(state="disabled")

    def _worker_run(self):
        try:
            pdf = self.var_pdf.get().strip()
            xl = self.var_excel.get().strip()
            sep = self.var_sep.get()
            out_sub = self.var_out_subdir.get().strip() or getattr(config, "SUBCARPETA_PAGINAS", "Paginas extraidas")
            base_dir = os.path.dirname(pdf)
            out_dir = os.path.join(base_dir, out_sub)
            os.makedirs(out_dir, exist_ok=True)

            usecols_spec = ",".join(self.excel_selection["cols"])
            header = 0 if self.excel_selection["header"] else None
            df = pd.read_excel(xl, sheet_name=self.excel_selection["sheet"], usecols=usecols_spec, header=header)
            df = df.dropna(how="all")
            if df.empty:
                self.msg_q.put(("log", "Sin datos en Excel.\n"))
                self.msg_q.put(("done", (0, 0, out_dir)))
                return

            total_pages = pdf_utils.get_page_count(pdf)
            n_rows = len(df)
            n_to_process = min(total_pages, n_rows)

            if n_to_process == 0:
                self.msg_q.put(("log", "Nada que procesar.\n"))
                self.msg_q.put(("done", (0, 0, out_dir)))
                return

            ok = 0
            fail = 0
            for i in range(n_to_process):
                if self.cancel_flag.is_set():
                    self.msg_q.put(("log", "Operación cancelada por el usuario.\n"))
                    break

                row_vals = df.iloc[i].tolist()
                joined = self._join_row_values(row_vals, sep)
                page_no = i + 1

                prefix = f"{page_no}_" if self.var_use_prefix.get() else ""
                name_base = f"{prefix}{joined}"
                safe_base = text_utils.sanitize_filename(name_base)
                dest_path = text_utils.unique_path(os.path.join(out_dir, safe_base + ".pdf"))

                try:
                    pdf_utils.extract_single_page_to(pdf, page_no, dest_path)
                    ok += 1
                    self.msg_q.put(("log", f"[OK] Pág {page_no} → {os.path.basename(dest_path)}\n"))
                except Exception as e:
                    fail += 1
                    self.msg_q.put(("log", f"[ERROR] Pág {page_no}: {e}\n"))

                progress = int((i + 1) * 100 / n_to_process)
                self.msg_q.put(("progress", progress))

            self.msg_q.put(("done", (ok, fail, out_dir)))
        except Exception as e:
            self.msg_q.put(("error", str(e)))

    def _join_row_values(self, row_values, sep: str):
        parts = []
        for v in row_values:
            try:
                is_na = pd.isna(v)
            except Exception:
                is_na = v is None
            if is_na:
                continue
            s = str(v).strip()
            if not s:
                continue
            parts.append(s)
        return sep.join(parts) if parts else "SIN_DATOS"

    def _poll_queue(self):
        try:
            while True:
                event, payload = self.msg_q.get_nowait()
                if event == "log":
                    self.log.write(payload)
                elif event == "progress":
                    self.pb.configure(value=int(payload))
                elif event == "done":
                    ok, fail, out_dir = payload
                    self.btn_cancel.configure(state="disabled")
                    self.pb.configure(value=100)
                    summary = f"Listo. Exitosos: {ok} | Fallidos: {fail}\nCarpeta:\n{out_dir}"
                    self.log.write(summary + "\n")
                    try:
                        ui_dialogs.show_info_topmost("Renombramiento completado", summary)
                    except Exception:
                        messagebox.showinfo("Renombramiento completado", summary)
                elif event == "error":
                    self.btn_cancel.configure(state="disabled")
                    msg = f"Error: {payload}"
                    self.log.write(msg + "\n")
                    try:
                        ui_dialogs.show_error_topmost("Error", msg)
                    except Exception:
                        messagebox.showerror("Error", msg)
        except queue.Empty:
            pass
        finally:
            self.after(100, self._poll_queue)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Renombrador de PDF - Interfaz Gráfica")
        self.geometry("1000x740")
        try:
            self.iconbitmap(default=None)  
        except Exception:
            pass

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True)

        # Pestañas
        tab1 = FolderTab(nb)       
        tab2 = SinglePDFTab(nb)   
        tab3 = ExcelTab(nb)    

        nb.add(tab1, text="Varios PDFs")
        nb.add(tab2, text="PDF multipágina")
        nb.add(tab3, text="Multipágina desde Excel")


if __name__ == "__main__":
    App().mainloop()
