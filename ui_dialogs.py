from tkinter import (
    Tk, Toplevel, filedialog, simpledialog, messagebox,
    StringVar, IntVar, Canvas, Listbox, END, Scrollbar, Text, RIGHT, Y, BOTH
)
from tkinter import ttk
import tkinter as tk


def _get_default_root():
    try:
        return tk._get_default_root()
    except Exception:
        return None


def _make_topmost_root():
    root = Tk()
    root.withdraw()
    try:
        root.attributes("-topmost", True)
    except Exception:
        pass
    try:
        root.lift(); root.focus_force(); root.update()
    except Exception:
        pass
    return root


def choose_file_topmost(title, filetypes):
    parent = _get_default_root()
    if parent is None:
        root = _make_topmost_root()
        try:
            path = filedialog.askopenfilename(parent=root, title=title, filetypes=filetypes)
        finally:
            root.destroy()
        return path or ""
    return filedialog.askopenfilename(parent=parent, title=title, filetypes=filetypes) or ""


def choose_folder_topmost(title="Selecciona una carpeta"):
    parent = _get_default_root()
    if parent is None:
        root = _make_topmost_root()
        try:
            path = filedialog.askdirectory(parent=root, title=title, mustexist=True)
        finally:
            root.destroy()
        return path or ""
    return filedialog.askdirectory(parent=parent, title=title, mustexist=True) or ""


def ask_string_topmost(title, prompt, initialvalue=""):
    parent = _get_default_root()
    if parent is None:
        root = _make_topmost_root()
        try:
            val = simpledialog.askstring(title, prompt, initialvalue=initialvalue, parent=root)
        finally:
            root.destroy()
        return (val or "").strip()
    val = simpledialog.askstring(title, prompt, initialvalue=initialvalue, parent=parent)
    return (val or "").strip()


def ask_yesno_topmost(title, prompt, default=True):
    parent = _get_default_root()
    if parent is None:
        root = _make_topmost_root()
        try:
            res = messagebox.askyesno(title, prompt, parent=root)
        finally:
            root.destroy()
        return bool(res)
    return bool(messagebox.askyesno(title, prompt, parent=parent))


def show_info_topmost(title, message):
    parent = _get_default_root()
    if parent is None:
        root = _make_topmost_root()
        try:
            messagebox.showinfo(title, message, parent=root)
        finally:
            root.destroy()
        return
    messagebox.showinfo(title, message, parent=parent)


def show_error_topmost(title, message):
    parent = _get_default_root()
    if parent is None:
        root = _make_topmost_root()
        try:
            messagebox.showerror(title, message, parent=root)
        finally:
            root.destroy()
        return
    messagebox.showerror(title, message, parent=parent)


# Aliases
def ask_openfile_pdf_topmost(title="Selecciona un PDF"):
    return choose_file_topmost(title, [("Archivos PDF", "*.pdf")])


def ask_openfile_excel_topmost(title="Selecciona un archivo de Excel"):
    return choose_file_topmost(title, [("Excel", "*.xlsx *.xls"), ("Todos", "*.*")])


def ask_directory_topmost(title="Selecciona una carpeta"):
    return choose_folder_topmost(title)


def askstring_topmost(title, prompt, initialvalue=""):
    return ask_string_topmost(title, prompt, initialvalue=initialvalue)


def askyesno_topmost(title, prompt, default=True):
    return ask_yesno_topmost(title, prompt, default=default)


def showinfo_topmost(title, message):
    return show_info_topmost(title, message)


def showerror_topmost(title, message):
    return show_error_topmost(title, message)


# Helpers Excel
def _asbool(var):
    try:
        v = var.get()
    except Exception:
        return False
    try:
        return bool(int(v))
    except Exception:
        if isinstance(v, str):
            return v.strip().lower() in ("1","true","si","sí","yes")
        return bool(v)


def _is_col_hidden(sh, letter):
    try:
        cd = sh.column_dimensions.get(letter)
    except Exception:
        cd = None
    if not cd:
        return False
    try:
        if getattr(cd, "hidden", False):
            return True
        if getattr(cd, "width", None) == 0:
            return True
    except Exception:
        pass
    return False


def _is_row_hidden(sh, row_index):
    try:
        rd = sh.row_dimensions.get(row_index)
    except Exception:
        rd = None
    if not rd:
        return False
    try:
        if getattr(rd, "hidden", False):
            return True
        if getattr(rd, "height", None) == 0:
            return True
    except Exception:
        pass
    return False


def _first_n_visible_rows(sh, n, include_hidden=False, start_row=1):
    out = []
    max_r = max(1, sh.max_row or 1)
    r = max(1, start_row)
    while r <= max_r and len(out) < n:
        if include_hidden or (not _is_row_hidden(sh, r)):
            out.append(r)
        r += 1
    if not out:
        out = [max(1, start_row)]
    return out

def pick_excel_sheet_and_columns(excel_path, sep=" - ", pdf_pages=None):

    import openpyxl
    from openpyxl.utils import get_column_letter
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=False, data_only=True)
    except Exception as e:
        show_error_topmost("Error", f"No se pudo abrir el Excel:\n{e}")
        return None, None, None

    sheetnames = wb.sheetnames
    if not sheetnames:
        show_error_topmost("Error", "El archivo no contiene hojas.")
        return None, None, None

    # Use root if it exists; otherwise create a temporary hidden root.
    parent = _get_default_root()
    created_temp_root = False
    if parent is None:
        parent = Tk()
        created_temp_root = True
        try:
            parent.withdraw()
        except Exception:
            pass

    top = Toplevel(parent)
    top.title("Selecciona hoja y columnas")
    try:
        top.attributes("-topmost", True)
    except Exception:
        pass
    top.geometry("1200x780")
    if not created_temp_root:
        top.transient(parent)
    top.grab_set()

    result = {"ok": False, "sheet": sheetnames[0], "cols": [], "header": True}

    # Topbar
    topbar = ttk.Frame(top, padding=(10, 8))
    topbar.pack(fill="x")
    ttk.Label(topbar, text="Hoja:").pack(side="left")
    sheet_var = StringVar(top, value=sheetnames[0])
    cbo = ttk.Combobox(topbar, textvariable=sheet_var, values=sheetnames, state="readonly", width=30)
    cbo.pack(side="left", padx=(6, 12))

    header_var = IntVar(top, value=1)
    include_hidden_var = IntVar(top, value=0)

    chk_header = ttk.Checkbutton(topbar, text="La primera fila es encabezado", variable=header_var, onvalue=1, offvalue=0)
    chk_header.pack(side="left")
    chk_hidden = ttk.Checkbutton(topbar, text="Mostrar columnas/filas ocultas", variable=include_hidden_var, onvalue=1, offvalue=0)
    chk_hidden.pack(side="left", padx=(12, 0))

    ttk.Label(topbar, text="Buscar:").pack(side="left", padx=(16, 4))
    search_var = StringVar(top, value="")
    ent_search = ttk.Entry(topbar, textvariable=search_var, width=28)
    ent_search.pack(side="left")
    btn_clear = ttk.Button(topbar, text="Limpiar")
    btn_clear.pack(side="left", padx=(6, 0))

    # Acciones
    actionbar = ttk.Frame(top, padding=(10, 4))
    actionbar.pack(fill="x")
    btn_sel_all = ttk.Button(actionbar, text="Seleccionar todo")
    btn_sel_none = ttk.Button(actionbar, text="Quitar selección")
    btn_sel_all.pack(side="left")
    btn_sel_none.pack(side="left", padx=(6, 0))

    # Área columnas con scroll horizontal
    area = ttk.Frame(top, padding=(10, 6))
    area.pack(fill="both", expand=True)
    canvas = Canvas(area, highlightthickness=0, bd=0)
    hbar = ttk.Scrollbar(area, orient="horizontal", command=canvas.xview)
    canvas.configure(xscrollcommand=hbar.set)
    canvas.pack(fill="both", expand=True, side="top")
    hbar.pack(fill="x", side="bottom")
    cols_container = ttk.Frame(canvas)
    canvas.create_window((0, 0), window=cols_container, anchor="nw")

    # Orden personalizado
    order_frame = ttk.LabelFrame(top, text="Orden de renombramiento (usa ↑/↓ o Quitar/Vaciar)", padding=(10, 6))
    order_frame.pack(fill="x", padx=10, pady=(0, 10))
    order_list = Listbox(order_frame, height=6, exportselection=False)
    order_list.pack(side="left", fill="x", expand=True)

    btns = ttk.Frame(order_frame)
    btns.pack(side="left", padx=8)
    def _up():
        ix = order_list.curselection()
        if not ix: return
        i = ix[0]
        if i <= 0: return
        val = order_list.get(i)
        order_list.delete(i); order_list.insert(i-1, val)
        order_list.selection_clear(0, END); order_list.selection_set(i-1); order_list.see(i-1)
        update_results_preview()
    def _down():
        ix = order_list.curselection()
        if not ix: return
        i = ix[0]
        if i >= order_list.size()-1: return
        val = order_list.get(i)
        order_list.delete(i); order_list.insert(i+1, val)
        order_list.selection_clear(0, END); order_list.selection_set(i+1); order_list.see(i+1)
        update_results_preview()
    def _remove():
        ix = order_list.curselection()
        if not ix: return
        order_list.delete(ix[0])
        update_results_preview()
    def _clear():
        order_list.delete(0, END)
        update_results_preview()
    ttk.Button(btns, text="↑", width=4, command=_up).pack(pady=2)
    ttk.Button(btns, text="↓", width=4, command=_down).pack(pady=2)
    ttk.Button(btns, text="Quitar", width=8, command=_remove).pack(pady=2)
    ttk.Button(btns, text="Vaciar", width=8, command=_clear).pack(pady=2)

    # Vista previa de resultados
    preview_frame = ttk.LabelFrame(top, text="Vista previa de renombramientos", padding=(10, 6))
    preview_frame.pack(fill="both", padx=10, pady=(0, 10), expand=False)
    preview_list = Listbox(preview_frame, height=8, exportselection=False)
    preview_list.pack(side="left", fill="both", expand=True)
    sb_preview = ttk.Scrollbar(preview_frame, orient="vertical", command=preview_list.yview)
    preview_list.configure(yscrollcommand=sb_preview.set)
    sb_preview.pack(side="right", fill="y")

    # Estado
    selected_vars = {}
    cols_data = []
    PREVIEW_COUNT = 10 

    def build_cols_data():
        nonlocal cols_data
        sh = wb[sheet_var.get()]
        include_hidden = _asbool(include_hidden_var)
        rows = _first_n_visible_rows(sh, PREVIEW_COUNT, include_hidden=include_hidden, start_row=1)

        cols_data = []
        max_c = max(1, sh.max_column or 1)
        for c in range(1, max_c + 1):
            letter = get_column_letter(c)
            col_hidden = _is_col_hidden(sh, letter)
            if col_hidden and not include_hidden:
                continue
            samples = []
            for rr in rows:
                v = sh.cell(row=rr, column=c).value
                samples.append("" if v is None else str(v))
            cols_data.append({"letter": letter, "samples": samples, "hidden": col_hidden, "rows": rows})

    def clear_cards():
        for w in list(cols_container.winfo_children()):
            w.destroy()

    def on_check_toggle(letter):
        var = selected_vars.get(letter)
        if not var: return
        val = _asbool(var)
        letters = list(order_list.get(0, END))
        if val and letter not in letters:
            order_list.insert(END, letter)
        elif not val and letter in letters:
            idx = letters.index(letter); order_list.delete(idx)
        update_results_preview()

    def render_cards():
        clear_cards()
        f = (search_var.get() or "").strip().lower()
        show_header = _asbool(header_var)
        include_hidden = _asbool(include_hidden_var)

        col_index = 0
        for col in cols_data:
            text_blob = " ".join(col["samples"]).lower()
            matches = (not f) or (f in (col["samples"][0].lower() if col["samples"] else "")) or (f in col["letter"].lower()) or (f in text_blob)
            if not matches:
                continue

            var = selected_vars.get(col["letter"])
            if var is None:
                var = IntVar(top, value=0)
                selected_vars[col["letter"]] = var

            card = ttk.Frame(cols_container, padding=6, borderwidth=1, relief="solid")

            # Encabezado como nombre visible (si existe), con fallback a letra
            header_title = ""
            if col["samples"]:
                header_title = (col["samples"][0] or "").strip()
            if not header_title:
                header_title = f"(Columna {col['letter']})"

            # Tags informativos
            tags = []
            if col["hidden"]:
                tags.append("OCULTA")
            if not include_hidden and col["rows"] and col["rows"][0] != 1:
                tags.append(f"fila {col['rows'][0]}→")
            tag_txt = ("  [" + ", ".join(tags) + "]") if tags else ""

            chk = ttk.Checkbutton(card, text=f"{header_title} [{col['letter']}] {tag_txt}",
                                  variable=var, onvalue=1, offvalue=0,
                                  command=lambda l=col["letter"]: on_check_toggle(l))
            chk.grid(row=0, column=0, sticky="w")

            # Vista previa por columna (10 filas)
            lines = []
            for i, s in enumerate(col["samples"][:PREVIEW_COUNT]):
                is_header_line = (i == 0 and show_header)
                prefix = "(encabezado) " if is_header_line else ""
                val = s if s != "" else "—"
                lines.append(f"{prefix}{val}")
            preview_text = "\n".join(lines)

            ttk.Label(card, text=preview_text, justify="left").grid(row=1, column=0, sticky="w", pady=(4, 0))
            card.grid(row=0, column=col_index, padx=6, pady=6, sticky="nw")
            col_index += 1

        cols_container.update_idletasks()
        bbox = canvas.bbox("all")
        if bbox:
            canvas.configure(scrollregion=bbox)
        update_results_preview()

    def update_results_preview():
        preview_list.delete(0, END)
        ordered = list(order_list.get(0, END))
        if not ordered:
            preview_list.insert(END, "Selecciona al menos una columna para ver la vista previa…")
            return

        # Mapa letra -> muestras
        samples_map = {c["letter"]: c["samples"] for c in cols_data}
        show_header = _asbool(header_var)
        start_idx = 1 if show_header else 0

        # Usamos hasta 10 filas de datos reales (sin encabezado si aplica)
        max_len = 0
        for letter in ordered:
            arr = samples_map.get(letter, [])
            max_len = max(max_len, max(0, len(arr) - start_idx))

        items = min(10, max_len)
        if items <= 0:
            preview_list.insert(END, "No hay filas de datos para previsualizar (¿hoja vacía?).")
            return

        for i in range(items):
            parts = []
            for letter in ordered:
                arr = samples_map.get(letter, [])
                idx = start_idx + i
                val = arr[idx] if idx < len(arr) else ""
                val = (val or "").strip()
                if val:
                    parts.append(val)
            joined = sep.join(parts) if parts else "SIN_DATOS"
            preview_list.insert(END, f"{(i+1)}_{joined}")

    def on_ok():
        selected = [letter for letter, var in selected_vars.items() if _asbool(var)]
        if not selected:
            messagebox.showerror("Selecciona columnas", "Debes seleccionar al menos una columna.", parent=top)
            return
        custom = list(order_list.get(0, END))
        ordered = [l for l in custom if l in selected]
        for col in [c["letter"] for c in cols_data if c["letter"] in selected]:
            if col not in ordered:
                ordered.append(col)

        result["ok"] = True
        result["sheet"] = sheet_var.get()
        result["cols"] = ordered
        result["header"] = _asbool(header_var)
        top.destroy()

    def on_cancel():
        top.destroy()

    def on_search(*args):
        render_cards()

    def on_clear():
        search_var.set("")

    def on_sel_all():
        order_list.delete(0, END)
        for col in cols_data:
            selected_vars.setdefault(col["letter"], IntVar(top, value=0)).set(1)
            order_list.insert(END, col["letter"])
        update_results_preview()

    def on_sel_none():
        for col in cols_data:
            selected_vars.setdefault(col["letter"], IntVar(top, value=0)).set(0)
        order_list.delete(0, END)
        update_results_preview()

    cbo.bind("<<ComboboxSelected>>", lambda e: (selected_vars.clear(), build_cols_data(), render_cards(), order_list.delete(0, END)))
    chk_header.configure(command=lambda: (render_cards(), update_results_preview()))
    chk_hidden.configure(command=lambda: (build_cols_data(), render_cards()))
    btn_clear.configure(command=on_clear)
    btn_sel_all.configure(command=on_sel_all)
    btn_sel_none.configure(command=on_sel_none)
    search_var.trace_add("write", lambda *a: on_search())

    # Botonera inferior
    bottombar = ttk.Frame(top, padding=(10, 8))
    bottombar.pack(fill="x")
    btn_ok = ttk.Button(bottombar, text="Aceptar", command=on_ok)
    btn_cancel = ttk.Button(bottombar, text="Cancelar", command=on_cancel)
    btn_ok.pack(side="right", padx=(6, 0))
    btn_cancel.pack(side="right")

    top.bind("<Return>", lambda e: on_ok())
    top.bind("<Escape>", lambda e: on_cancel())

    build_cols_data()
    render_cards()

    top.wait_window()

    try:
        wb.close()
    except Exception:
        pass

    if created_temp_root:
        try:
            parent.destroy()
        except Exception:
            pass

    if result["ok"]:
        return result["sheet"], result["cols"], result["header"]
    return None, None, None
