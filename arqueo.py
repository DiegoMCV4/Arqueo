import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import os

# ── Colores y estilos ──────────────────────────────────────────────────────────
BG_DARK    = "#1a1f2e"
BG_CARD    = "#252b3b"
BG_TABLE   = "#1e2436"
ACCENT     = "#4f8ef7"
ACCENT2    = "#34d399"
DANGER     = "#f87171"
WARNING    = "#fbbf24"
TEXT_MAIN  = "#f0f4ff"
TEXT_DIM   = "#8892aa"
BORDER     = "#323a52"
ROW_ODD    = "#1e2436"
ROW_EVEN   = "#252b3b"
ROW_HOVER  = "#2e3650"

FONT_TITLE  = ("Segoe UI", 20, "bold")
FONT_HEADER = ("Segoe UI", 11, "bold")
FONT_BODY   = ("Segoe UI", 10)
FONT_SMALL  = ("Segoe UI", 9)
FONT_MONO   = ("Consolas", 10)


# ── App principal ──────────────────────────────────────────────────────────────
class ContabilidadApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sistema de Contabilidad — Cruz Vázquez")
        self.geometry("1100x720")
        self.minsize(900, 600)
        self.configure(bg=BG_DARK)
        self.filepath = None
        self.data = {}

        self._build_ui()
        self._ask_file()

    # ── Layout principal ───────────────────────────────────────────────────────
    def _build_ui(self):
        # Header
        header = tk.Frame(self, bg=BG_CARD, pady=12)
        header.pack(fill="x")

        tk.Label(header, text="📒  Sistema de Contabilidad", font=FONT_TITLE,
                 bg=BG_CARD, fg=TEXT_MAIN).pack(side="left", padx=20)

        self.lbl_file = tk.Label(header, text="Sin archivo cargado",
                                 font=FONT_SMALL, bg=BG_CARD, fg=TEXT_DIM)
        self.lbl_file.pack(side="left", padx=10)

        btn_open = tk.Button(header, text="📂  Abrir Excel", font=FONT_BODY,
                             bg=ACCENT, fg="white", relief="flat", cursor="hand2",
                             padx=14, pady=6, command=self._ask_file)
        btn_open.pack(side="right", padx=20)

        # Separador
        tk.Frame(self, bg=BORDER, height=2).pack(fill="x")

        # Tabs
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Custom.TNotebook", background=BG_DARK, borderwidth=0)
        style.configure("Custom.TNotebook.Tab", background=BG_CARD,
                        foreground=TEXT_DIM, font=FONT_HEADER, padding=(18, 10),
                        borderwidth=0)
        style.map("Custom.TNotebook.Tab",
                  background=[("selected", ACCENT)],
                  foreground=[("selected", "white")])

        self.notebook = ttk.Notebook(self, style="Custom.TNotebook")
        self.notebook.pack(fill="both", expand=True, padx=0, pady=0)

        self.tab_diario  = tk.Frame(self.notebook, bg=BG_DARK)
        self.tab_mayor   = tk.Frame(self.notebook, bg=BG_DARK)
        self.tab_arqueo  = tk.Frame(self.notebook, bg=BG_DARK)
        self.tab_resumen = tk.Frame(self.notebook, bg=BG_DARK)

        self.notebook.add(self.tab_diario,  text="  📖  Libro Diario  ")
        self.notebook.add(self.tab_mayor,   text="  📚  Libro Mayor   ")
        self.notebook.add(self.tab_arqueo,  text="  💰  Arqueo de Caja")
        self.notebook.add(self.tab_resumen, text="  📊  Resumen        ")

        # Status bar
        self.status_var = tk.StringVar(value="Listo")
        status_bar = tk.Label(self, textvariable=self.status_var,
                              font=FONT_SMALL, bg=BG_CARD, fg=TEXT_DIM,
                              anchor="w", padx=14, pady=5)
        status_bar.pack(fill="x", side="bottom")

    # ── Abrir archivo ──────────────────────────────────────────────────────────
    def _ask_file(self):
        path = filedialog.askopenfilename(
            title="Seleccionar archivo Excel de Contabilidad",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if path:
            self._load_file(path)

    def _load_file(self, path):
        required = {"Libro Diario", "Libro Mayor", "Arqueo de Caja"}
        try:
            xl = pd.ExcelFile(path)
            sheets = set(xl.sheet_names)
            missing = required - sheets
            if missing:
                messagebox.showerror("Error de validación",
                    f"El archivo no contiene las hojas requeridas:\n• " +
                    "\n• ".join(missing))
                return

            self.filepath = path
            self.data = {s: pd.read_excel(path, sheet_name=s, header=None)
                         for s in required}
            self.lbl_file.config(text=f"📄 {os.path.basename(path)}", fg=ACCENT2)
            self.status_var.set(f"Archivo cargado: {path}")
            self._render_all()
        except Exception as e:
            import traceback
            tb = traceback.format_exc()
            log_path = os.path.join(os.path.dirname(__file__), 'arqueo_error.log')
            try:
                with open(log_path, 'w', encoding='utf-8') as f:
                    f.write('TRACEBACK:\n')
                    f.write(tb)
            except Exception:
                pass
            messagebox.showerror("Error",
                f"No se pudo leer o procesar el archivo:\n{e}\n\nSe ha guardado la traza en:\n{log_path}")
            # también imprimir en consola para quien ejecute desde terminal
            print(tb)

    # ── Render de todas las pestañas ───────────────────────────────────────────
    def _render_all(self):
        self._render_diario()
        self._render_mayor()
        self._render_arqueo()
        self._render_resumen()

    def _fmt_money(self, val, default=""):
        """Formatea un valor como moneda de forma segura; evita errores si val es None u otro tipo."""
        try:
            # intentar convertir a float y formatear
            return f"${float(val):,.2f}"
        except Exception:
            return default

    # ══════════════════════════════════════════════════════════════════════════
    # LIBRO DIARIO
    # ══════════════════════════════════════════════════════════════════════════
    def _render_diario(self):
        for w in self.tab_diario.winfo_children():
            w.destroy()

        df = self.data["Libro Diario"]
        title_info = self._extract_header(df)

        self._section_title(self.tab_diario, "📖 Libro Diario — Registro de Asientos Contables", title_info)

        # Parsear asientos
        asientos = self._parse_diario(df)

        # Validación
        self._validate_diario(self.tab_diario, asientos)

        # Tabla
        container = tk.Frame(self.tab_diario, bg=BG_DARK)
        container.pack(fill="both", expand=True, padx=20, pady=(0, 10))

        cols = ("No.", "Fecha", "Cuenta / Concepto", "Debe", "Haber")
        tree = self._make_treeview(container, cols, col_widths=[50, 100, 340, 100, 100])

        total_debe = total_haber = 0
        for a in asientos:
            no_str = str(a["no"]) if a["no"] else ""
            for i, row in enumerate(a["rows"]):
                tag = "debe" if row.get("debe") else ("haber" if row.get("haber") else "concepto")
                debe_v  = self._fmt_money(row.get('debe')) if row.get("debe") else ""
                haber_v = self._fmt_money(row.get('haber')) if row.get("haber") else ""
                if row.get("debe"):  total_debe  += row["debe"]
                if row.get("haber"): total_haber += row["haber"]
                tree.insert("", "end",
                            values=(no_str if i == 0 else "",
                                    a["fecha"] if i == 0 else "",
                                    row["cuenta"],
                                    debe_v, haber_v),
                            tags=(tag,))
            tree.insert("", "end", values=("", "", "", "", ""), tags=("sep",))

        # Totales
        tree.insert("", "end",
                values=("", "SUMAS IGUALES",
                    "✓ Partida Doble",
                    self._fmt_money(total_debe, f"${0:,.2f}"), self._fmt_money(total_haber, f"${0:,.2f}")),
                tags=("total",))

        tree.tag_configure("debe",    background=ROW_ODD,  foreground="#93c5fd")
        tree.tag_configure("haber",   background=ROW_EVEN, foreground="#86efac")
        tree.tag_configure("concepto",background=ROW_ODD,  foreground=TEXT_DIM)
        tree.tag_configure("sep",     background=BORDER,   foreground=BORDER)
        tree.tag_configure("total",   background="#2d3a5a", foreground=WARNING,
                           font=FONT_HEADER)

    def _parse_diario(self, df):
        asientos = []
        current = None
        for _, row in df.iterrows():
            no, fecha, cuenta, debe, haber = (row.iloc[i] if i < len(row) else None
                                               for i in range(5))
            if pd.isna(no) and pd.isna(fecha) and pd.isna(cuenta):
                continue
            if str(no).strip().isdigit() or (isinstance(no, float) and not pd.isna(no)):
                if current:
                    asientos.append(current)
                current = {"no": int(no), "fecha": str(fecha)[:10] if not pd.isna(fecha) else "", "rows": []}

            if current is None:
                continue
            if not pd.isna(cuenta) and str(cuenta).strip() and \
               not str(cuenta).strip().upper().startswith("SUMAS"):
                r = {"cuenta": str(cuenta).strip()}
                if not pd.isna(debe)  and isinstance(debe,  (int, float)):
                    r["debe"] = float(debe)
                if not pd.isna(haber) and isinstance(haber, (int, float)):
                    r["haber"] = float(haber)
                current["rows"].append(r)

        if current:
            asientos.append(current)
        return asientos

    def _validate_diario(self, parent, asientos):
        frame = tk.Frame(parent, bg=BG_DARK, padx=20, pady=8)
        frame.pack(fill="x")

        ok = True
        msgs = []
        for a in asientos:
            d = sum(r.get("debe", 0) for r in a["rows"])
            h = sum(r.get("haber", 0) for r in a["rows"])
            if abs(d - h) > 0.01:
                ok = False
                msgs.append(f"Asiento #{a['no']}: Debe={d} ≠ Haber={h}")

        if ok:
            badge = tk.Label(frame, text="  ✅  Partida doble correcta — Debe = Haber  ",
                             font=FONT_BODY, bg="#064e3b", fg=ACCENT2,
                             padx=10, pady=4, relief="flat")
        else:
            badge = tk.Label(frame, text=f"  ⚠️  Diferencia encontrada: {'; '.join(msgs)}  ",
                             font=FONT_BODY, bg="#7f1d1d", fg=DANGER,
                             padx=10, pady=4, relief="flat")
        badge.pack(side="left")

    # ══════════════════════════════════════════════════════════════════════════
    # LIBRO MAYOR
    # ══════════════════════════════════════════════════════════════════════════
    def _render_mayor(self):
        for w in self.tab_mayor.winfo_children():
            w.destroy()

        df = self.data["Libro Mayor"]
        title_info = self._extract_header(df)
        self._section_title(self.tab_mayor, "📚 Libro Mayor — Cuentas T", title_info)

        cuentas = self._parse_mayor(df)

        # Validación
        self._validate_mayor(self.tab_mayor, cuentas)

        # Scroll canvas para las tarjetas
        canvas = tk.Canvas(self.tab_mayor, bg=BG_DARK, highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.tab_mayor, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        canvas.pack(fill="both", expand=True, padx=20, pady=10)

        inner = tk.Frame(canvas, bg=BG_DARK)
        win = canvas.create_window((0, 0), window=inner, anchor="nw")

        def on_resize(e):
            canvas.itemconfig(win, width=e.width)
        canvas.bind("<Configure>", on_resize)
        inner.bind("<Configure>", lambda e: canvas.configure(
            scrollregion=canvas.bbox("all")))

        # Tarjetas en grid 2 columnas
        for i, c in enumerate(cuentas):
            self._cuenta_card(inner, c, row=i//2, col=i%2)

        canvas.bind_all("<MouseWheel>",
            lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

    def _parse_mayor(self, df):
        """
        Estructura del Excel (columnas por offset):
          offset 0 → nombre cuenta izquierda
          offset 5 → nombre cuenta derecha
        Fila de encabezado: As. | DEBE | | | HABER
          col offset+0 = As., offset+1 = DEBE, offset+2 = '|', offset+3 = HABER
        """
        cuentas = []
        i = 0
        while i < len(df):
            row = df.iloc[i]
            # Detectar par de cuentas en la misma fila (cols 0 y 5)
            for offset in [0, 5]:
                nombre = row.iloc[offset] if offset < len(row) else None
                if pd.isna(nombre) or str(nombre).strip() == "":
                    continue
                nombre_str = str(nombre).strip()
                # Verificar que la siguiente fila tiene encabezado As./DEBE/HABER (insensible a mayúsculas)
                if i + 1 < len(df):
                    next_row = df.iloc[i + 1]
                    hdr = str(next_row.iloc[offset]).strip() if offset < len(next_row) else ""
                    if hdr.lower() != "as.":
                        continue
                else:
                    continue
                # Leer movimientos a partir de la fila i+2
                movs = []
                j = i + 2
                saldo = None
                while j < len(df):
                    r2 = df.iloc[j]
                    val0 = r2.iloc[offset] if offset < len(r2) else None
                    val0_str = str(val0).strip() if not pd.isna(val0) else ""
                    if "saldo" in val0_str.lower():
                        # col offset+1 = DEBE, offset+2 = '|', offset+3 = HABER
                        debe_s  = r2.iloc[offset + 1] if offset + 1 < len(r2) else None
                        haber_s = r2.iloc[offset + 3] if offset + 3 < len(r2) else None
                        saldo = {
                            "tipo":  val0_str,
                            "debe":  float(debe_s)  if (debe_s  is not None and not pd.isna(debe_s)  and isinstance(debe_s,  (int, float))) else 0,
                            "haber": float(haber_s) if (haber_s is not None and not pd.isna(haber_s) and isinstance(haber_s, (int, float))) else 0,
                        }
                        j += 1
                        break
                    # Fila vacía → fin de esta cuenta
                    cols_slice = [r2.iloc[k] for k in range(offset, min(offset + 4, len(r2)))]
                    if val0_str == "" and all(pd.isna(v) for v in cols_slice):
                        break
                    # Número de asiento
                    try:
                        as_no = int(float(val0)) if (val0 is not None and not pd.isna(val0) and str(val0).strip().replace('.', '', 1).isdigit()) else None
                    except Exception:
                        as_no = None
                    debe_v  = r2.iloc[offset + 1] if offset + 1 < len(r2) else None
                    haber_v = r2.iloc[offset + 3] if offset + 3 < len(r2) else None
                    movs.append({
                        "as":    as_no,
                        "debe":  float(debe_v)  if (debe_v  is not None and not pd.isna(debe_v)  and isinstance(debe_v,  (int, float))) else 0,
                        "haber": float(haber_v) if (haber_v is not None and not pd.isna(haber_v) and isinstance(haber_v, (int, float))) else 0,
                    })
                    j += 1
                cuentas.append({"nombre": nombre_str, "movs": movs, "saldo": saldo})
            i += 1
        return cuentas

    def _cuenta_card(self, parent, cuenta, row, col):
        card = tk.Frame(parent, bg=BG_CARD, bd=0, relief="flat",
                        padx=12, pady=12)
        card.grid(row=row, column=col, padx=8, pady=8, sticky="nsew")
        parent.columnconfigure(col, weight=1)

        # Nombre cuenta
        tk.Label(card, text=cuenta["nombre"], font=FONT_HEADER,
                 bg=BG_CARD, fg=ACCENT).pack(anchor="w")

        # Línea T
        t_frame = tk.Frame(card, bg=BG_CARD)
        t_frame.pack(fill="x", pady=6)

        # DEBE
        left = tk.Frame(t_frame, bg=BG_TABLE, bd=1, relief="solid")
        left.pack(side="left", fill="both", expand=True, padx=(0, 2))
        tk.Label(left, text="DEBE", font=FONT_SMALL, bg=BG_TABLE,
                 fg="#93c5fd").pack(pady=(4,2))
        tk.Frame(left, bg=BORDER, height=1).pack(fill="x")

        # HABER
        right = tk.Frame(t_frame, bg=BG_TABLE, bd=1, relief="solid")
        right.pack(side="right", fill="both", expand=True, padx=(2, 0))
        tk.Label(right, text="HABER", font=FONT_SMALL, bg=BG_TABLE,
                 fg="#86efac").pack(pady=(4,2))
        tk.Frame(right, bg=BORDER, height=1).pack(fill="x")

        total_debe = total_haber = 0
        for m in cuenta["movs"]:
            as_str = str(m['as']) if m['as'] is not None else "?"
            if m["debe"]:
                debe_str = self._fmt_money(m.get('debe', 0), "$0.00").lstrip('$')
                tk.Label(left, text=f"  As.{as_str:>2}  ${debe_str:>8}",
                         font=FONT_MONO, bg=BG_TABLE, fg=TEXT_MAIN,
                         anchor="w").pack(fill="x", padx=4)
                total_debe += m["debe"]
            if m["haber"]:
                haber_str = self._fmt_money(m.get('haber', 0), "$0.00").lstrip('$')
                tk.Label(right, text=f"  As.{as_str:>2}  ${haber_str:>8}",
                         font=FONT_MONO, bg=BG_TABLE, fg=TEXT_MAIN,
                         anchor="w").pack(fill="x", padx=4)
                total_haber += m["haber"]

        # Saldo
        if cuenta["saldo"]:
            saldo_val = cuenta["saldo"]["debe"] or cuenta["saldo"]["haber"]
            es_deudor = "deudor" in cuenta["saldo"]["tipo"].lower()
            saldo_color = "#93c5fd" if es_deudor else "#86efac"
            saldo_label = "Saldo Deudor" if es_deudor else "Saldo Acreedor"
            tk.Frame(card, bg=BORDER, height=1).pack(fill="x", pady=4)
            tk.Label(card,
                     text=f"{saldo_label}: {self._fmt_money(saldo_val, f'${0:,.2f}')}",
                     font=FONT_HEADER, bg=BG_CARD, fg=saldo_color).pack(anchor="e")

    def _validate_mayor(self, parent, cuentas):
        frame = tk.Frame(parent, bg=BG_DARK, padx=20, pady=8)
        frame.pack(fill="x")
        n = len(cuentas)
        badge = tk.Label(frame,
                         text=f"  📚  {n} cuentas encontradas  ",
                         font=FONT_BODY, bg="#1e3a5f", fg=ACCENT,
                         padx=10, pady=4)
        badge.pack(side="left")

    # ══════════════════════════════════════════════════════════════════════════
    # ARQUEO DE CAJA
    # ══════════════════════════════════════════════════════════════════════════
    def _render_arqueo(self):
        for w in self.tab_arqueo.winfo_children():
            w.destroy()

        df = self.data["Arqueo de Caja"]
        title_info = self._extract_header(df)
        self._section_title(self.tab_arqueo, "💰 Arqueo de Caja Chica", title_info)

        data = self._parse_arqueo(df)

        canvas = tk.Canvas(self.tab_arqueo, bg=BG_DARK, highlightthickness=0)
        scrollbar = ttk.Scrollbar(self.tab_arqueo, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        canvas.pack(fill="both", expand=True, padx=20, pady=10)

        inner = tk.Frame(canvas, bg=BG_DARK)
        win = canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(win, width=e.width))
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        left_col  = tk.Frame(inner, bg=BG_DARK)
        right_col = tk.Frame(inner, bg=BG_DARK)
        left_col.grid(row=0, column=0, padx=8, pady=8, sticky="nsew")
        right_col.grid(row=0, column=1, padx=8, pady=8, sticky="nsew")
        inner.columnconfigure(0, weight=1)
        inner.columnconfigure(1, weight=1)

        # — Comprobantes —
        self._card_comprobantes(left_col, data)

        # — Conteo físico —
        self._card_conteo(right_col, data)

        # — Resultado —
        self._card_resultado(inner, data)

    def _parse_arqueo(self, df):
        """
        Columnas del Excel de Arqueo:
          col 0 = Concepto / Denominación
          col 1 = Detalle / Cantidad
          col 2 = Parcial / Subtotal (vacío en monedas/billetes → calcular)
          col 3 = Total (raramente usado)
        """
        data = {"fondo": 0, "gastos": [], "monedas": [], "billetes": []}
        section = None
        for _, row in df.iterrows():
            c0 = str(row.iloc[0]).strip() if not pd.isna(row.iloc[0]) else ""
            c1 = str(row.iloc[1]).strip() if len(row) > 1 and not pd.isna(row.iloc[1]) else ""
            c2 = row.iloc[2] if len(row) > 2 and not pd.isna(row.iloc[2]) else None
            c0_up = c0.upper()

            # ── Detectar sección ──────────────────────────────────────────────
            if "COMPROBANTES" in c0_up:
                section = "comp"; continue
            if "CONTEO" in c0_up and ("FISICO" in c0_up or "FÍSICO" in c0_up):
                section = "conteo"; continue
            if c0_up == "MONEDAS" or (section == "conteo" and "MONEDAS" in c0_up):
                section = "monedas"; continue
            if "BILLETES" in c0_up:
                section = "billetes"; continue
            if "RESULTADO" in c0_up:
                section = "resultado"; continue

            # ── Sección COMPROBANTES ──────────────────────────────────────────
            if section == "comp":
                if "fondo" in c0.lower():
                    # El monto está en col 2 (Parcial)
                    val = row.iloc[2] if len(row) > 2 else None
                    if val is not None and not pd.isna(val) and isinstance(val, (int, float)):
                        data["fondo"] = float(val)
                elif c0 and c0 not in ("Concepto", "") \
                        and "total" not in c0.lower() \
                        and "efectivo" not in c0.lower():
                    # Gasto: monto en col 2
                    val = row.iloc[2] if len(row) > 2 else None
                    monto = float(val) if (val is not None and not pd.isna(val) and isinstance(val, (int, float))) else 0
                    if monto:
                        data["gastos"].append({"concepto": c0, "detalle": c1, "monto": monto})

            # ── Sección MONEDAS / BILLETES ────────────────────────────────────
            elif section in ("monedas", "billetes"):
                # Saltar filas de encabezado o totales
                if any(kw in c0_up for kw in ("CANTIDAD", "SUBTOTAL", "TOTAL", "DENOMINACI")):
                    continue
                try:
                    denom = float(c0)   # denominación numérica
                    cant_raw = c1.strip()
                    cant = float(cant_raw) if cant_raw.replace(".", "", 1).isdigit() else 0
                    if denom > 0:
                        subtotal = denom * cant   # calcular (los valores de fórmula no los lee pandas)
                        data[section].append({
                            "denom": denom,
                            "cantidad": int(cant),
                            "subtotal": subtotal
                        })
                except (ValueError, TypeError):
                    pass

        return data

    def _card_comprobantes(self, parent, data):
        card = tk.Frame(parent, bg=BG_CARD, padx=14, pady=14)
        card.pack(fill="both", expand=True)

        tk.Label(card, text="📋 Comprobantes de Gasto", font=FONT_HEADER,
                 bg=BG_CARD, fg=ACCENT).pack(anchor="w", pady=(0, 8))

        # Fondo
        f = tk.Frame(card, bg="#1e3a5f")
        f.pack(fill="x", pady=2)
        tk.Label(f, text="  Fondo inicial", font=FONT_BODY, bg="#1e3a5f",
                 fg=TEXT_DIM, anchor="w").pack(side="left", padx=8, pady=6)
        tk.Label(f, text=self._fmt_money(data.get('fondo', 0), f"${0:,.2f}"), font=FONT_HEADER,
             bg="#1e3a5f", fg=ACCENT2, anchor="e").pack(side="right", padx=8)

        total_gastos = 0
        for g in data["gastos"]:
            row = tk.Frame(card, bg=BG_TABLE)
            row.pack(fill="x", pady=1)
            tk.Label(row, text=f"  {g['concepto']}", font=FONT_BODY,
                     bg=BG_TABLE, fg=TEXT_MAIN, anchor="w").pack(side="left", padx=8, pady=5)
            tk.Label(row, text=g["detalle"], font=FONT_SMALL,
                     bg=BG_TABLE, fg=TEXT_DIM).pack(side="left")
            tk.Label(row, text=self._fmt_money(g['monto'], f"${0:,.2f}"), font=FONT_MONO,
                     bg=BG_TABLE, fg=DANGER, anchor="e").pack(side="right", padx=8)
            total_gastos += g["monto"]

        tk.Frame(card, bg=BORDER, height=1).pack(fill="x", pady=6)

        r1 = tk.Frame(card, bg=BG_CARD)
        r1.pack(fill="x")
        tk.Label(r1, text="Total gastos comprobados:", font=FONT_HEADER,
                 bg=BG_CARD, fg=TEXT_DIM).pack(side="left")
        tk.Label(r1, text=self._fmt_money(total_gastos, f"${0:,.2f}"), font=FONT_HEADER,
             bg=BG_CARD, fg=DANGER).pack(side="right")

        efectivo_esp = data["fondo"] - total_gastos
        r2 = tk.Frame(card, bg=BG_CARD)
        r2.pack(fill="x", pady=4)
        tk.Label(r2, text="Efectivo esperado en caja:", font=FONT_HEADER,
                 bg=BG_CARD, fg=TEXT_DIM).pack(side="left")
        tk.Label(r2, text=self._fmt_money(efectivo_esp, f"${0:,.2f}"), font=FONT_HEADER,
             bg=BG_CARD, fg=ACCENT2).pack(side="right")

        data["total_gastos"] = total_gastos
        data["efectivo_esperado"] = efectivo_esp

    def _card_conteo(self, parent, data):
        card = tk.Frame(parent, bg=BG_CARD, padx=14, pady=14)
        card.pack(fill="both", expand=True)

        tk.Label(card, text="🪙 Conteo Físico de Efectivo", font=FONT_HEADER,
                 bg=BG_CARD, fg=ACCENT).pack(anchor="w", pady=(0, 8))

        total_monedas = total_billetes = 0

        for section, label, color, items in [
            ("monedas",  "MONEDAS",  "#fbbf24", data["monedas"]),
            ("billetes", "BILLETES", "#86efac", data["billetes"]),
        ]:
            tk.Label(card, text=label, font=FONT_SMALL, bg=BG_CARD,
                     fg=color).pack(anchor="w", pady=(6, 2))

            hdr = tk.Frame(card, bg=BORDER)
            hdr.pack(fill="x")
            for t, w, a in [("Denom.", 80, "w"), ("Cantidad", 80, "center"), ("Subtotal", 100, "e")]:
                tk.Label(hdr, text=t, font=FONT_SMALL, bg=BORDER,
                         fg=TEXT_DIM, width=w//8, anchor=a).pack(side="left", padx=4, pady=3)

            sub_total = 0
            for item in items:
                row = tk.Frame(card, bg=ROW_ODD)
                row.pack(fill="x", pady=1)
                tk.Label(row, text=f"  ${item['denom']:.0f}", font=FONT_MONO,
                         bg=ROW_ODD, fg=TEXT_MAIN, width=10, anchor="w").pack(side="left", pady=4)
                tk.Label(row, text=f"× {item['cantidad']}", font=FONT_MONO,
                         bg=ROW_ODD, fg=TEXT_DIM, width=8, anchor="center").pack(side="left")
                tk.Label(row, text=self._fmt_money(item['subtotal'], f"${0:,.2f}"), font=FONT_MONO,
                         bg=ROW_ODD, fg=color, anchor="e").pack(side="right", padx=8)
                sub_total += item["subtotal"]

            sr = tk.Frame(card, bg=BG_CARD)
            sr.pack(fill="x", pady=2)
            tk.Label(sr, text=f"Total {label.lower()}:", font=FONT_SMALL,
                     bg=BG_CARD, fg=TEXT_DIM).pack(side="left")
            tk.Label(sr, text=self._fmt_money(sub_total, f"${0:,.2f}"), font=FONT_BODY,
                     bg=BG_CARD, fg=color).pack(side="right")

            if section == "monedas": total_monedas = sub_total
            else: total_billetes = sub_total

        tk.Frame(card, bg=BORDER, height=1).pack(fill="x", pady=6)

        total_fisico = total_monedas + total_billetes
        rt = tk.Frame(card, bg=BG_CARD)
        rt.pack(fill="x")
        tk.Label(rt, text="✓ TOTAL EFECTIVO EN CAJA:", font=FONT_HEADER,
                 bg=BG_CARD, fg=TEXT_MAIN).pack(side="left")
        tk.Label(rt, text=self._fmt_money(total_fisico, f"${0:,.2f}"), font=FONT_HEADER,
             bg=BG_CARD, fg=ACCENT).pack(side="right")

        data["efectivo_fisico"] = total_fisico

    def _card_resultado(self, parent, data):
        diferencia = data.get("efectivo_fisico", 0) - data.get("efectivo_esperado", 0)
        ok = abs(diferencia) < 0.01
        bg_color = "#064e3b" if ok else "#7f1d1d"
        fg_color = ACCENT2 if ok else DANGER
        icono    = "✅" if ok else "⚠️"
        texto    = "ARQUEO CORRECTO" if ok else "DIFERENCIA DETECTADA"

        card = tk.Frame(parent, bg=bg_color, padx=20, pady=16)
        card.grid(row=1, column=0, columnspan=2, padx=8, pady=8, sticky="ew")

        tk.Label(card, text=f"{icono}  {texto}", font=FONT_TITLE,
                 bg=bg_color, fg=fg_color).pack(anchor="center")

        detail_frame = tk.Frame(card, bg=bg_color)
        detail_frame.pack(pady=10)

        for label, value, color in [
            ("Efectivo físico contado:",  data.get("efectivo_fisico",   0), ACCENT),
            ("Efectivo esperado en caja:", data.get("efectivo_esperado", 0), ACCENT2),
            ("Diferencia:",                diferencia,                       fg_color),
        ]:
            row = tk.Frame(detail_frame, bg=bg_color)
            row.pack(fill="x", pady=2)
            tk.Label(row, text=label, font=FONT_BODY, bg=bg_color,
                     fg=TEXT_DIM, width=32, anchor="w").pack(side="left")
            tk.Label(row, text=self._fmt_money(value, f"${0:,.2f}"), font=FONT_HEADER,
                     bg=bg_color, fg=color).pack(side="left", padx=10)

    # ══════════════════════════════════════════════════════════════════════════
    # RESUMEN EJECUTIVO
    # ══════════════════════════════════════════════════════════════════════════
    def _render_resumen(self):
        for w in self.tab_resumen.winfo_children():
            w.destroy()

        self._section_title(self.tab_resumen, "📊 Resumen Ejecutivo", "")

        # Recalcular datos
        df_d = self.data["Libro Diario"]
        asientos = self._parse_diario(df_d)
        total_debe = sum(r.get("debe", 0) for a in asientos for r in a["rows"])
        total_haber = sum(r.get("haber", 0) for a in asientos for r in a["rows"])
        balance_ok = abs(total_debe - total_haber) < 0.01

        df_a = self.data["Arqueo de Caja"]
        data_a = self._parse_arqueo(df_a)
        total_gastos = sum(g["monto"] for g in data_a["gastos"])
        ef_esperado  = data_a["fondo"] - total_gastos

        total_m = sum(i["subtotal"] for i in data_a["monedas"])
        total_b = sum(i["subtotal"] for i in data_a["billetes"])
        ef_fisico = total_m + total_b
        arqueo_ok = abs(ef_fisico - ef_esperado) < 0.01

        # Cards métricas
        metrics = tk.Frame(self.tab_resumen, bg=BG_DARK)
        metrics.pack(fill="x", padx=20, pady=10)

        cards_data = [
            ("📖 Asientos Diario", str(len(asientos)), ACCENT, "registros"),
            ("💵 Total Movimientos", self._fmt_money(total_debe, f"${0:,.2f}"), ACCENT2, "debe = haber"),
            ("🏦 Fondo Caja Chica", self._fmt_money(data_a.get('fondo', 0), f"${0:,.2f}"), WARNING, "inicial"),
            ("💸 Total Gastos", self._fmt_money(total_gastos, f"${0:,.2f}"), DANGER, "comprobados"),
            ("✅ Efectivo Esperado", self._fmt_money(ef_esperado, f"${0:,.2f}"), ACCENT2, "en caja"),
            ("🪙 Efectivo Físico", self._fmt_money(ef_fisico, f"${0:,.2f}"), ACCENT, "contado"),
        ]

        for i, (title, value, color, sub) in enumerate(cards_data):
            card = tk.Frame(metrics, bg=BG_CARD, padx=16, pady=12)
            card.grid(row=0, column=i, padx=6, pady=6, sticky="ew")
            metrics.columnconfigure(i, weight=1)
            tk.Label(card, text=title, font=FONT_SMALL, bg=BG_CARD,
                     fg=TEXT_DIM).pack(anchor="w")
            tk.Label(card, text=value, font=("Segoe UI", 16, "bold"),
                     bg=BG_CARD, fg=color).pack(anchor="w", pady=(4, 2))
            tk.Label(card, text=sub, font=FONT_SMALL, bg=BG_CARD,
                     fg=TEXT_DIM).pack(anchor="w")

        # Indicadores
        ind_frame = tk.Frame(self.tab_resumen, bg=BG_DARK)
        ind_frame.pack(fill="x", padx=20, pady=6)

        for label, ok, detail in [
            ("Partida Doble (Diario)", balance_ok, f"Debe {self._fmt_money(total_debe)} = Haber {self._fmt_money(total_haber)}"),
            ("Arqueo de Caja",         arqueo_ok,  f"Físico {self._fmt_money(ef_fisico)} vs Esperado {self._fmt_money(ef_esperado)}"),
        ]:
            row = tk.Frame(ind_frame, bg=BG_CARD, padx=14, pady=10)
            row.pack(fill="x", pady=4)
            icon = "✅" if ok else "❌"
            color = ACCENT2 if ok else DANGER
            tk.Label(row, text=f"{icon}  {label}", font=FONT_HEADER,
                     bg=BG_CARD, fg=color).pack(side="left")
            tk.Label(row, text=detail, font=FONT_BODY, bg=BG_CARD,
                     fg=TEXT_DIM).pack(side="right")

        # Tabla gastos
        tk.Label(self.tab_resumen, text="Desglose de Gastos de Caja Chica",
                 font=FONT_HEADER, bg=BG_DARK, fg=TEXT_MAIN).pack(anchor="w", padx=20, pady=(12, 4))

        container = tk.Frame(self.tab_resumen, bg=BG_DARK)
        container.pack(fill="both", expand=True, padx=20, pady=(0, 12))

        cols = ("Concepto", "Detalle", "Monto", "% del Fondo")
        tree = self._make_treeview(container, cols, col_widths=[200, 250, 120, 120])

        for g in data_a["gastos"]:
            pct = (g.get("monto", 0) / data_a.get("fondo", 1)) * 100 if data_a.get("fondo", 0) else 0
            tree.insert("", "end",
                values=(g["concepto"], g["detalle"],
                    self._fmt_money(g.get('monto', 0), f"${0:,.2f}"), f"{pct:.1f}%"),
                tags=("row",))
        tree.tag_configure("row", background=ROW_ODD, foreground=TEXT_MAIN)

    # ══════════════════════════════════════════════════════════════════════════
    # UTILIDADES
    # ══════════════════════════════════════════════════════════════════════════
    def _extract_header(self, df):
        lines = []
        for i in range(min(4, len(df))):
            val = df.iloc[i, 0]
            if not pd.isna(val):
                lines.append(str(val).strip())
        return "  |  ".join(lines[:3])

    def _section_title(self, parent, title, subtitle):
        frame = tk.Frame(parent, bg=BG_DARK, pady=12, padx=20)
        frame.pack(fill="x")
        tk.Label(frame, text=title, font=("Segoe UI", 15, "bold"),
                 bg=BG_DARK, fg=TEXT_MAIN).pack(anchor="w")
        if subtitle:
            tk.Label(frame, text=subtitle, font=FONT_SMALL,
                     bg=BG_DARK, fg=TEXT_DIM).pack(anchor="w")
        tk.Frame(parent, bg=ACCENT, height=2).pack(fill="x", padx=20)

    def _make_treeview(self, parent, cols, col_widths=None):
        style = ttk.Style()
        style.configure("Dark.Treeview",
                        background=BG_TABLE, foreground=TEXT_MAIN,
                        fieldbackground=BG_TABLE, rowheight=28,
                        borderwidth=0, font=FONT_BODY)
        style.configure("Dark.Treeview.Heading",
                        background=BG_CARD, foreground=ACCENT,
                        font=FONT_HEADER, borderwidth=0)
        style.map("Dark.Treeview",
                  background=[("selected", ACCENT)],
                  foreground=[("selected", "white")])

        frame = tk.Frame(parent, bg=BG_TABLE)
        frame.pack(fill="both", expand=True)

        vsb = ttk.Scrollbar(frame, orient="vertical")
        vsb.pack(side="right", fill="y")

        tree = ttk.Treeview(frame, columns=cols, show="headings",
                            style="Dark.Treeview", yscrollcommand=vsb.set)
        vsb.config(command=tree.yview)

        for i, col in enumerate(cols):
            w = col_widths[i] if col_widths and i < len(col_widths) else 120
            tree.heading(col, text=col)
            tree.column(col, width=w, anchor="center" if i > 1 else "w", minwidth=60)

        tree.pack(fill="both", expand=True)
        return tree


# ── Entry point ────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = ContabilidadApp()
    app.mainloop()