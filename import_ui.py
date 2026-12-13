"""
Interfaz gráfica del asistente de importación multiformato e historial de importaciones.
Diseñada para integrarse limpiamente con la ventana principal sin duplicar lógica.
"""
import getpass
import os
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import database as db
import importer
import pdf_export


# Paleta compartida con la ventana principal
BG_DARK  = "#1a1a2e"
BG_MID   = "#16213e"
BG_CARD  = "#0f3460"
BG_INPUT = "#1a1a3e"
FG_TEXT  = "#e0e0e0"
FG_LABEL = "#a0b4d0"
ACCENT   = "#e94560"
ACCENT2  = "#0ea5e9"
ACCENT3  = "#22c55e"
HOVER    = "#533483"
WHITE    = "#ffffff"
YELLOW   = "#fbbf24"
ORANGE   = "#f97316"


def formatear_clp(valor, incluir_clp=False):
    """Formatea un monto en pesos chilenos usando el helper compartido."""
    return pdf_export.formatear_moneda(valor, incluir_clp=incluir_clp)


def formatear_porcentaje(valor):
    """Formatea un porcentaje sin perder decimales (30 -> '30%', 19.5 -> '19.5%')."""
    try:
        v = round(float(valor or 0.0), 4)
    except (ValueError, TypeError):
        v = 0.0
    if v.is_integer():
        return f"{int(v)}%"
    return f"{v:g}%"


class ImportWizardDialog(tk.Toplevel):
    """Asistente paso a paso para importar inventario desde Excel, CSV, JSON o XML."""

    def __init__(self, parent, btn_cls=tk.Button, on_imported=None):
        super().__init__(parent)
        self.parent_app = parent
        self.btn_cls = btn_cls
        self.on_imported = on_imported

        self.title("📥 Importación de Inventario Multiformato")
        self.geometry("1080x720")
        self.minsize(940, 620)
        self.configure(bg=BG_DARK)
        self.transient(parent)
        self.grab_set()

        # Estado del asistente
        self.paquete_archivo = None
        self.mapeo_combos = {}
        self.mapeo_actual = {}
        self.no_reconocidas = []
        self.filas_analizadas = []
        self.contadores = {}
        self.ubicaciones_nuevas = []
        self.confirmar_crear_ubicaciones = False
        self.filtro_preview = "todos"
        self.productos_exacto = {}
        self.productos_lower = {}
        self.ubicaciones_map = {}

        self._build_ui()

    def _btn(self, master, **kwargs):
        if self.btn_cls is tk.Button:
            kwargs.pop("bg_color", None)
            kwargs.pop("hover_color", None)
        return self.btn_cls(master, **kwargs)

    def _build_ui(self):
        # ── Cabecera ──
        header = tk.Frame(self, bg=BG_MID, padx=14, pady=10)
        header.pack(fill="x")

        tk.Label(
            header,
            text="📥 IMPORTAR INVENTARIO (Excel .xlsx/.xls, CSV, JSON, XML)",
            bg=BG_MID, fg=WHITE, font=("Segoe UI", 13, "bold")
        ).pack(side="left")

        user_box = tk.Frame(header, bg=BG_MID)
        user_box.pack(side="right")
        tk.Label(user_box, text="Usuario:", bg=BG_MID, fg=FG_LABEL,
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))
        self.entry_usuario = tk.Entry(
            user_box, bg=BG_INPUT, fg=WHITE, insertbackground=WHITE,
            font=("Segoe UI", 9), relief="flat", bd=3, width=16
        )
        self.entry_usuario.pack(side="left")
        self.entry_usuario.insert(0, getpass.getuser() or "local")

        # ── Barra Paso 1: Selección de archivo y hoja ──
        file_bar = tk.Frame(self, bg=BG_CARD, padx=12, pady=8)
        file_bar.pack(fill="x", padx=10, pady=(8, 4))

        self._btn(
            file_bar, text="📂 Seleccionar Archivo", bg_color=ACCENT2,
            padx=12, pady=4, font=("Segoe UI", 9, "bold"),
            command=self._seleccionar_archivo
        ).pack(side="left", padx=(0, 8))

        self.lbl_archivo = tk.Label(
            file_bar, text="Ningún archivo seleccionado (máx. 15 MB)",
            bg=BG_CARD, fg=FG_LABEL, font=("Segoe UI", 9)
        )
        self.lbl_archivo.pack(side="left", fill="x", expand=True)

        tk.Label(file_bar, text="Hoja:", bg=BG_CARD, fg=FG_LABEL,
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(8, 4))
        self.combo_hoja = ttk.Combobox(file_bar, state="disabled", width=20, font=("Segoe UI", 9))
        self.combo_hoja.pack(side="left")
        self.combo_hoja.bind("<<ComboboxSelected>>", self._on_cambiar_hoja)

        # Banner de aviso por posible reimportación
        self.lbl_alerta_repetido = tk.Label(
            self, text="", bg="#7c2d12", fg=YELLOW,
            font=("Segoe UI", 9, "bold"), anchor="w", padx=12, pady=4
        )

        # ── Pestañas internas del asistente (Paso 2: Mapeo | Paso 3: Vista Previa) ──
        self.tabs = ttk.Notebook(self)
        self.tabs.pack(fill="both", expand=True, padx=10, pady=6)

        self.tab_mapeo = tk.Frame(self.tabs, bg=BG_DARK)
        self.tab_preview = tk.Frame(self.tabs, bg=BG_DARK)

        self.tabs.add(self.tab_mapeo, text="  1️⃣ Asociación de Columnas  ")
        self.tabs.add(self.tab_preview, text="  2️⃣ Vista Previa, Validación y Duplicados  ")

        self._build_tab_mapeo()
        self._build_tab_preview()

    # ════════════════════════════════════════════════════
    #  PASO 2 : ASOCIACIÓN MANUAL Y DETECCIÓN AUTOMÁTICA
    # ════════════════════════════════════════════════════
    def _build_tab_mapeo(self):
        top = tk.Frame(self.tab_mapeo, bg=BG_MID, padx=10, pady=8)
        top.pack(fill="x", padx=8, pady=(8, 4))

        self.lbl_mapeo_resumen = tk.Label(
            top,
            text="Selecciona un archivo arriba para detectar automáticamente las columnas.",
            bg=BG_MID, fg=FG_LABEL, font=("Segoe UI", 9, "bold")
        )
        self.lbl_mapeo_resumen.pack(side="left")

        self._btn(
            top, text="Analizar y Ver Vista Previa ➜", bg_color=ACCENT3,
            padx=12, pady=4, font=("Segoe UI", 9, "bold"),
            command=self._generar_vista_previa
        ).pack(side="right")

        self._btn(
            top, text="🪄 Redetectar Auto", bg_color=HOVER,
            padx=10, pady=4, font=("Segoe UI", 9),
            command=self._redetectar_auto
        ).pack(side="right", padx=(0, 8))

        # Canvas scrollable para listar todas las columnas del archivo
        cont = tk.Frame(self.tab_mapeo, bg=BG_DARK)
        cont.pack(fill="both", expand=True, padx=8, pady=(4, 8))

        self.map_canvas = tk.Canvas(cont, bg=BG_DARK, highlightthickness=0)
        scr = ttk.Scrollbar(cont, orient="vertical", command=self.map_canvas.yview)
        self.map_inner = tk.Frame(self.map_canvas, bg=BG_DARK)

        self.map_inner.bind(
            "<Configure>",
            lambda e: self.map_canvas.configure(scrollregion=self.map_canvas.bbox("all"))
        )
        self.map_canvas_win = self.map_canvas.create_window((0, 0), window=self.map_inner, anchor="nw")
        self.map_canvas.bind(
            "<Configure>",
            lambda e: self.map_canvas.itemconfig(self.map_canvas_win, width=e.width)
        )
        self.map_canvas.configure(yscrollcommand=scr.set)
        self.map_canvas.pack(side="left", fill="both", expand=True)
        scr.pack(side="right", fill="y")

    def _poblar_mapeo_ui(self):
        for w in self.map_inner.winfo_children():
            w.destroy()
        self.mapeo_combos = {}

        if not self.paquete_archivo:
            return

        headers = self.paquete_archivo["headers"]
        rows = self.paquete_archivo["rows"]

        # Encabezados de grilla
        hdr_row = tk.Frame(self.map_inner, bg=BG_CARD, pady=6, padx=8)
        hdr_row.pack(fill="x", pady=(0, 4))
        for txt, w in [("Columna en Archivo", 26), ("Estado Detección", 16),
                       ("Muestra de Datos", 34), ("Campo del Sistema", 30)]:
            tk.Label(hdr_row, text=txt, bg=BG_CARD, fg=WHITE,
                     font=("Segoe UI", 9, "bold"), width=w, anchor="w").pack(side="left", padx=4)

        opciones = [label for _, label in importer.CAMPOS_DESTINO]

        for idx, col_name in enumerate(headers):
            bg = BG_MID if idx % 2 == 0 else "#121b33"
            rframe = tk.Frame(self.map_inner, bg=bg, pady=5, padx=8)
            rframe.pack(fill="x", pady=1)

            campo_auto = self.mapeo_actual.get(idx, "")
            estado_txt = "✅ Reconocida" if campo_auto else "❓ No reconocida"
            estado_fg = ACCENT3 if campo_auto else YELLOW

            muestras = []
            for r in rows[:2]:
                if idx < len(r) and r[idx]:
                    val_s = r[idx][:24] + ("..." if len(r[idx]) > 24 else "")
                    muestras.append(val_s)
            muestra_txt = " | ".join(muestras) if muestras else "(vacío)"

            tk.Label(rframe, text=col_name[:28], bg=bg, fg=WHITE,
                     font=("Segoe UI", 9, "bold"), width=26, anchor="w").pack(side="left", padx=4)
            tk.Label(rframe, text=estado_txt, bg=bg, fg=estado_fg,
                     font=("Segoe UI", 9), width=16, anchor="w").pack(side="left", padx=4)
            tk.Label(rframe, text=muestra_txt, bg=bg, fg=FG_LABEL,
                     font=("Segoe UI", 8), width=34, anchor="w").pack(side="left", padx=4)

            cb = ttk.Combobox(rframe, state="readonly", values=opciones, width=28, font=("Segoe UI", 9))
            cb.set(importer.CAMPO_LABELS.get(campo_auto, importer.CAMPO_LABELS[""]))
            cb.pack(side="left", padx=4)
            cb.bind("<<ComboboxSelected>>", lambda e: self._actualizar_resumen_mapeo())
            self.mapeo_combos[idx] = cb

        self._actualizar_resumen_mapeo()

    def _leer_mapeo_desde_ui(self):
        mapeo = {}
        duplicados = []
        usados = set()
        for idx, cb in self.mapeo_combos.items():
            campo = importer.LABEL_TO_CAMPO.get(cb.get(), "")
            mapeo[idx] = campo
            if campo:
                if campo in usados:
                    duplicados.append(importer.CAMPO_LABELS.get(campo, campo))
                usados.add(campo)
        return mapeo, duplicados

    def _actualizar_resumen_mapeo(self):
        if not self.paquete_archivo:
            return
        headers = self.paquete_archivo["headers"]
        mapeo, dup_cols = self._leer_mapeo_desde_ui()
        no_rec = [headers[i] for i in range(len(headers)) if not mapeo.get(i)]
        total_filas = len(self.paquete_archivo["rows"])
        resumen = (
            f"Archivo {self.paquete_archivo['formato']} | {total_filas} registros | "
            f"{len(headers) - len(no_rec)}/{len(headers)} columnas asignadas | "
            f"{len(no_rec)} ignoradas/no reconocidas"
        )
        if dup_cols:
            resumen += f" | ⚠️ Campo repetido: {', '.join(dup_cols)}"
        self.lbl_mapeo_resumen.config(text=resumen, fg=YELLOW if dup_cols else FG_TEXT)

    def _redetectar_auto(self):
        if not self.paquete_archivo:
            return
        self.mapeo_actual, self.no_reconocidas = importer.detectar_mapeo_columnas(
            self.paquete_archivo["headers"]
        )
        self._poblar_mapeo_ui()

    # ════════════════════════════════════════════════════
    #  PASO 3 : VISTA PREVIA, VALIDACIONES Y DUPLICADOS
    # ════════════════════════════════════════════════════
    def _build_tab_preview(self):
        # Fila superior de tarjetas / filtros
        cards = tk.Frame(self.tab_preview, bg=BG_DARK)
        cards.pack(fill="x", padx=8, pady=(8, 4))

        self.btn_filtros_prev = {}
        filtros = [
            ("todos", "📊 Todos (0)", ACCENT2),
            ("nuevo", "✅ Nuevos (0)", ACCENT3),
            ("duplicado_bd", "🟡 Duplicados BD (0)", "#ca8a04"),
            ("revision", "🟠 Para Revisión (0)", ORANGE),
            ("errores", "🔴 Errores / Repetidos (0)", ACCENT),
        ]
        for clave, texto, color in filtros:
            b = self._btn(
                cards, text=texto, bg_color=BG_CARD if clave != "todos" else color,
                padx=8, pady=4, font=("Segoe UI", 9, "bold"),
                command=lambda c=clave: self._cambiar_filtro_preview(c)
            )
            b.pack(side="left", padx=(0, 6))
            self.btn_filtros_prev[clave] = (b, color)

        self.lbl_cols_ignoradas = tk.Label(
            cards, text="", bg=BG_DARK, fg=FG_LABEL, font=("Segoe UI", 8, "italic")
        )
        self.lbl_cols_ignoradas.pack(side="right")

        # Barra condicional para ubicaciones nuevas detectadas (botón primero para evitar recortes)
        self.bar_ubicaciones = tk.Frame(self.tab_preview, bg="#1e3a5f", padx=10, pady=6)
        self.btn_confirmar_ubis = self._btn(
            self.bar_ubicaciones, text="📍 Crear ubicaciones nuevas",
            bg_color=ACCENT3, padx=10, pady=3, font=("Segoe UI", 9, "bold"),
            command=self._toggle_confirmar_ubicaciones
        )
        self.btn_confirmar_ubis.pack(side="right", padx=(8, 0))

        self.lbl_ubis_nuevas = tk.Label(
            self.bar_ubicaciones, text="", bg="#1e3a5f", fg=YELLOW,
            font=("Segoe UI", 9, "bold"), anchor="w"
        )
        self.lbl_ubis_nuevas.pack(side="left", fill="x", expand=True)

        # Barra de acciones sobre duplicados y edición
        self.act_bar_prev = tk.Frame(self.tab_preview, bg=BG_MID, padx=8, pady=6)
        act_bar = self.act_bar_prev
        act_bar.pack(fill="x", padx=8, pady=(0, 4))

        self._btn(
            act_bar, text="✏️ Editar Fila / Revisión", bg_color=ACCENT2,
            padx=9, pady=3, font=("Segoe UI", 9, "bold"),
            command=self._editar_fila_seleccionada
        ).pack(side="left", padx=(0, 6))

        self._btn(
            act_bar, text="👁️ Revisar Duplicado", bg_color=HOVER,
            padx=9, pady=3, font=("Segoe UI", 9, "bold"),
            command=self._revisar_duplicado_seleccionado
        ).pack(side="left", padx=(0, 6))

        self._btn(
            act_bar, text="⏭️ Omitir Duplicados", bg_color="#475569",
            padx=9, pady=3, font=("Segoe UI", 9),
            command=lambda: self._decidir_todos_duplicados("omitir")
        ).pack(side="left", padx=(0, 6))

        self._btn(
            act_bar, text="🔄 Autorizar Actualizar Duplicados", bg_color=ORANGE,
            padx=9, pady=3, font=("Segoe UI", 9, "bold"),
            command=lambda: self._decidir_todos_duplicados("actualizar")
        ).pack(side="left")

        # Tabla de vista previa
        tframe = tk.Frame(self.tab_preview, bg=BG_DARK)
        tframe.pack(fill="both", expand=True, padx=8, pady=(0, 4))

        cols = ("fila", "estado", "codigo", "nombre", "modelo", "cantidad",
                "ubicacion", "neto", "pct", "venta", "motivo")
        self.tree_prev = ttk.Treeview(tframe, columns=cols, show="headings", selectmode="browse")
        heads = {
            "fila": ("Fila", 45),
            "estado": ("Estado / Acción", 145),
            "codigo": ("Código", 85),
            "nombre": ("Nombre", 170),
            "modelo": ("Marca", 85),
            "cantidad": ("Cant.", 55),
            "ubicacion": ("Ubicación", 105),
            "neto": ("Neto CLP", 85),
            "pct": ("% Gan.", 55),
            "venta": ("Venta CLP", 85),
            "motivo": ("Observación / Error", 240),
        }
        for col, (txt, w) in heads.items():
            self.tree_prev.heading(col, text=txt)
            self.tree_prev.column(col, width=w, anchor="w" if col in ("nombre", "motivo") else "center")

        scr_y = ttk.Scrollbar(tframe, orient="vertical", command=self.tree_prev.yview)
        self.tree_prev.configure(yscrollcommand=scr_y.set)
        self.tree_prev.pack(side="left", fill="both", expand=True)
        scr_y.pack(side="right", fill="y")
        self.tree_prev.bind("<Double-1>", lambda e: self._on_doble_clic_prev())

        # Barra inferior de confirmación
        footer = tk.Frame(self.tab_preview, bg=BG_MID, padx=12, pady=8)
        footer.pack(fill="x", padx=8, pady=(0, 8))

        self.lbl_resumen_ejecucion = tk.Label(
            footer, text="Analiza un archivo para habilitar la importación.",
            bg=BG_MID, fg=FG_TEXT, font=("Segoe UI", 9, "bold")
        )
        self.lbl_resumen_ejecucion.pack(side="left")

        self._btn(
            footer, text="✖ Cancelar", bg_color="#475569", padx=12, pady=5,
            command=self.destroy
        ).pack(side="right", padx=(6, 0))

        self.btn_confirmar_imp = self._btn(
            footer, text="✅ Confirmar e Importar Válidos", bg_color=ACCENT3,
            padx=14, pady=5, font=("Segoe UI", 10, "bold"),
            command=self._ejecutar_importacion
        )
        self.btn_confirmar_imp.pack(side="right")

    # ════════════════════════════════════════════════════
    #  LÓGICA DE FLUJO DEL ASISTENTE
    # ════════════════════════════════════════════════════
    def _seleccionar_archivo(self):
        filepath = filedialog.askopenfilename(
            parent=self,
            title="Seleccionar archivo de inventario",
            filetypes=[
                ("Archivos soportados", "*.xlsx *.xls *.csv *.json *.xml"),
                ("Excel (*.xlsx, *.xls)", "*.xlsx *.xls"),
                ("CSV (*.csv)", "*.csv"),
                ("JSON (*.json)", "*.json"),
                ("XML (*.xml)", "*.xml"),
            ]
        )
        if not filepath:
            return
        self._cargar_archivo(filepath)

    def _on_cambiar_hoja(self, event=None):
        if not self.paquete_archivo:
            return
        hoja = self.combo_hoja.get()
        self._cargar_archivo(self.paquete_archivo["filepath"], sheet_name=hoja)

    def _cargar_archivo(self, filepath, sheet_name=None):
        ok, pkg, msg = importer.cargar_archivo_importacion(filepath, sheet_name=sheet_name)
        if not ok:
            messagebox.showerror("Error al cargar archivo", msg, parent=self)
            return

        self.paquete_archivo = pkg
        self.lbl_archivo.config(
            text=f"📄 {pkg['filename']}  ({pkg['formato']} • {len(pkg['rows'])} filas)",
            fg=WHITE
        )

        # Selector de hojas si es Excel
        sheets = pkg.get("sheets") or []
        if sheets:
            self.combo_hoja.config(state="readonly", values=sheets)
            self.combo_hoja.set(pkg.get("selected_sheet", sheets[0]))
        else:
            self.combo_hoja.set("")
            self.combo_hoja.config(state="disabled", values=[])

        # Alerta por posible importación repetida accidental
        prev = db.buscar_importacion_por_hash(pkg.get("hash", ""))
        if prev:
            self.lbl_alerta_repetido.config(
                text=(
                    f"⚠️ POSIBLE REIMPORTACIÓN ACCIDENTAL: Este mismo archivo ('{prev['archivo']}') "
                    f"ya fue importado el {prev['fecha']} por '{prev['usuario']}' "
                    f"({prev['importados']} nuevos, {prev['actualizados']} actualizados)."
                )
            )
            self.lbl_alerta_repetido.pack(fill="x", padx=10, pady=(2, 2), before=self.tabs)
        else:
            self.lbl_alerta_repetido.pack_forget()

        # Detectar columnas automáticamente y mostrar Paso 2
        self.mapeo_actual, self.no_reconocidas = importer.detectar_mapeo_columnas(pkg["headers"])
        self._poblar_mapeo_ui()
        self.tabs.select(self.tab_mapeo)

    def _generar_vista_previa(self):
        if not self.paquete_archivo:
            messagebox.showwarning("Archivo", "Selecciona un archivo primero.", parent=self)
            return

        mapeo, dup_cols = self._leer_mapeo_desde_ui()
        if dup_cols:
            messagebox.showwarning(
                "Columnas repetidas",
                f"Asignaste más de una columna al mismo campo:\n{', '.join(dup_cols)}\n\n"
                "Deja una sola columna por campo o marca las extra como '-- Ignorar columna --'.",
                parent=self
            )
            return

        campos_asignados = set(mapeo.values()) - {""}
        faltantes = [c for c in ("codigo", "nombre") if c not in campos_asignados]
        if faltantes:
            messagebox.showwarning(
                "Campos obligatorios",
                "Debes asociar al menos las columnas obligatorias:\n• Código *\n• Nombre *",
                parent=self
            )
            return

        self.mapeo_actual = mapeo
        headers = self.paquete_archivo["headers"]
        self.no_reconocidas = [headers[i] for i in range(len(headers)) if not mapeo.get(i)]

        self.productos_exacto, self.productos_lower = db.obtener_productos_para_importacion()
        self.ubicaciones_map = db.obtener_mapa_ubicaciones()

        self.filas_analizadas, self.contadores, self.ubicaciones_nuevas = importer.analizar_y_validar_filas(
            headers, self.paquete_archivo["rows"], mapeo,
            self.productos_exacto, self.productos_lower, self.ubicaciones_map
        )
        self.confirmar_crear_ubicaciones = False
        self._refrescar_vista_previa()
        self.tabs.select(self.tab_preview)

    def _recalcular_contadores_y_ubis(self):
        cnt = {"total": len(self.filas_analizadas), "nuevos": 0, "duplicados_bd": 0,
               "revision": 0, "duplicados_archivo": 0, "errores": 0}
        ubis_nuevas = {}
        for r in self.filas_analizadas:
            est = r["estado"]
            if est == "nuevo":
                cnt["nuevos"] += 1
            elif est == "duplicado_bd":
                cnt["duplicados_bd"] += 1
            elif est == "revision":
                cnt["revision"] += 1
            elif est == "duplicado_archivo":
                cnt["duplicados_archivo"] += 1
            else:
                cnt["errores"] += 1
            if r.get("ubicacion_estado") == "nueva" and r.get("ubicacion_nombre"):
                ubis_nuevas.setdefault(r["ubicacion_nombre"].lower(), r["ubicacion_nombre"])
        self.contadores = cnt
        self.ubicaciones_nuevas = list(ubis_nuevas.values())

    def _refrescar_vista_previa(self):
        self._recalcular_contadores_y_ubis()
        cnt = self.contadores

        etiquetas = {
            "todos": f"📊 Todos ({cnt['total']})",
            "nuevo": f"✅ Nuevos ({cnt['nuevos']})",
            "duplicado_bd": f"🟡 Duplicados BD ({cnt['duplicados_bd']})",
            "revision": f"🟠 Para Revisión ({cnt['revision']})",
            "errores": f"🔴 Errores / Repetidos ({cnt['errores'] + cnt['duplicados_archivo']})",
        }
        for clave, (btn, col) in self.btn_filtros_prev.items():
            btn.config(
                text=etiquetas[clave],
                bg=col if self.filtro_preview == clave else BG_CARD
            )

        if self.no_reconocidas:
            lista = ", ".join(self.no_reconocidas[:5])
            extra = "..." if len(self.no_reconocidas) > 5 else ""
            self.lbl_cols_ignoradas.config(
                text=f"Columnas ignoradas ({len(self.no_reconocidas)}): {lista}{extra}"
            )
        else:
            self.lbl_cols_ignoradas.config(text="Todas las columnas asociadas")

        # Barra de ubicaciones nuevas detectadas
        if self.ubicaciones_nuevas:
            muestra_u = ", ".join(self.ubicaciones_nuevas[:3])
            if len(self.ubicaciones_nuevas) > 3:
                muestra_u += f" (+{len(self.ubicaciones_nuevas) - 3} más)"
            estado_u = "✅ Creación confirmada" if self.confirmar_crear_ubicaciones else "⚠️ Sin confirmar"
            self.lbl_ubis_nuevas.config(
                text=f"📍 Ubicaciones nuevas ({len(self.ubicaciones_nuevas)}): {muestra_u}  —  {estado_u}"
            )
            self.btn_confirmar_ubis.config(
                text="✅ Ubicaciones confirmadas" if self.confirmar_crear_ubicaciones else "📍 Crear ubicaciones nuevas",
                bg=ACCENT3 if self.confirmar_crear_ubicaciones else ORANGE
            )
            self.bar_ubicaciones.pack(fill="x", padx=8, pady=(0, 4), before=self.act_bar_prev)
        else:
            self.bar_ubicaciones.pack_forget()

        for item in self.tree_prev.get_children():
            self.tree_prev.delete(item)

        a_importar = 0
        a_actualizar = 0
        omitidos = 0
        rechazados = 0

        for idx, r in enumerate(self.filas_analizadas):
            est = r["estado"]
            acc = r["accion"]
            if acc == "importar":
                a_importar += 1
            elif acc == "actualizar":
                a_actualizar += 1
            elif acc == "omitir":
                omitidos += 1
            else:
                rechazados += 1

            # Filtro activo
            if self.filtro_preview == "nuevo" and est != "nuevo":
                continue
            elif self.filtro_preview == "duplicado_bd" and est != "duplicado_bd":
                continue
            elif self.filtro_preview == "revision" and est != "revision":
                continue
            elif self.filtro_preview == "errores" and est not in ("error", "duplicado_archivo"):
                continue

            if est == "nuevo":
                badge = "✅ Nuevo"
            elif est == "duplicado_bd":
                badge = "✏️ Dup (Actualizar)" if acc == "actualizar" else "⏭️ Dup (Omitir)"
            elif est == "revision":
                badge = "🟠 Revisión"
            elif est == "duplicado_archivo":
                badge = "🔁 Dup. Archivo"
            else:
                badge = "🔴 Error"

            ubi_disp = r["ubicacion_nombre"] or "—"
            if r["ubicacion_estado"] == "nueva":
                ubi_disp = f"🆕 {ubi_disp}"

            self.tree_prev.insert("", "end", iid=str(idx), values=(
                r["fila"], badge, r["codigo"] or "—", r["nombre"] or "—",
                r["modelo"] or "—", r["cantidad"], ubi_disp,
                formatear_clp(r["precio_neto"]),
                formatear_porcentaje(r["porcentaje_ganancia"]),
                formatear_clp(r["precio_venta"]),
                r["motivo"]
            ))

        self.lbl_resumen_ejecucion.config(
            text=(
                f"Resumen al confirmar:  {a_importar} nuevos a insertar  |  "
                f"{a_actualizar} duplicados a actualizar  |  "
                f"{omitidos} omitidos/revisión  |  {rechazados} rechazados"
            )
        )

    def _cambiar_filtro_preview(self, clave):
        self.filtro_preview = clave
        self._refrescar_vista_previa()

    def _toggle_confirmar_ubicaciones(self):
        if not self.ubicaciones_nuevas:
            return
        if not self.confirmar_crear_ubicaciones:
            lista = "\n• ".join(self.ubicaciones_nuevas[:15])
            ok = messagebox.askyesno(
                "Confirmar nuevas ubicaciones",
                f"Se crearán las siguientes {len(self.ubicaciones_nuevas)} ubicaciones nuevas "
                f"en 'Ubicaciones de Repuestos' al importar:\n\n• {lista}\n\n"
                "¿Confirmas su creación? (Si prefieres cambiar la ubicación manualmente, pulsa 'No' y edita la fila.)",
                parent=self
            )
            if ok:
                self.confirmar_crear_ubicaciones = True
        else:
            self.confirmar_crear_ubicaciones = False
        self._refrescar_vista_previa()

    def _on_doble_clic_prev(self):
        sel = self.tree_prev.selection()
        if not sel:
            return
        idx = int(sel[0])
        reg = self.filas_analizadas[idx]
        if reg["estado"] == "duplicado_bd":
            self._revisar_duplicado_seleccionado()
        else:
            self._editar_fila_seleccionada()

    def _decidir_todos_duplicados(self, accion):
        dups = [r for r in self.filas_analizadas if r["estado"] == "duplicado_bd"]
        if not dups:
            messagebox.showinfo("Sin duplicados", "No hay productos duplicados en la base de datos.", parent=self)
            return

        if accion == "actualizar":
            ok = messagebox.askyesno(
                "Autorizar actualización de duplicados",
                f"Hay {len(dups)} productos cuyo código ya existe en tu inventario.\n\n"
                "Si autorizas, se sobrescribirán su nombre, marca, detalle, cantidad, "
                "ubicación y precios con los valores del archivo (sus fotos actuales se conservarán).\n\n"
                "¿Autorizas actualizar todos los duplicados?",
                parent=self
            )
            if not ok:
                return

        for r in dups:
            r["accion"] = accion
        self._refrescar_vista_previa()

    def _revisar_duplicado_seleccionado(self):
        sel = self.tree_prev.selection()
        if not sel:
            messagebox.showinfo("Selección", "Selecciona una fila duplicada para comparar.", parent=self)
            return
        idx = int(sel[0])
        reg = self.filas_analizadas[idx]
        if reg["estado"] != "duplicado_bd" or not reg.get("prod_existente"):
            messagebox.showinfo("No es duplicado", "La fila seleccionada no es un duplicado contra el inventario.", parent=self)
            return

        ex = reg["prod_existente"]
        modal = tk.Toplevel(self)
        modal.title(f"Comparar Duplicado - Código {reg['codigo']}")
        modal.geometry("680x420")
        modal.configure(bg=BG_DARK)
        modal.transient(self)
        modal.grab_set()

        tk.Label(
            modal, text=f"Producto existente encontrado para código: {reg['codigo']}",
            bg=BG_DARK, fg=YELLOW, font=("Segoe UI", 11, "bold")
        ).pack(anchor="w", padx=14, pady=(12, 8))

        grid = tk.Frame(modal, bg=BG_MID, padx=10, pady=10)
        grid.pack(fill="both", expand=True, padx=14, pady=(0, 10))
        grid.columnconfigure(1, weight=1)
        grid.columnconfigure(2, weight=1)

        for col_i, h in enumerate(["Campo", "Actual en Base de Datos", "Nuevo en Archivo"]):
            tk.Label(grid, text=h, bg=BG_CARD, fg=WHITE, font=("Segoe UI", 9, "bold"),
                     padx=6, pady=4).grid(row=0, column=col_i, sticky="ew", padx=2, pady=2)

        comparacion = [
            ("Nombre", ex["nombre"], reg["nombre"]),
            ("Marca", ex["modelo"] or "—", reg["modelo"] or "—"),
            ("Detalle", ex["detalle"] or "—", reg["detalle"] or "—"),
            ("Cantidad", str(ex["cantidad"]), str(reg["cantidad"])),
            ("Ubicación", ex["ubicacion_nombre"] or "—", reg["ubicacion_nombre"] or "—"),
            ("Precio Neto", formatear_clp(ex["precio_neto"], True), formatear_clp(reg["precio_neto"], True)),
            ("% Ganancia", f"{ex['porcentaje_ganancia']:.0f}%", f"{reg['porcentaje_ganancia']:.0f}%"),
            ("Precio Venta", formatear_clp(ex["precio_venta"], True), formatear_clp(reg["precio_venta"], True)),
        ]
        for row_i, (campo, v_bd, v_arch) in enumerate(comparacion, start=1):
            distinto = str(v_bd) != str(v_arch)
            fg_n = ORANGE if distinto else FG_TEXT
            tk.Label(grid, text=campo, bg=BG_MID, fg=FG_LABEL, font=("Segoe UI", 9, "bold"),
                     anchor="w", padx=6).grid(row=row_i, column=0, sticky="w", pady=2)
            tk.Label(grid, text=v_bd, bg=BG_MID, fg=FG_TEXT, font=("Segoe UI", 9),
                     anchor="w", padx=6).grid(row=row_i, column=1, sticky="w", pady=2)
            tk.Label(grid, text=v_arch, bg=BG_MID, fg=fg_n, font=("Segoe UI", 9, "bold" if distinto else "normal"),
                     anchor="w", padx=6).grid(row=row_i, column=2, sticky="w", pady=2)

        btns = tk.Frame(modal, bg=BG_DARK, pady=10)
        btns.pack(fill="x", padx=14)

        def _elegir(decision):
            reg["accion"] = decision
            modal.destroy()
            self._refrescar_vista_previa()

        self._btn(btns, text="⏭️ Omitir (Mantener BD)", bg_color="#475569",
                  command=lambda: _elegir("omitir")).pack(side="left", padx=(0, 8))
        self._btn(btns, text="✏️ Autorizar Actualizar", bg_color=ORANGE,
                  command=lambda: _elegir("actualizar")).pack(side="left")
        self._btn(btns, text="Cerrar", bg_color=HOVER,
                  command=modal.destroy).pack(side="right")

    def _editar_fila_seleccionada(self):
        sel = self.tree_prev.selection()
        if not sel:
            messagebox.showinfo("Selección", "Selecciona una fila de la vista previa para modificar.", parent=self)
            return
        idx = int(sel[0])
        reg = self.filas_analizadas[idx]

        modal = tk.Toplevel(self)
        modal.title(f"Modificar Registro - Fila {reg['fila']}")
        modal.geometry("470x500")
        modal.configure(bg=BG_DARK)
        modal.transient(self)
        modal.grab_set()

        tk.Label(modal, text=f"EDITAR FILA {reg['fila']} ({reg['motivo']})",
                 bg=BG_DARK, fg=YELLOW, font=("Segoe UI", 9, "bold"),
                 wraplength=430, justify="left").pack(anchor="w", padx=14, pady=(10, 8))

        if reg.get("precio_venta_archivo") is not None:
            tk.Label(
                modal,
                text=f"💡 Referencia del archivo: Precio Venta = {formatear_clp(reg['precio_venta_archivo'], True)}",
                bg="#1e3a5f", fg=WHITE, font=("Segoe UI", 9, "bold"), padx=8, pady=4
            ).pack(fill="x", padx=14, pady=(0, 6))

        form = tk.Frame(modal, bg=BG_MID, padx=12, pady=10)
        form.pack(fill="both", expand=True, padx=14, pady=(0, 8))

        entries = {}
        campos = [
            ("Código *", "codigo", reg["codigo"]),
            ("Nombre *", "nombre", reg["nombre"]),
            ("Marca", "modelo", reg["modelo"]),
            ("Detalle", "detalle", reg["detalle"]),
            ("Cantidad", "cantidad", str(reg["cantidad"])),
            ("Precio Neto (CLP)", "precio_neto", str(int(round(reg["precio_neto"])))),
            ("% Ganancia", "porcentaje_ganancia", str(reg["porcentaje_ganancia"])),
        ]
        for lbl, key, val in campos:
            row = tk.Frame(form, bg=BG_MID)
            row.pack(fill="x", pady=3)
            tk.Label(row, text=lbl, bg=BG_MID, fg=FG_LABEL, width=17, anchor="w",
                     font=("Segoe UI", 9, "bold")).pack(side="left")
            ent = tk.Entry(row, bg=BG_INPUT, fg=WHITE, insertbackground=WHITE,
                           font=("Segoe UI", 9), relief="flat", bd=3)
            ent.pack(side="left", fill="x", expand=True)
            ent.insert(0, val)
            entries[key] = ent

        # Ubicación con combo editable (elegir existente, dejar vacío o escribir una nueva)
        row_u = tk.Frame(form, bg=BG_MID)
        row_u.pack(fill="x", pady=4)
        tk.Label(row_u, text="Ubicación", bg=BG_MID, fg=FG_LABEL, width=17, anchor="w",
                 font=("Segoe UI", 9, "bold")).pack(side="left")
        ubis_disp = [""] + [info["nombre"] for info in self.ubicaciones_map.values()]
        cb_u = ttk.Combobox(row_u, values=ubis_disp, font=("Segoe UI", 9))
        cb_u.pack(side="left", fill="x", expand=True)
        cb_u.set(reg["ubicacion_nombre"] or "")

        def _guardar_edicion():
            ok_c, c_num = importer.limpiar_numero_estricto(entries["cantidad"].get())
            ok_n, n_num = importer.limpiar_numero_estricto(entries["precio_neto"].get())
            ok_p, p_num = importer.limpiar_numero_estricto(entries["porcentaje_ganancia"].get())
            if not ok_c or (c_num is not None and (c_num < 0 or not float(c_num).is_integer())):
                messagebox.showerror("Dato inválido", "La cantidad debe ser un entero >= 0.", parent=modal)
                return
            if not ok_n or (n_num is not None and n_num < 0):
                messagebox.showerror("Dato inválido", "El Precio Neto debe ser >= 0.", parent=modal)
                return
            if not ok_p or (p_num is not None and p_num < 0):
                messagebox.showerror("Dato inválido", "El % Ganancia debe ser >= 0.", parent=modal)
                return

            reg["codigo"] = entries["codigo"].get().strip()
            reg["nombre"] = entries["nombre"].get().strip()
            reg["modelo"] = entries["modelo"].get().strip()
            reg["detalle"] = entries["detalle"].get().strip()
            reg["cantidad"] = int(c_num) if c_num is not None else 0
            reg["precio_neto"] = float(n_num) if n_num is not None else 0.0
            reg["porcentaje_ganancia"] = float(p_num) if p_num is not None else 0.0
            reg["ubicacion_nombre"] = cb_u.get().strip()

            importer.reevaluar_fila_individual(
                reg, self.productos_exacto, self.productos_lower, self.ubicaciones_map
            )
            modal.destroy()
            self._refrescar_vista_previa()

        btns = tk.Frame(modal, bg=BG_DARK, pady=8)
        btns.pack(fill="x", padx=14)
        self._btn(btns, text="💾 Aplicar Cambios", bg_color=ACCENT3,
                  command=_guardar_edicion).pack(side="left")
        self._btn(btns, text="Cancelar", bg_color="#475569",
                  command=modal.destroy).pack(side="right")

    def _ejecutar_importacion(self):
        if not self.paquete_archivo or not self.filas_analizadas:
            messagebox.showwarning("Sin datos", "Primero genera la vista previa del archivo.", parent=self)
            return

        nuevos = [r for r in self.filas_analizadas if r["accion"] == "importar"]
        actualizar = [
            {
                **r,
                "prod_id": r["prod_existente"]["id"],
            }
            for r in self.filas_analizadas
            if r["accion"] == "actualizar" and r.get("prod_existente")
        ]
        omitidos = [r for r in self.filas_analizadas if r["accion"] == "omitir"]
        rechazados = [r for r in self.filas_analizadas if r["accion"] == "rechazar"]

        if not nuevos and not actualizar:
            messagebox.showwarning(
                "Nada por importar",
                "No hay registros nuevos ni duplicados autorizados para guardar.",
                parent=self
            )
            return

        # Verificar ubicaciones nuevas si aún no se confirmó su creación
        ubis_a_crear = []
        if self.ubicaciones_nuevas:
            # Revisar solo si algún registro que realmente se va a guardar usa una ubicación nueva
            ubis_en_lote = {
                r["ubicacion_nombre"].strip(): r["ubicacion_nombre"].strip()
                for r in (nuevos + actualizar)
                if r.get("ubicacion_estado") == "nueva" and r.get("ubicacion_nombre")
            }
            if ubis_en_lote:
                if not self.confirmar_crear_ubicaciones:
                    resp = messagebox.askyesnocancel(
                        "Ubicaciones nuevas sin confirmar",
                        f"Hay {len(ubis_en_lote)} ubicaciones nuevas en los productos a importar:\n"
                        f"• {', '.join(list(ubis_en_lote.values())[:10])}\n\n"
                        "• Sí = Crear estas ubicaciones nuevas e importar.\n"
                        "• No = Importar esos productos sin ubicación asignada.\n"
                        "• Cancelar = Volver a revisar en la vista previa.",
                        parent=self
                    )
                    if resp is None:
                        return
                    if resp is True:
                        ubis_a_crear = list(ubis_en_lote.values())
                    else:
                        for r in (nuevos + actualizar):
                            if r.get("ubicacion_estado") == "nueva":
                                r["ubicacion_nombre"] = ""
                                r["ubicacion_id"] = None
                else:
                    ubis_a_crear = list(ubis_en_lote.values())

        confirmar = messagebox.askyesno(
            "Confirmar Importación",
            f"Resumen final de importación:\n\n"
            f"• Nuevos productos a insertar: {len(nuevos)}\n"
            f"• Duplicados a actualizar: {len(actualizar)}\n"
            f"• Omitidos / en revisión: {len(omitidos)}\n"
            f"• Rechazados por error/duplicado interno: {len(rechazados)}\n"
            + (f"• Ubicaciones nuevas a crear: {len(ubis_a_crear)}\n" if ubis_a_crear else "")
            + "\n¿Deseas guardar los registros válidos en el inventario?",
            parent=self
        )
        if not confirmar:
            return

        ok, ins, act, msg = db.importar_productos_lote(nuevos, actualizar, ubis_a_crear)
        if not ok:
            messagebox.showerror("Error en importación", msg, parent=self)
            return

        detalle_lineas = [
            f"Fila {r['fila']} ({r['codigo'] or 'sin código'}): {r['motivo']}"
            for r in (rechazados + [x for x in omitidos if x["estado"] == "revision"])
        ]
        detalle_str = "\n".join(detalle_lineas[:150])
        if len(detalle_lineas) > 150:
            detalle_str += f"\n... (+{len(detalle_lineas) - 150} registros adicionales)"

        usuario = self.entry_usuario.get().strip() or getpass.getuser() or "local"
        db.registrar_historial_importacion(
            usuario=usuario,
            archivo=self.paquete_archivo["filename"],
            formato=self.paquete_archivo["formato"],
            hash_archivo=self.paquete_archivo.get("hash", ""),
            total_filas=len(self.filas_analizadas),
            importados=ins,
            actualizados=act,
            omitidos=len(omitidos),
            errores=len(rechazados),
            detalle_errores=detalle_str,
        )

        if callable(self.on_imported):
            self.on_imported()

        resumen_final = (
            f"Importación completada con éxito:\n\n"
            f"• Insertados: {ins}\n"
            f"• Actualizados: {act}\n"
            f"• Omitidos / Revisión: {len(omitidos)}\n"
            f"• Rechazados con error: {len(rechazados)}"
        )
        if rechazados:
            ver_rep = messagebox.askyesno(
                "Importación Exitosa (con observaciones)",
                resumen_final + "\n\n¿Deseas guardar el reporte de registros rechazados en un archivo .txt?",
                parent=self
            )
            if ver_rep:
                ruta_rep = filedialog.asksaveasfilename(
                    parent=self,
                    title="Guardar reporte de rechazados",
                    initialfile=f"Rechazados_{os.path.splitext(self.paquete_archivo['filename'])[0]}.txt",
                    defaultextension=".txt",
                    filetypes=[("Archivo de texto (*.txt)", "*.txt")]
                )
                if ruta_rep:
                    try:
                        with open(ruta_rep, "w", encoding="utf-8") as f:
                            f.write(f"Reporte de registros rechazados / en revisión\nArchivo: {self.paquete_archivo['filename']}\n\n")
                            f.write("\n".join(detalle_lineas))
                    except Exception as err:
                        messagebox.showerror("Error", f"No se pudo guardar el reporte: {err}", parent=self)
        else:
            messagebox.showinfo("Importación Exitosa", resumen_final, parent=self)

        self.destroy()


class ImportHistoryDialog(tk.Toplevel):
    """Muestra el historial de importaciones realizadas y sus errores registrados."""

    def __init__(self, parent, btn_cls=tk.Button):
        super().__init__(parent)
        self.btn_cls = btn_cls
        self.title("📜 Historial de Importaciones")
        self.geometry("940x560")
        self.minsize(780, 480)
        self.configure(bg=BG_DARK)
        self.transient(parent)
        self.grab_set()
        self._registros = []
        self._build_ui()
        self._cargar()

    def _build_ui(self):
        tk.Label(
            self, text="📜 HISTORIAL DE IMPORTACIONES DE INVENTARIO",
            bg=BG_DARK, fg=ACCENT2, font=("Segoe UI", 12, "bold")
        ).pack(anchor="w", padx=12, pady=(10, 6))

        tframe = tk.Frame(self, bg=BG_DARK)
        tframe.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        cols = ("id", "fecha", "usuario", "archivo", "formato",
                "total", "importados", "actualizados", "omitidos", "errores")
        self.tree = ttk.Treeview(tframe, columns=cols, show="headings", selectmode="browse")
        heads = {
            "id": ("ID", 40),
            "fecha": ("Fecha", 135),
            "usuario": ("Usuario", 95),
            "archivo": ("Archivo", 190),
            "formato": ("Formato", 110),
            "total": ("Total", 55),
            "importados": ("Nuevos", 60),
            "actualizados": ("Actualiz.", 65),
            "omitidos": ("Omitidos", 65),
            "errores": ("Errores", 60),
        }
        for col, (txt, w) in heads.items():
            self.tree.heading(col, text=txt)
            self.tree.column(col, width=w, anchor="w" if col == "archivo" else "center")

        scr = ttk.Scrollbar(tframe, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scr.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scr.pack(side="right", fill="y")
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

        tk.Label(
            self, text="Detalle de errores / observaciones del lote seleccionado:",
            bg=BG_DARK, fg=FG_LABEL, font=("Segoe UI", 9, "bold")
        ).pack(anchor="w", padx=12)

        self.txt_detalle = tk.Text(
            self, height=7, bg=BG_MID, fg=FG_TEXT, relief="flat",
            font=("Consolas", 9), state="disabled", padx=8, pady=6
        )
        self.txt_detalle.pack(fill="x", padx=12, pady=(4, 8))

        kwargs = {"text": "✖ Cerrar", "command": self.destroy}
        if self.btn_cls is tk.Button:
            btn = tk.Button(self, bg=ACCENT, fg=WHITE, **kwargs)
        else:
            btn = self.btn_cls(self, bg_color=ACCENT, pady=5, **kwargs)
        btn.pack(anchor="e", padx=12, pady=(0, 10))

    def _cargar(self):
        self._registros = db.obtener_historial_importaciones()
        for item in self.tree.get_children():
            self.tree.delete(item)
        for idx, r in enumerate(self._registros):
            self.tree.insert("", "end", iid=str(idx), values=(
                r["id"], r["fecha"], r["usuario"], r["archivo"], r["formato"],
                r["total_filas"], r["importados"], r["actualizados"],
                r["omitidos"], r["errores"]
            ))

    def _on_select(self, event=None):
        sel = self.tree.selection()
        if not sel:
            return
        reg = self._registros[int(sel[0])]
        texto = reg.get("detalle_errores") or "Sin errores ni observaciones registradas en esta importación."
        self.txt_detalle.config(state="normal")
        self.txt_detalle.delete("1.0", tk.END)
        self.txt_detalle.insert("1.0", texto)
        self.txt_detalle.config(state="disabled")
