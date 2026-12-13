"""
Sistema de Inventario Automotriz y Gestión de Clientes
Interfaz gráfica principal con Tkinter y Pillow.
"""
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog
import database as db
import import_ui
import pdf_export
from datetime import datetime
import sys
import os
import shutil
import uuid
from PIL import Image, ImageTk, ImageOps

# ── Carpetas y rutas ───────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
IMG_DIR = db.IMG_DIR
os.makedirs(IMG_DIR, exist_ok=True)


def resolver_ruta_recurso(nombre_archivo):
    """Busca un recurso (ej: icon.ico) junto al ejecutable, en _MEIPASS o en BASE_DIR."""
    candidatos = []
    if getattr(sys, "_MEIPASS", None):
        candidatos.append(os.path.join(sys._MEIPASS, nombre_archivo))
    if getattr(sys, "frozen", False):
        candidatos.append(os.path.join(os.path.dirname(os.path.abspath(sys.executable)), nombre_archivo))
    candidatos.append(os.path.join(BASE_DIR, nombre_archivo))
    for ruta in candidatos:
        if os.path.exists(ruta):
            return ruta
    return None


def _configurar_app_id_windows():
    """Asigna un AppUserModelID propio para que Windows no agrupe la ventana bajo el icono de Python."""
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "InventarioAutomotriz.Aplicacion.1"
            )
        except Exception:
            pass


_configurar_app_id_windows()

# ── Colores del tema ───────────────────────────────────
BG_DARK    = "#1a1a2e"
BG_MID     = "#16213e"
BG_CARD    = "#0f3460"
BG_INPUT   = "#1a1a3e"
FG_TEXT    = "#e0e0e0"
FG_LABEL   = "#a0b4d0"
ACCENT     = "#e94560"
ACCENT2    = "#0ea5e9"
ACCENT3    = "#22c55e"
HOVER      = "#533483"
BORDER     = "#2a2a4e"
WHITE      = "#ffffff"
YELLOW     = "#fbbf24"
ORANGE     = "#f97316"


def limpiar_numero(val, default=0.0):
    """Limpia cadenas monetarias (CLP como '$1.350 CLP', '1.250.000') o decimales y devuelve float."""
    if val is None:
        return default
    s = str(val).strip().upper().replace("CLP", "").replace("$", "").replace(" ", "")
    if not s:
        return default
    # Múltiples puntos (ej: 1.250.000) -> separador de miles CLP
    if s.count(".") > 1 and "," not in s:
        s = s.replace(".", "")
    elif "." in s and "," in s:
        # Si la coma va después del último punto (ej: 1.500,50), la coma es decimal
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif "." in s:
        partes = s.split(".")
        entera = partes[0].lstrip("-")
        # En CLP un punto seguido de exactamente 3 dígitos (ej: 1.350, 10.000) representa miles
        if len(partes) == 2 and len(partes[1]) == 3 and entera.isdigit() and partes[1].isdigit() and entera != "0":
            s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return default


def formatear_clp(valor, incluir_clp=False):
    """Formatea un monto en Pesos Chilenos (CLP): '$1.350' o '$1.350 CLP'."""
    return pdf_export.formatear_moneda(valor, incluir_clp=incluir_clp)


def resolver_ruta_imagen(img_val):
    """Devuelve la ruta absoluta de una imagen registrada, o None si no existe."""
    if not img_val:
        return None
    if os.path.isabs(img_val) and os.path.exists(img_val):
        return img_val
    ruta_en_dir = os.path.join(IMG_DIR, img_val)
    if os.path.exists(ruta_en_dir):
        return ruta_en_dir
    return None


def obtener_photo_image(ruta, max_w, max_h):
    """Carga una imagen y retorna un objeto ImageTk.PhotoImage redimensionado sin bloquear el archivo."""
    if not ruta or not os.path.exists(ruta):
        return None
    try:
        # Abrimos y copiamos en memoria para no dejar el archivo bloqueado en Windows
        with Image.open(ruta) as im:
            try:
                im = ImageOps.exif_transpose(im)
            except Exception:
                pass
            im_copy = im.copy()
        im_copy.thumbnail((max_w, max_h), Image.Resampling.LANCZOS)
        return ImageTk.PhotoImage(im_copy)
    except Exception as e:
        print(f"Error cargando imagen {ruta}: {e}")
        return None


class StyledButton(tk.Button):
    """Botón personalizado con hover."""
    def __init__(self, master, bg_color=ACCENT, hover_color=None, **kwargs):
        self.bg_color = bg_color
        self.hover_color = hover_color or self._lighten(bg_color)
        kwargs.setdefault("bg", bg_color)
        kwargs.setdefault("fg", WHITE)
        kwargs.setdefault("relief", "flat")
        kwargs.setdefault("cursor", "hand2")
        kwargs.setdefault("font", ("Segoe UI", 10, "bold"))
        kwargs.setdefault("padx", 14)
        kwargs.setdefault("pady", 5)
        kwargs.setdefault("activebackground", self.hover_color)
        kwargs.setdefault("activeforeground", WHITE)
        kwargs.setdefault("bd", 0)
        super().__init__(master, **kwargs)
        self.bind("<Enter>", lambda e: self.config(bg=self.hover_color))
        self.bind("<Leave>", lambda e: self.config(bg=self.bg_color))

    @staticmethod
    def _lighten(hex_color, factor=0.25):
        hex_color = hex_color.lstrip("#")
        r, g, b = int(hex_color[:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16)
        r = min(255, int(r + (255 - r) * factor))
        g = min(255, int(g + (255 - r) * factor))
        b = min(255, int(b + (255 - b) * factor))
        return f"#{r:02x}{g:02x}{b:02x}"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        db.init_db()

        self.title("🔧 Sistema de Inventario Automotriz")
        self.geometry("1280x780")
        self.minsize(1100, 650)
        self.configure(bg=BG_DARK)

        # Cierre limpio para matar cualquier proceso colgado
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        # Estados de formulario y filtros
        self.current_image_path = ""
        self.inv_selected_id = None
        self.cart_active_cliente = None
        self.cart_selected_prod_id = None
        self._ubicaciones = {}
        self.inv_filtro_stock = "todos"  # 'todos', 'sin_stock', 'poco_stock'

        # Icono de la ventana y barra de tareas (funciona en .py y .exe)
        self._app_icon_photo = None
        self._hicon_small = None
        self._hicon_big = None
        self._icon_path = resolver_ruta_recurso("icon.ico")
        if self._icon_path:
            try:
                self.iconbitmap(default=self._icon_path)
            except Exception:
                try:
                    self.iconbitmap(self._icon_path)
                except Exception:
                    pass
            try:
                with Image.open(self._icon_path) as im:
                    self._app_icon_photo = ImageTk.PhotoImage(im.convert("RGBA"))
                self.iconphoto(True, self._app_icon_photo)
            except Exception:
                pass
            self._aplicar_icono_barra_tareas()
            self.after(100, self._aplicar_icono_barra_tareas)

        self._setup_styles()
        self._build_ui()
        self._actualizar_alerta_stock()

    def _aplicar_icono_barra_tareas(self):
        """Fuerza el icono en la barra de tareas de Windows mediante WM_SETICON."""
        if sys.platform != "win32" or not self._icon_path:
            return
        try:
            import ctypes
            user32 = ctypes.windll.user32
            self.update_idletasks()
            hwnd = user32.GetParent(self.winfo_id()) or self.winfo_id()
            IMAGE_ICON = 1
            LR_LOADFROMFILE = 0x0010
            WM_SETICON = 0x0080
            ICON_SMALL = 0
            ICON_BIG = 1

            h_small = user32.LoadImageW(0, self._icon_path, IMAGE_ICON, 32, 32, LR_LOADFROMFILE)
            h_big = user32.LoadImageW(0, self._icon_path, IMAGE_ICON, 256, 256, LR_LOADFROMFILE)
            if not h_big:
                h_big = user32.LoadImageW(0, self._icon_path, IMAGE_ICON, 48, 48, LR_LOADFROMFILE)
            if h_small:
                self._hicon_small = h_small
                user32.SendMessageW(hwnd, WM_SETICON, ICON_SMALL, h_small)
            if h_big:
                self._hicon_big = h_big
                user32.SendMessageW(hwnd, WM_SETICON, ICON_BIG, h_big)
        except Exception:
            pass

    def _on_close(self):
        """Cierra la ventana y termina el proceso Python por completo."""
        try:
            self.destroy()
        except Exception:
            pass
        os._exit(0)

    # ── Estilos ttk ─────────────────────────────────────
    def _setup_styles(self):
        self.style = ttk.Style()
        self.style.theme_use("clam")

        self.style.configure("TNotebook", background=BG_DARK, borderwidth=0)
        self.style.configure("TNotebook.Tab",
                             background=BG_MID, foreground=FG_TEXT,
                             padding=[16, 8], font=("Segoe UI", 11, "bold"))
        self.style.map("TNotebook.Tab",
                       background=[("selected", ACCENT)],
                       foreground=[("selected", WHITE)])

        self.style.configure("Treeview",
                             background=BG_MID, foreground=FG_TEXT,
                             fieldbackground=BG_MID,
                             rowheight=28, font=("Segoe UI", 10))
        self.style.configure("Treeview.Heading",
                             background=BG_CARD, foreground=WHITE,
                             font=("Segoe UI", 10, "bold"))
        self.style.map("Treeview",
                       background=[("selected", ACCENT)],
                       foreground=[("selected", WHITE)])

        self.style.configure("TFrame", background=BG_DARK)
        self.style.configure("Card.TFrame", background=BG_CARD)
        self.style.configure("TLabel", background=BG_DARK, foreground=FG_TEXT,
                             font=("Segoe UI", 10))
        self.style.configure("Header.TLabel", font=("Segoe UI", 14, "bold"),
                             foreground=ACCENT, background=BG_DARK)
        self.style.configure("TEntry", fieldbackground=BG_INPUT, foreground=FG_TEXT)
        self.style.configure("TCombobox", fieldbackground=BG_INPUT, foreground=FG_TEXT)
        self.style.configure("TLabelframe", background=BG_DARK, foreground=ACCENT)
        self.style.configure("TLabelframe.Label", background=BG_DARK,
                             foreground=ACCENT, font=("Segoe UI", 11, "bold"))

    # ── Construcción de la UI ──────────────────────────
    def _build_ui(self):
        # Header
        header = tk.Frame(self, bg=BG_CARD, height=56)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(header, text="🔧  SISTEMA DE INVENTARIO AUTOMOTRIZ",
                 bg=BG_CARD, fg=WHITE,
                 font=("Segoe UI", 16, "bold")).pack(side="left", padx=20)

        tk.Label(header, text="Gestión de Repuestos, Stock y Clientes",
                 bg=BG_CARD, fg=FG_LABEL,
                 font=("Segoe UI", 10)).pack(side="left", padx=5)

        # Botón / Badge de alerta interactivo en el encabezado
        self.btn_alerta_stock = tk.Button(
            header, text="⚠️ Verificando stock...",
            bg=BG_CARD, fg=WHITE, relief="flat", cursor="hand2",
            font=("Segoe UI", 10, "bold"), padx=14, pady=4,
            command=self._ir_a_tab_reposicion
        )
        self.btn_alerta_stock.pack(side="right", padx=16)

        # Notebook (pestañas)
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=8, pady=(4, 8))

        self.tab_inventario = ttk.Frame(self.notebook)
        self.tab_reposicion = ttk.Frame(self.notebook)
        self.tab_clientes = ttk.Frame(self.notebook)
        self.tab_carrito = ttk.Frame(self.notebook)
        self.tab_config = ttk.Frame(self.notebook)

        self.notebook.add(self.tab_inventario, text="  📦 Inventario  ")
        self.notebook.add(self.tab_reposicion, text="  🚨 Reposición de Stock  ")
        self.notebook.add(self.tab_clientes, text="  👤 Clientes  ")
        self.notebook.add(self.tab_carrito, text="  📋 Lista del cliente  ")
        self.notebook.add(self.tab_config, text="  ⚙️ Ubicaciones y Respaldos  ")

        self._build_inventario()
        self._build_reposicion()
        self._build_clientes()
        self._build_carrito()
        self._build_config()

        # Al cambiar de pestaña, refrescar datos automáticamente
        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)

    def _ir_a_tab_reposicion(self):
        """Lleva directamente a la pestaña de reposición de stock al hacer clic en la alerta."""
        self.notebook.select(self.tab_reposicion)
        self._cargar_tabla_reposicion()

    def _on_tab_changed(self, event=None):
        try:
            selected_text = self.notebook.tab(self.notebook.select(), "text").strip()
            self._actualizar_alerta_stock()

            if "Reposición" in selected_text:
                self._cargar_tabla_reposicion()
            elif "Lista del cliente" in selected_text:
                self._cargar_clientes_carrito()
                self._cargar_carrito()
            elif "Inventario" in selected_text:
                self._cargar_combos_inventario()
                self._cargar_productos()
            elif "Clientes" in selected_text:
                self._cargar_clientes()
            elif "Ubicaciones" in selected_text:
                self._cargar_listas_config()
        except Exception:
            pass

    def _actualizar_alerta_stock(self):
        """Consulta el estado del inventario y actualiza el botón de alerta y la pestaña."""
        try:
            resumen = db.obtener_resumen_stock(umbral_bajo=5)
            sin_stock = resumen["sin_stock"]
            bajo_stock = resumen["bajo_stock"]

            if sin_stock > 0:
                self.btn_alerta_stock.config(
                    text=f"🚨 ALERTA: {sin_stock} SIN STOCK | {bajo_stock} POCO STOCK",
                    bg=ACCENT, fg=WHITE, activebackground="#c5304a", activeforeground=WHITE
                )
            elif bajo_stock > 0:
                self.btn_alerta_stock.config(
                    text=f"🟡 AVISO: {bajo_stock} repuestos con poco stock (≤ 5)",
                    bg=YELLOW, fg="#1a1a2e", activebackground="#eab308", activeforeground="#1a1a2e"
                )
            else:
                self.btn_alerta_stock.config(
                    text="✅ Stock al día (Sin alertas)",
                    bg=BG_CARD, fg=ACCENT3, activebackground=BG_MID, activeforeground=ACCENT3
                )

            # Actualizar título de la pestaña con contador
            total_req = sin_stock + bajo_stock
            if total_req > 0:
                self.notebook.tab(self.tab_reposicion, text=f"  🚨 Reposición ({total_req})  ")
            else:
                self.notebook.tab(self.tab_reposicion, text="  🚨 Reposición de Stock  ")
        except Exception as e:
            print(f"Error actualizando alertas de stock: {e}")

    # ════════════════════════════════════════════════════
    #  TAB 1 : INVENTARIO
    # ════════════════════════════════════════════════════
    def _build_inventario(self):
        parent = self.tab_inventario

        # ── Panel izquierdo: Formulario ──
        left = tk.Frame(parent, bg=BG_DARK, width=390)
        left.pack(side="left", fill="y", padx=(8, 4), pady=6)
        left.pack_propagate(False)

        tk.Label(left, text="REGISTRO DE PRODUCTO", bg=BG_DARK, fg=ACCENT,
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(2, 6))

        # ── Sección Foto del Producto ──
        photo_container = tk.Frame(left, bg=BG_MID, bd=1, relief="ridge", padx=6, pady=6)
        photo_container.pack(fill="x", padx=4, pady=(0, 6))

        # Cuadro de preview de foto
        self.photo_preview_box = tk.Frame(photo_container, bg=BG_INPUT, width=95, height=95)
        self.photo_preview_box.pack(side="left", padx=(0, 10))
        self.photo_preview_box.pack_propagate(False)

        self.lbl_foto_preview = tk.Label(
            self.photo_preview_box, text="📷\nSin Foto",
            bg=BG_INPUT, fg=FG_LABEL, font=("Segoe UI", 9)
        )
        self.lbl_foto_preview.pack(fill="both", expand=True)

        # Botones de foto
        photo_btn_frame = tk.Frame(photo_container, bg=BG_MID)
        photo_btn_frame.pack(side="left", fill="both", expand=True)

        tk.Label(photo_btn_frame, text="Foto del repuesto:", bg=BG_MID, fg=FG_TEXT,
                 font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))

        StyledButton(photo_btn_frame, text="📷 Cargar Foto", bg_color=ACCENT2,
                     command=self._seleccionar_foto, padx=8, pady=3,
                     font=("Segoe UI", 9, "bold")).pack(fill="x", pady=2)

        StyledButton(photo_btn_frame, text="❌ Quitar Foto", bg_color=HOVER,
                     command=self._quitar_foto, padx=8, pady=3,
                     font=("Segoe UI", 9)).pack(fill="x", pady=2)

        self.lbl_foto_status = tk.Label(photo_btn_frame, text="Sin foto", bg=BG_MID,
                                        fg=FG_LABEL, font=("Segoe UI", 8))
        self.lbl_foto_status.pack(anchor="w", pady=(2, 0))

        # ── Campos del formulario ──
        self.inv_entries = {}

        # Código
        tk.Label(left, text="Código *", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 9)).pack(anchor="w", padx=4)
        entry_cod = tk.Entry(left, bg=BG_INPUT, fg=FG_TEXT, insertbackground=FG_TEXT,
                             font=("Segoe UI", 10), relief="flat", bd=3)
        entry_cod.pack(fill="x", padx=4, pady=(0, 4))
        self.inv_entries["codigo"] = entry_cod

        # Nombre
        tk.Label(left, text="Nombre *", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 9)).pack(anchor="w", padx=4)
        entry_nom = tk.Entry(left, bg=BG_INPUT, fg=FG_TEXT, insertbackground=FG_TEXT,
                             font=("Segoe UI", 10), relief="flat", bd=3)
        entry_nom.pack(fill="x", padx=4, pady=(0, 4))
        self.inv_entries["nombre"] = entry_nom

        # Detalle
        tk.Label(left, text="Detalle", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 9)).pack(anchor="w", padx=4)
        entry_det = tk.Entry(left, bg=BG_INPUT, fg=FG_TEXT, insertbackground=FG_TEXT,
                             font=("Segoe UI", 10), relief="flat", bd=3)
        entry_det.pack(fill="x", padx=4, pady=(0, 4))
        self.inv_entries["detalle"] = entry_det

        # Fila Marca y Cantidad juntas
        grid_row1 = tk.Frame(left, bg=BG_DARK)
        grid_row1.pack(fill="x", padx=4, pady=(0, 4))

        f_marca = tk.Frame(grid_row1, bg=BG_DARK)
        f_marca.pack(side="left", fill="x", expand=True, padx=(0, 4))
        tk.Label(f_marca, text="Marca", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 9)).pack(anchor="w")
        entry_mod = tk.Entry(f_marca, bg=BG_INPUT, fg=FG_TEXT, insertbackground=FG_TEXT,
                             font=("Segoe UI", 10), relief="flat", bd=3)
        entry_mod.pack(fill="x")
        self.inv_entries["modelo"] = entry_mod

        f_cant = tk.Frame(grid_row1, bg=BG_DARK)
        f_cant.pack(side="left", fill="x", expand=True, padx=(4, 0))
        tk.Label(f_cant, text="Cantidad", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 9)).pack(anchor="w")
        entry_cant = tk.Entry(f_cant, bg=BG_INPUT, fg=FG_TEXT, insertbackground=FG_TEXT,
                              font=("Segoe UI", 10), relief="flat", bd=3)
        entry_cant.pack(fill="x")
        self.inv_entries["cantidad"] = entry_cant

        # Fila Precio Neto y % Ganancia juntos
        grid_row2 = tk.Frame(left, bg=BG_DARK)
        grid_row2.pack(fill="x", padx=4, pady=(0, 4))

        f_neto = tk.Frame(grid_row2, bg=BG_DARK)
        f_neto.pack(side="left", fill="x", expand=True, padx=(0, 4))
        tk.Label(f_neto, text="Precio Neto ($ CLP)", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 9)).pack(anchor="w")
        entry_neto = tk.Entry(f_neto, bg=BG_INPUT, fg=FG_TEXT, insertbackground=FG_TEXT,
                              font=("Segoe UI", 10), relief="flat", bd=3)
        entry_neto.pack(fill="x")
        self.inv_entries["precio_neto"] = entry_neto

        f_pct = tk.Frame(grid_row2, bg=BG_DARK)
        f_pct.pack(side="left", fill="x", expand=True, padx=(4, 0))
        tk.Label(f_pct, text="% Ganancia", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 9)).pack(anchor="w")
        entry_pct = tk.Entry(f_pct, bg=BG_INPUT, fg=FG_TEXT, insertbackground=FG_TEXT,
                             font=("Segoe UI", 10), relief="flat", bd=3)
        entry_pct.pack(fill="x")
        self.inv_entries["porcentaje"] = entry_pct

        # Bind cálculo automático
        self.inv_entries["precio_neto"].bind("<KeyRelease>", self._calc_precio)
        self.inv_entries["porcentaje"].bind("<KeyRelease>", self._calc_precio)

        # Ubicación (combo)
        tk.Label(left, text="Ubicación Repuesto", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 9)).pack(anchor="w", padx=4)
        self.inv_ubi_combo = ttk.Combobox(left, state="readonly", font=("Segoe UI", 10))
        self.inv_ubi_combo.pack(fill="x", padx=4, pady=(0, 4))

        # Resultado cálculo precio
        calc_frame = tk.Frame(left, bg=BG_MID, bd=1, relief="ridge", padx=8, pady=4)
        calc_frame.pack(fill="x", padx=4, pady=(2, 6))

        self.lbl_ganancia = tk.Label(calc_frame, text="Ganancia: $0 CLP", bg=BG_MID,
                                     fg=ACCENT3, font=("Segoe UI", 9, "bold"))
        self.lbl_ganancia.pack(anchor="w")

        self.lbl_venta = tk.Label(calc_frame, text="Precio Venta: $0 CLP", bg=BG_MID,
                                   fg=YELLOW, font=("Segoe UI", 11, "bold"))
        self.lbl_venta.pack(anchor="w")

        # Botones de Acción (2x2 uniforme)
        self._crear_botones_crud(
            left,
            on_guardar=self._guardar_producto,
            on_actualizar=self._actualizar_producto,
            on_eliminar=self._eliminar_producto,
            on_limpiar=self._limpiar_inv_form,
        )

        # Botón para ver la ficha completa
        StyledButton(left, text="👁️ Ver Ficha de Detalle", bg_color=BG_CARD,
                     hover_color=ACCENT2, command=self._ver_ficha_producto,
                     pady=6).pack(fill="x", padx=4, pady=(2, 0))

        # ── Panel derecho: Tabla y Buscador ──
        right = tk.Frame(parent, bg=BG_DARK)
        right.pack(side="left", fill="both", expand=True, padx=(4, 8), pady=6)

        # Barra superior derecha: Buscador y filtros rápidos
        search_frame = tk.Frame(right, bg=BG_DARK)
        search_frame.pack(fill="x", pady=(0, 4))

        tk.Label(search_frame, text="🔍 Buscar:", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 10)).pack(side="left")
        self.inv_search = tk.Entry(search_frame, bg=BG_INPUT, fg=FG_TEXT,
                                    insertbackground=FG_TEXT,
                                    font=("Segoe UI", 10), relief="flat", bd=4, width=22)
        self.inv_search.pack(side="left", padx=6)
        self.inv_search.bind("<KeyRelease>", lambda e: self._cargar_productos())

        # Botones de filtro rápido de stock
        self.btn_f_todos = StyledButton(
            search_frame, text="📋 Todos", bg_color=ACCENT2, padx=8, pady=2,
            font=("Segoe UI", 9, "bold"),
            command=lambda: self._set_filtro_inventario("todos")
        )
        self.btn_f_todos.pack(side="left", padx=2)

        self.btn_f_sin_stock = StyledButton(
            search_frame, text="🔴 Sin Stock", bg_color=BG_CARD, hover_color=ACCENT,
            padx=8, pady=2, font=("Segoe UI", 9, "bold"),
            command=lambda: self._set_filtro_inventario("sin_stock")
        )
        self.btn_f_sin_stock.pack(side="left", padx=2)

        self.btn_f_poco_stock = StyledButton(
            search_frame, text="🟡 Poco Stock (≤5)", bg_color=BG_CARD, hover_color=ORANGE,
            padx=8, pady=2, font=("Segoe UI", 9, "bold"),
            command=lambda: self._set_filtro_inventario("poco_stock")
        )
        self.btn_f_poco_stock.pack(side="left", padx=2)

        StyledButton(search_frame, text="👁️ Ver Detalle", bg_color=ACCENT3,
                     padx=10, pady=2, font=("Segoe UI", 9, "bold"),
                     command=self._ver_ficha_producto).pack(side="right")

        # Segunda barra: Indicadores de stock + Importación masiva e historial
        tools_row = tk.Frame(right, bg=BG_DARK)
        tools_row.pack(fill="x", pady=(0, 4))

        tk.Label(
            tools_row,
            text="💡 Stock: 🔴 0 (Agotado) | 🟡 1-5 (Poco) | 🟢 >5 (Normal). Doble clic para ver ficha.",
            bg=BG_DARK, fg=FG_LABEL, font=("Segoe UI", 8, "italic")
        ).pack(side="left")

        StyledButton(
            tools_row, text="📜 Historial", bg_color=HOVER,
            padx=9, pady=2, font=("Segoe UI", 9, "bold"),
            command=self._abrir_historial_importaciones
        ).pack(side="right", padx=(4, 0))

        StyledButton(
            tools_row, text="📥 Importar Archivo", bg_color="#0284c7",
            padx=10, pady=2, font=("Segoe UI", 9, "bold"),
            command=self._abrir_asistente_importacion
        ).pack(side="right")

        # Treeview
        columns = ("id", "foto", "codigo", "nombre", "modelo", "cantidad",
                   "ubicacion", "neto", "ganancia_pct", "ganancia", "venta")
        self.tree_inv = ttk.Treeview(right, columns=columns, show="headings",
                                      selectmode="browse")
        headings = {
            "id": ("ID", 40),
            "foto": ("📷", 35),
            "codigo": ("Código", 80),
            "nombre": ("Nombre", 160),
            "modelo": ("Marca", 95),
            "cantidad": ("Stock Actual", 100),
            "ubicacion": ("Ubicación", 100),
            "neto": ("Neto (CLP)", 85),
            "ganancia_pct": ("% Gan.", 55),
            "ganancia": ("Ganancia (CLP)", 90),
            "venta": ("Venta (CLP)", 90),
        }
        for col, (heading, width) in headings.items():
            self.tree_inv.heading(col, text=heading)
            self.tree_inv.column(col, width=width, anchor="center")

        scrollbar = ttk.Scrollbar(right, orient="vertical", command=self.tree_inv.yview)
        self.tree_inv.configure(yscrollcommand=scrollbar.set)
        self.tree_inv.pack(fill="both", expand=True, side="left")
        scrollbar.pack(fill="y", side="right")

        # Clic simple: Carga los detalles y foto en el panel izquierdo
        self.tree_inv.bind("<<TreeviewSelect>>", self._on_select_producto)
        # Doble clic: Abre ventana modal con foto grande y detalles completos
        self.tree_inv.bind("<Double-1>", lambda e: self._ver_ficha_producto())

        self._cargar_combos_inventario()
        self._cargar_productos()

    def _crear_botones_crud(self, parent, on_guardar, on_actualizar, on_eliminar, on_limpiar):
        """Organiza los 4 botones CRUD en una cuadrícula 2x2 uniforme para que no se recorten."""
        grid = tk.Frame(parent, bg=BG_DARK)
        grid.pack(fill="x", padx=4, pady=(4, 4))
        grid.columnconfigure(0, weight=1, uniform="crud")
        grid.columnconfigure(1, weight=1, uniform="crud")

        botones = [
            ("💾 Guardar", ACCENT3, on_guardar, 0, 0),
            ("✏️ Actualizar", ACCENT2, on_actualizar, 0, 1),
            ("🗑️ Eliminar", ACCENT, on_eliminar, 1, 0),
            ("🧹 Limpiar", HOVER, on_limpiar, 1, 1),
        ]
        for texto, color, cmd, fila, col in botones:
            StyledButton(
                grid, text=texto, bg_color=color, command=cmd, padx=8, pady=5
            ).grid(row=fila, column=col, sticky="ew", padx=3, pady=3)
        return grid

    def _abrir_asistente_importacion(self):
        """Abre el asistente modal para importar inventario multiformato."""
        import_ui.ImportWizardDialog(
            self,
            btn_cls=StyledButton,
            on_imported=self._on_importacion_completada,
        )

    def _abrir_historial_importaciones(self):
        """Abre el visor del historial de importaciones realizadas."""
        import_ui.ImportHistoryDialog(self, btn_cls=StyledButton)

    def _on_importacion_completada(self):
        """Refresca inventario, ubicaciones, alertas y reposición tras importar un lote."""
        self._cargar_combos_inventario()
        self._cargar_productos()
        self._cargar_tabla_reposicion()
        self._cargar_listas_config()
        self._actualizar_alerta_stock()

    def _set_filtro_inventario(self, filtro):
        self.inv_filtro_stock = filtro
        # Actualizar colores de los botones
        self.btn_f_todos.config(bg=ACCENT2 if filtro == "todos" else BG_CARD)
        self.btn_f_sin_stock.config(bg=ACCENT if filtro == "sin_stock" else BG_CARD)
        self.btn_f_poco_stock.config(bg=ORANGE if filtro == "poco_stock" else BG_CARD)
        self._cargar_productos()

    def _calc_precio(self, event=None):
        try:
            neto = limpiar_numero(self.inv_entries["precio_neto"].get(), 0.0)
            pct = limpiar_numero(self.inv_entries["porcentaje"].get(), 0.0)
            ganancia = neto * (pct / 100)
            venta = neto + ganancia
            self.lbl_ganancia.config(text=f"Ganancia: {formatear_clp(ganancia, True)}")
            self.lbl_venta.config(text=f"Precio Venta: {formatear_clp(venta, True)}")
        except Exception:
            self.lbl_ganancia.config(text="Ganancia: $0 CLP")
            self.lbl_venta.config(text="Precio Venta: $0 CLP")

    def _cargar_combos_inventario(self):
        ubis = db.obtener_ubicaciones()
        self._ubicaciones = {u["nombre"]: u["id"] for u in ubis}
        self.inv_ubi_combo["values"] = list(self._ubicaciones.keys())

    def _seleccionar_foto(self):
        archivo = filedialog.askopenfilename(
            parent=self,
            title="Seleccionar foto del producto",
            filetypes=[
                ("Imágenes", "*.jpg *.jpeg *.png *.bmp *.webp *.gif"),
                ("Todos los archivos", "*.*")
            ]
        )
        if not archivo:
            return
        self.current_image_path = archivo
        photo = obtener_photo_image(archivo, 90, 90)
        if photo:
            self.lbl_foto_preview.config(image=photo, text="")
            self.lbl_foto_preview.image = photo
            nombre_corto = os.path.basename(archivo)
            if len(nombre_corto) > 16:
                nombre_corto = nombre_corto[:13] + "..."
            self.lbl_foto_status.config(text=f"✅ {nombre_corto}", fg=ACCENT3)
        else:
            messagebox.showerror("Error", "No se pudo leer la imagen seleccionada.", parent=self)

    def _quitar_foto(self):
        self.current_image_path = ""
        self.lbl_foto_preview.config(image="", text="📷\nSin Foto")
        self.lbl_foto_preview.image = None
        self.lbl_foto_status.config(text="Sin foto", fg=FG_LABEL)

    def _cargar_productos(self):
        for item in self.tree_inv.get_children():
            self.tree_inv.delete(item)
        busqueda = self.inv_search.get().strip()
        productos = db.obtener_productos(busqueda)

        # Aplicar filtro de stock si corresponde
        if self.inv_filtro_stock == "sin_stock":
            productos = [p for p in productos if p["cantidad"] <= 0]
        elif self.inv_filtro_stock == "poco_stock":
            productos = [p for p in productos if p["cantidad"] <= 5]

        for p in productos:
            tiene_foto = "🖼️" if (p["imagen"] and resolver_ruta_imagen(p["imagen"])) else "—"
            cant = p["cantidad"]
            if cant <= 0:
                cant_str = "🔴 0 (Agotado)"
            elif cant <= 5:
                cant_str = f"🟡 {cant} (Poco)"
            else:
                cant_str = f"🟢 {cant}"

            self.tree_inv.insert("", "end", values=(
                p["id"], tiene_foto, p["codigo"], p["nombre"], p["modelo"],
                cant_str,
                p["ubicacion_nombre"] or "-",
                formatear_clp(p['precio_neto']), import_ui.formatear_porcentaje(p['porcentaje_ganancia']),
                formatear_clp(p['ganancia']), formatear_clp(p['precio_venta'])
            ))

        self._actualizar_alerta_stock()

    def _on_select_producto(self, event=None):
        sel = self.tree_inv.selection()
        if not sel:
            return
        try:
            values = self.tree_inv.item(sel[0], "values")
            prod_id = int(values[0])
        except (ValueError, IndexError):
            return

        prod = db.obtener_producto_por_id(prod_id)
        if not prod:
            return

        self.inv_selected_id = prod["id"]
        mapping = {
            "codigo": prod["codigo"],
            "nombre": prod["nombre"],
            "detalle": prod["detalle"],
            "modelo": prod["modelo"],
            "cantidad": str(prod["cantidad"]),
            "precio_neto": str(int(round(prod["precio_neto"]))) if float(prod["precio_neto"]).is_integer() else str(prod["precio_neto"]),
            "porcentaje": str(prod["porcentaje_ganancia"]),
        }
        for key, val in mapping.items():
            self.inv_entries[key].delete(0, tk.END)
            self.inv_entries[key].insert(0, val or "")

        # Seleccionar ubicación
        if prod["ubicacion_nombre"]:
            self.inv_ubi_combo.set(prod["ubicacion_nombre"])
        else:
            self.inv_ubi_combo.set("")

        # Cargar y mostrar la imagen registrada
        self.current_image_path = prod["imagen"] or ""
        ruta_img = resolver_ruta_imagen(self.current_image_path)
        if ruta_img:
            photo = obtener_photo_image(ruta_img, 90, 90)
            if photo:
                self.lbl_foto_preview.config(image=photo, text="")
                self.lbl_foto_preview.image = photo
                self.lbl_foto_status.config(text="✅ Foto registrada", fg=ACCENT3)
            else:
                self.lbl_foto_preview.config(image="", text="📷\nSin Foto")
                self.lbl_foto_preview.image = None
                self.lbl_foto_status.config(text="Archivo no legible", fg=ACCENT)
        else:
            self.lbl_foto_preview.config(image="", text="📷\nSin Foto")
            self.lbl_foto_preview.image = None
            self.lbl_foto_status.config(text="Sin foto", fg=FG_LABEL)

        self._calc_precio()

    def _ver_ficha_producto(self, prod_id_directo=None):
        """Abre una ventana con la foto en tamaño grande y todos los detalles registrados."""
        prod = None
        if prod_id_directo:
            prod = db.obtener_producto_por_id(prod_id_directo)

        if not prod:
            sel = self.tree_inv.selection()
            if sel:
                try:
                    values = self.tree_inv.item(sel[0], "values")
                    prod = db.obtener_producto_por_id(int(values[0]))
                except (ValueError, IndexError):
                    pass

        if not prod and hasattr(self, "tree_reposicion"):
            sel_rep = self.tree_reposicion.selection()
            if sel_rep:
                try:
                    values = self.tree_reposicion.item(sel_rep[0], "values")
                    prod = db.obtener_producto_por_id(int(values[0]))
                except (ValueError, IndexError):
                    pass

        if not prod and self.inv_selected_id:
            prod = db.obtener_producto_por_id(self.inv_selected_id)

        if not prod:
            # Buscar por el código escrito
            cod = self.inv_entries["codigo"].get().strip()
            if cod:
                prod = db.obtener_producto_por_codigo(cod)

        if not prod:
            messagebox.showinfo(
                "Ficha de Detalle",
                "Por favor selecciona un producto de la tabla para ver su ficha y foto.",
                parent=self
            )
            return

        # Crear ventana modal centrada
        modal = tk.Toplevel(self)
        modal.title(f"📋 Ficha de Producto: {prod['nombre']}")
        modal.geometry("680x530")
        modal.minsize(620, 480)
        modal.configure(bg=BG_DARK)
        modal.transient(self)
        modal.grab_set()

        # Encabezado
        header = tk.Frame(modal, bg=BG_CARD, height=50)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(
            header, text=f"📦 {prod['nombre']}",
            bg=BG_CARD, fg=WHITE, font=("Segoe UI", 14, "bold")
        ).pack(side="left", padx=16)
        tk.Label(
            header, text=f"Código: {prod['codigo']}",
            bg=BG_CARD, fg=YELLOW, font=("Segoe UI", 11, "bold")
        ).pack(side="right", padx=16)

        # Contenido principal: 2 columnas
        content = tk.Frame(modal, bg=BG_DARK)
        content.pack(fill="both", expand=True, padx=16, pady=12)

        # Columna Izquierda: Imagen grande
        col_img = tk.Frame(content, bg=BG_MID, bd=2, relief="groove", width=280)
        col_img.pack(side="left", fill="both", padx=(0, 10), pady=4)
        col_img.pack_propagate(False)

        lbl_img_card = tk.Label(col_img, text="📷\nSin Foto Registrada",
                                bg=BG_MID, fg=FG_LABEL, font=("Segoe UI", 11))
        lbl_img_card.pack(fill="both", expand=True, padx=8, pady=8)

        ruta_img = resolver_ruta_imagen(prod["imagen"])
        if ruta_img:
            photo = obtener_photo_image(ruta_img, 260, 260)
            if photo:
                lbl_img_card.config(image=photo, text="")
                lbl_img_card.image = photo

        # Columna Derecha: Tarjeta de datos
        col_data = tk.Frame(content, bg=BG_MID, bd=2, relief="groove")
        col_data.pack(side="left", fill="both", expand=True, pady=4)

        tk.Label(
            col_data, text="DETALLES REGISTRADOS",
            bg=BG_MID, fg=ACCENT, font=("Segoe UI", 11, "bold")
        ).pack(anchor="w", padx=12, pady=(10, 8))

        # Estado de stock con etiqueta clara
        if prod["cantidad"] <= 0:
            stock_txt = "🔴 0 unidades (¡AGOTADO! Requiere reposición)"
            stock_color = ACCENT
        elif prod["cantidad"] <= 5:
            stock_txt = f"🟡 {prod['cantidad']} unidades (¡POCO STOCK!)"
            stock_color = YELLOW
        else:
            stock_txt = f"🟢 {prod['cantidad']} unidades (Stock adecuado)"
            stock_color = ACCENT3

        datos = [
            ("Código:", prod["codigo"]),
            ("Nombre:", prod["nombre"]),
            ("Marca:", prod["modelo"] or "—"),
            ("Ubicación Repuesto:", prod["ubicacion_nombre"] or "—"),
            ("Stock Disponible:", stock_txt),
            ("Precio Neto:", formatear_clp(prod['precio_neto'], True)),
            ("% Ganancia:", import_ui.formatear_porcentaje(prod['porcentaje_ganancia'])),
            ("Ganancia:", formatear_clp(prod['ganancia'], True)),
            ("Precio de Venta:", formatear_clp(prod['precio_venta'], True)),
            ("Fecha Registro:", prod["fecha_creacion"] or "—"),
        ]

        for label_text, val_text in datos:
            row = tk.Frame(col_data, bg=BG_MID)
            row.pack(fill="x", padx=12, pady=2)

            tk.Label(row, text=label_text, bg=BG_MID, fg=FG_LABEL,
                     font=("Segoe UI", 9, "bold"), width=16, anchor="w").pack(side="left")

            fg_color = WHITE
            font_spec = ("Segoe UI", 10)
            if "Precio de Venta" in label_text:
                fg_color = YELLOW
                font_spec = ("Segoe UI", 11, "bold")
            elif "Stock" in label_text:
                fg_color = stock_color
                font_spec = ("Segoe UI", 10, "bold")

            tk.Label(row, text=val_text, bg=BG_MID, fg=fg_color,
                     font=font_spec, anchor="w").pack(side="left")

        # Detalle / Observación
        tk.Label(col_data, text="Detalle / Observaciones:", bg=BG_MID, fg=FG_LABEL,
                 font=("Segoe UI", 9, "bold")).pack(anchor="w", padx=12, pady=(8, 2))

        txt_det = tk.Label(col_data, text=prod["detalle"] or "Ninguno",
                           bg=BG_INPUT, fg=FG_TEXT, font=("Segoe UI", 9),
                           anchor="nw", justify="left", wraplength=250,
                           padx=6, pady=4, bd=1, relief="sunken")
        txt_det.pack(fill="x", padx=12, pady=(0, 10))

        # Botón de cerrar
        btn_close = StyledButton(modal, text="✖ Cerrar Ficha", bg_color=ACCENT,
                                 command=modal.destroy, pady=6)
        btn_close.pack(anchor="e", padx=16, pady=(0, 12))

    def _procesar_guardado_imagen(self, codigo):
        """Copia la imagen a la carpeta interna de imagenes si es necesario."""
        if not self.current_image_path:
            return ""

        # Si ya es un nombre de archivo en IMG_DIR
        try:
            if os.path.dirname(os.path.abspath(self.current_image_path)) == os.path.abspath(IMG_DIR):
                return os.path.basename(self.current_image_path)
        except Exception:
            pass

        # Si es un archivo externo seleccionado por el usuario
        if os.path.exists(self.current_image_path):
            ext = os.path.splitext(self.current_image_path)[1].lower()
            clean_cod = "".join(c for c in codigo if c.isalnum() or c in ("-", "_"))
            nuevo_nombre = f"prod_{clean_cod}_{uuid.uuid4().hex[:6]}{ext}"
            destino = os.path.join(IMG_DIR, nuevo_nombre)
            try:
                shutil.copy2(self.current_image_path, destino)
                self.current_image_path = destino
                return nuevo_nombre
            except Exception as e:
                print(f"Error copiando imagen: {e}")
                return ""
        return ""

    def _guardar_producto(self):
        codigo = self.inv_entries["codigo"].get().strip()
        nombre = self.inv_entries["nombre"].get().strip()
        if not codigo or not nombre:
            messagebox.showwarning("Campos requeridos", "Código y Nombre son obligatorios.", parent=self)
            return

        cantidad = int(limpiar_numero(self.inv_entries["cantidad"].get(), default=0))
        neto = float(limpiar_numero(self.inv_entries["precio_neto"].get(), default=0.0))
        pct = float(limpiar_numero(self.inv_entries["porcentaje"].get(), default=0.0))

        cat_id = None
        ubi_name = self.inv_ubi_combo.get().strip()
        ubi_id = self._ubicaciones.get(ubi_name)
        imagen_guardada = self._procesar_guardado_imagen(codigo)

        ok, msg = db.agregar_producto(
            codigo, nombre,
            self.inv_entries["detalle"].get().strip(),
            self.inv_entries["modelo"].get().strip(),
            cantidad, cat_id, ubi_id, neto, pct,
            imagen=imagen_guardada
        )
        if ok:
            messagebox.showinfo("Éxito", f"¡Producto '{nombre}' guardado exitosamente!", parent=self)
            self.inv_search.delete(0, tk.END)
            self._limpiar_inv_form()
            self._cargar_productos()

            # Seleccionar y enfocar automáticamente el producto recién creado
            for item in self.tree_inv.get_children():
                vals = self.tree_inv.item(item, "values")
                if len(vals) > 2 and str(vals[2]).strip().lower() == codigo.lower():
                    self.tree_inv.selection_set(item)
                    self.tree_inv.see(item)
                    self.tree_inv.focus(item)
                    self._on_select_producto()
                    break
        else:
            messagebox.showerror("Error", msg, parent=self)

    def _actualizar_producto(self):
        sel = self.tree_inv.selection()
        prod_id = None
        if sel:
            try:
                prod_id = int(self.tree_inv.item(sel[0], "values")[0])
            except (ValueError, IndexError):
                pass
        if not prod_id:
            prod_id = self.inv_selected_id

        if not prod_id:
            messagebox.showwarning("Selección", "Selecciona un producto de la tabla primero.", parent=self)
            return

        codigo = self.inv_entries["codigo"].get().strip()
        nombre = self.inv_entries["nombre"].get().strip()
        if not codigo or not nombre:
            messagebox.showwarning("Campos requeridos", "Código y Nombre son obligatorios.", parent=self)
            return

        cantidad = int(limpiar_numero(self.inv_entries["cantidad"].get(), default=0))
        neto = float(limpiar_numero(self.inv_entries["precio_neto"].get(), default=0.0))
        pct = float(limpiar_numero(self.inv_entries["porcentaje"].get(), default=0.0))

        cat_id = None
        ubi_name = self.inv_ubi_combo.get().strip()
        ubi_id = self._ubicaciones.get(ubi_name)
        imagen_guardada = self._procesar_guardado_imagen(codigo)

        ok, msg = db.actualizar_producto(
            prod_id, codigo, nombre,
            self.inv_entries["detalle"].get().strip(),
            self.inv_entries["modelo"].get().strip(),
            cantidad, cat_id, ubi_id, neto, pct,
            imagen=imagen_guardada
        )
        if ok:
            messagebox.showinfo("Éxito", msg, parent=self)
            self._limpiar_inv_form()
            self._cargar_productos()
            for item in self.tree_inv.get_children():
                vals = self.tree_inv.item(item, "values")
                if len(vals) > 0 and str(vals[0]) == str(prod_id):
                    self.tree_inv.selection_set(item)
                    self.tree_inv.see(item)
                    self.tree_inv.focus(item)
                    self._on_select_producto()
                    break
        else:
            messagebox.showerror("Error", msg, parent=self)

    def _eliminar_producto(self):
        sel = self.tree_inv.selection()
        prod_id = None
        prod_nombre = ""

        if sel:
            try:
                values = self.tree_inv.item(sel[0], "values")
                prod_id = int(values[0])
                prod_nombre = str(values[3])
            except (ValueError, IndexError):
                pass

        if not prod_id and self.inv_selected_id:
            prod_id = self.inv_selected_id
            prod_row = db.obtener_producto_por_id(prod_id)
            if prod_row:
                prod_nombre = prod_row["nombre"]

        if not prod_id:
            cod = self.inv_entries["codigo"].get().strip()
            if cod:
                p = db.obtener_producto_por_codigo(cod)
                if p:
                    prod_id = p["id"]
                    prod_nombre = p["nombre"]

        if not prod_id:
            messagebox.showwarning(
                "Selección",
                "Por favor selecciona un producto de la tabla para eliminar.",
                parent=self
            )
            return

        confirmar = messagebox.askyesno(
            "Confirmar eliminación",
            f"¿Estás seguro de que deseas eliminar el producto '{prod_nombre}' (ID: {prod_id})?",
            parent=self
        )
        if not confirmar:
            return

        ok, msg = db.eliminar_producto(prod_id)
        if ok:
            messagebox.showinfo("Éxito", msg, parent=self)
            self._limpiar_inv_form()
            self._cargar_productos()
        else:
            messagebox.showerror("Error", msg, parent=self)

    def _limpiar_inv_form(self):
        for entry in self.inv_entries.values():
            entry.delete(0, tk.END)
        self.inv_ubi_combo.set("")
        self.inv_selected_id = None
        self._quitar_foto()
        self.lbl_ganancia.config(text="Ganancia: $0 CLP")
        self.lbl_venta.config(text="Precio Venta: $0 CLP")

    # ════════════════════════════════════════════════════
    #  TAB 2 : REPOSICIÓN DE STOCK (SIN STOCK / POCO STOCK)
    # ════════════════════════════════════════════════════
    def _build_reposicion(self):
        parent = self.tab_reposicion

        # ── 1. Tarjetas de Resumen de Alertas Superior ──
        cards_frame = tk.Frame(parent, bg=BG_DARK)
        cards_frame.pack(fill="x", padx=10, pady=(8, 6))

        # Tarjeta 1: Agotados
        c1 = tk.Frame(cards_frame, bg="#3b1219", bd=1, relief="ridge", padx=14, pady=10)
        c1.pack(side="left", fill="both", expand=True, padx=(0, 6))
        tk.Label(c1, text="🔴 SIN STOCK (AGOTADOS)", bg="#3b1219", fg=ACCENT,
                 font=("Segoe UI", 9, "bold")).pack(anchor="w")
        self.lbl_card_agotados = tk.Label(c1, text="0", bg="#3b1219", fg=WHITE,
                                          font=("Segoe UI", 20, "bold"))
        self.lbl_card_agotados.pack(anchor="w")
        tk.Label(c1, text="Requieren pedido urgente", bg="#3b1219", fg=FG_LABEL,
                 font=("Segoe UI", 8)).pack(anchor="w")

        # Tarjeta 2: Poco Stock
        c2 = tk.Frame(cards_frame, bg="#382d11", bd=1, relief="ridge", padx=14, pady=10)
        c2.pack(side="left", fill="both", expand=True, padx=6)
        tk.Label(c2, text="🟡 POCO STOCK (1 A 5 UDS)", bg="#382d11", fg=YELLOW,
                 font=("Segoe UI", 9, "bold")).pack(anchor="w")
        self.lbl_card_bajo = tk.Label(c2, text="0", bg="#382d11", fg=WHITE,
                                      font=("Segoe UI", 20, "bold"))
        self.lbl_card_bajo.pack(anchor="w")
        tk.Label(c2, text="Por debajo del umbral mínimo", bg="#382d11", fg=FG_LABEL,
                 font=("Segoe UI", 8)).pack(anchor="w")

        # Tarjeta 3: Total para reponer
        c3 = tk.Frame(cards_frame, bg=BG_CARD, bd=1, relief="ridge", padx=14, pady=10)
        c3.pack(side="left", fill="both", expand=True, padx=(6, 0))
        tk.Label(c3, text="📦 TOTAL A REPONER", bg=BG_CARD, fg=ACCENT2,
                 font=("Segoe UI", 9, "bold")).pack(anchor="w")
        self.lbl_card_total = tk.Label(c3, text="0", bg=BG_CARD, fg=WHITE,
                                       font=("Segoe UI", 20, "bold"))
        self.lbl_card_total.pack(anchor="w")
        tk.Label(c3, text="Productos que necesitan atención", bg=BG_CARD, fg=FG_LABEL,
                 font=("Segoe UI", 8)).pack(anchor="w")

        # ── 2. Barra de Control y Acciones ──
        ctrl_bar = tk.Frame(parent, bg=BG_MID, bd=1, relief="ridge", padx=10, pady=8)
        ctrl_bar.pack(fill="x", padx=10, pady=(0, 6))

        tk.Label(ctrl_bar, text="Filtrar por:", bg=BG_MID, fg=FG_LABEL,
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))

        self.rep_filtro_modo = tk.StringVar(value="todos_necesitan")
        self.combo_umbral = ttk.Combobox(
            ctrl_bar, state="readonly", width=28, font=("Segoe UI", 9)
        )
        self.combo_umbral["values"] = [
            "Todos los que necesitan stock (≤ 5)",
            "Solo productos agotados (Stock 0)",
            "Umbral crítico (≤ 3 unidades)",
            "Umbral medio (≤ 10 unidades)",
            "Umbral alto (≤ 25 unidades)",
            "Ver todos los repuestos (Cualquier stock)"
        ]
        self.combo_umbral.current(0)
        self.combo_umbral.pack(side="left", padx=(0, 10))
        self.combo_umbral.bind("<<ComboboxSelected>>", lambda e: self._cargar_tabla_reposicion())

        StyledButton(ctrl_bar, text="➕ Reponer Stock (+ Unidades)", bg_color=ACCENT3,
                     command=self._reponer_stock_dialog).pack(side="left", padx=(0, 6))

        StyledButton(ctrl_bar, text="👁️ Ver Ficha y Foto", bg_color=ACCENT2,
                     command=self._ver_ficha_desde_reposicion).pack(side="left", padx=(0, 6))

        StyledButton(ctrl_bar, text="🔄 Refrescar", bg_color=HOVER,
                     command=self._cargar_tabla_reposicion).pack(side="left")

        # ── 3. Tabla de Productos que necesitan Stock ──
        table_frame = tk.Frame(parent, bg=BG_DARK)
        table_frame.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        columns = ("id", "estado", "foto", "codigo", "nombre", "modelo",
                   "stock", "ubicacion", "neto", "venta")
        self.tree_reposicion = ttk.Treeview(
            table_frame, columns=columns, show="headings", selectmode="browse"
        )
        headings = {
            "id": ("ID", 35),
            "estado": ("Estado de Stock", 130),
            "foto": ("📷", 35),
            "codigo": ("Código", 85),
            "nombre": ("Nombre del Repuesto", 190),
            "modelo": ("Marca", 100),
            "stock": ("Stock Actual", 90),
            "ubicacion": ("Ubicación", 110),
            "neto": ("Costo Neto (CLP)", 95),
            "venta": ("Precio Venta (CLP)", 100),
        }
        for col, (heading, width) in headings.items():
            self.tree_reposicion.heading(col, text=heading)
            self.tree_reposicion.column(col, width=width, anchor="center")

        scr = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree_reposicion.yview)
        self.tree_reposicion.configure(yscrollcommand=scr.set)
        self.tree_reposicion.pack(fill="both", expand=True, side="left")
        scr.pack(fill="y", side="right")

        # Doble clic abre directamente el diálogo para reponer stock
        self.tree_reposicion.bind("<Double-1>", lambda e: self._reponer_stock_dialog())
        self._cargar_tabla_reposicion()

    def _cargar_tabla_reposicion(self):
        """Carga en la tabla únicamente los productos con 0 stock o bajo stock."""
        for item in self.tree_reposicion.get_children():
            self.tree_reposicion.delete(item)

        # Interpretar selección del combo
        idx = self.combo_umbral.current()
        solo_agotados = (idx == 1)
        if idx == 0:
            umbral = 5
        elif idx == 1:
            umbral = 0
        elif idx == 2:
            umbral = 3
        elif idx == 3:
            umbral = 10
        elif idx == 4:
            umbral = 25
        elif idx == 5:
            umbral = 999999
        else:
            umbral = 5

        items = db.obtener_productos_necesitan_stock(umbral=umbral, solo_agotados=solo_agotados)

        # Conteo para las tarjetas superiores
        resumen = db.obtener_resumen_stock(umbral_bajo=5)
        self.lbl_card_agotados.config(text=str(resumen["sin_stock"]))
        self.lbl_card_bajo.config(text=str(resumen["bajo_stock"]))
        self.lbl_card_total.config(text=str(resumen["requieren_reposicion"]))

        for p in items:
            cant = p["cantidad"]
            if cant <= 0:
                estado_str = "🔴 AGOTADO (0)"
            else:
                estado_str = f"🟡 POCO STOCK ({cant})"

            tiene_foto = "🖼️" if (p["imagen"] and resolver_ruta_imagen(p["imagen"])) else "—"

            self.tree_reposicion.insert("", "end", values=(
                p["id"],
                estado_str,
                tiene_foto,
                p["codigo"],
                p["nombre"],
                p["modelo"] or "—",
                f"{cant} uds",
                p["ubicacion_nombre"] or "—",
                formatear_clp(p['precio_neto']),
                formatear_clp(p['precio_venta'])
            ))

        self._actualizar_alerta_stock()

    def _ver_ficha_desde_reposicion(self):
        sel = self.tree_reposicion.selection()
        if not sel:
            messagebox.showinfo("Selección", "Selecciona un producto de la lista para ver su ficha.", parent=self)
            return
        try:
            prod_id = int(self.tree_reposicion.item(sel[0], "values")[0])
            self._ver_ficha_producto(prod_id_directo=prod_id)
        except Exception:
            pass

    def _reponer_stock_dialog(self):
        """Permite ingresar rápidamente unidades a un producto seleccionado sin tener que editarlo entero."""
        sel = self.tree_reposicion.selection()
        if not sel:
            # Si no hay seleccionado en reposición, chequear inventario
            sel_inv = self.tree_inv.selection()
            if sel_inv:
                sel = sel_inv
                tabla = self.tree_inv
            else:
                messagebox.showwarning(
                    "Selección",
                    "Por favor selecciona el producto que deseas reponer en la tabla.",
                    parent=self
                )
                return
        else:
            tabla = self.tree_reposicion

        try:
            values = tabla.item(sel[0], "values")
            prod_id = int(values[0])
        except (ValueError, IndexError):
            return

        prod = db.obtener_producto_por_id(prod_id)
        if not prod:
            return

        cant_a_sumar = simpledialog.askinteger(
            "➕ Reponer Stock de Producto",
            f"Producto: {prod['nombre']} ({prod['codigo']})\n"
            f"Stock actual: {prod['cantidad']} unidades\n\n"
            f"¿Cuántas unidades nuevas llegaron para agregar al inventario?:",
            parent=self,
            minvalue=1,
            maxvalue=99999
        )

        if cant_a_sumar is None:
            return

        ok, msg = db.reponer_stock_producto(prod_id, cant_a_sumar)
        if ok:
            nuevo_total = prod["cantidad"] + cant_a_sumar
            messagebox.showinfo(
                "Stock Repuesto",
                f"✅ Se agregaron +{cant_a_sumar} unidades a '{prod['nombre']}'.\n"
                f"Nuevo stock disponible: {nuevo_total} unidades.",
                parent=self
            )
            self._cargar_tabla_reposicion()
            self._cargar_productos()
            self._actualizar_alerta_stock()
        else:
            messagebox.showerror("Error", msg, parent=self)

    # ════════════════════════════════════════════════════
    #  TAB 3 : CLIENTES
    # ════════════════════════════════════════════════════
    def _build_clientes(self):
        parent = self.tab_clientes

        # ── Formulario ──
        left = tk.Frame(parent, bg=BG_DARK, width=380)
        left.pack(side="left", fill="y", padx=(8, 4), pady=8)
        left.pack_propagate(False)

        tk.Label(left, text="AGREGAR / EDITAR CLIENTE", bg=BG_DARK, fg=ACCENT,
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(4, 10))

        self.cli_entries = {}
        fields = [
            ("Nombre *", "nombre"),
            ("Teléfono", "telefono"),
            ("Email", "email"),
            ("Dirección", "direccion"),
        ]
        for label_text, key in fields:
            tk.Label(left, text=label_text, bg=BG_DARK, fg=FG_LABEL,
                     font=("Segoe UI", 9)).pack(anchor="w", padx=4)
            entry = tk.Entry(left, bg=BG_INPUT, fg=FG_TEXT, insertbackground=FG_TEXT,
                             font=("Segoe UI", 10), relief="flat", bd=4)
            entry.pack(fill="x", padx=4, pady=(0, 6))
            self.cli_entries[key] = entry

        self._crear_botones_crud(
            left,
            on_guardar=self._guardar_cliente,
            on_actualizar=self._actualizar_cliente,
            on_eliminar=self._eliminar_cliente,
            on_limpiar=self._limpiar_cli_form,
        )

        # ── Tabla ──
        right = tk.Frame(parent, bg=BG_DARK)
        right.pack(side="left", fill="both", expand=True, padx=(4, 8), pady=8)

        # Buscador y botón para abrir la lista del cliente
        search_frame = tk.Frame(right, bg=BG_DARK)
        search_frame.pack(fill="x", pady=(0, 6))
        tk.Label(search_frame, text="🔍 Buscar:", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 10)).pack(side="left")
        self.cli_search = tk.Entry(search_frame, bg=BG_INPUT, fg=FG_TEXT,
                                    insertbackground=FG_TEXT,
                                    font=("Segoe UI", 10), relief="flat", bd=4, width=26)
        self.cli_search.pack(side="left", padx=6)
        self.cli_search.bind("<KeyRelease>", lambda e: self._cargar_clientes())

        StyledButton(search_frame, text="📋 Ver Lista del Cliente", bg_color=ACCENT3,
                     command=self._ir_a_carrito_desde_clientes).pack(side="right", padx=4)

        columns = ("id", "nombre", "telefono", "email", "direccion", "fecha")
        self.tree_cli = ttk.Treeview(right, columns=columns, show="headings",
                                      selectmode="browse")
        headings = {
            "id": ("ID", 40), "nombre": ("Nombre", 160),
            "telefono": ("Teléfono", 110), "email": ("Email", 160),
            "direccion": ("Dirección", 180), "fecha": ("Fecha Registro", 130),
        }
        for col, (heading, width) in headings.items():
            self.tree_cli.heading(col, text=heading)
            self.tree_cli.column(col, width=width, anchor="center")

        scrollbar = ttk.Scrollbar(right, orient="vertical", command=self.tree_cli.yview)
        self.tree_cli.configure(yscrollcommand=scrollbar.set)
        self.tree_cli.pack(fill="both", expand=True, side="left")
        scrollbar.pack(fill="y", side="right")

        self.tree_cli.bind("<<TreeviewSelect>>", self._on_select_cliente)
        self.tree_cli.bind("<Double-1>", lambda e: self._ir_a_carrito_desde_clientes())
        self.cli_selected_id = None
        self._cargar_clientes()

    def _ir_a_carrito_desde_clientes(self):
        """Cambia a la lista del cliente seleccionado."""
        sel = self.tree_cli.selection()
        cli_id = None
        if sel:
            try:
                cli_id = int(self.tree_cli.item(sel[0], "values")[0])
            except (ValueError, IndexError):
                pass
        if not cli_id and self.cli_selected_id:
            cli_id = self.cli_selected_id

        if not cli_id:
            messagebox.showinfo(
                "Cliente",
                "Por favor selecciona un cliente de la tabla primero.",
                parent=self
            )
            return

        cli = db.obtener_cliente_por_id(cli_id)
        if cli:
            self.cart_active_cliente = cli
            self.notebook.select(self.tab_carrito)
            self._cargar_clientes_carrito()
            self._actualizar_vista_cliente_carrito(cli)

    def _cargar_clientes(self):
        for item in self.tree_cli.get_children():
            self.tree_cli.delete(item)
        busqueda = self.cli_search.get().strip()
        clientes = db.obtener_clientes(busqueda)
        for c in clientes:
            self.tree_cli.insert("", "end", values=(
                c["id"], c["nombre"], c["telefono"],
                c["email"], c["direccion"], c["fecha_registro"]
            ))

    def _on_select_cliente(self, event=None):
        sel = self.tree_cli.selection()
        if not sel:
            return
        values = self.tree_cli.item(sel[0], "values")
        cli = db.obtener_cliente_por_id(int(values[0]))
        if not cli:
            return
        self.cli_selected_id = cli["id"]
        mapping = {
            "nombre": cli["nombre"],
            "telefono": cli["telefono"],
            "email": cli["email"],
            "direccion": cli["direccion"],
        }
        for key, val in mapping.items():
            self.cli_entries[key].delete(0, tk.END)
            self.cli_entries[key].insert(0, val or "")

    def _guardar_cliente(self):
        nombre = self.cli_entries["nombre"].get().strip()
        if not nombre:
            messagebox.showwarning("Campo requerido", "El nombre del cliente es obligatorio.", parent=self)
            return
        ok, msg = db.agregar_cliente(
            nombre,
            self.cli_entries["telefono"].get().strip(),
            self.cli_entries["email"].get().strip(),
            self.cli_entries["direccion"].get().strip(),
        )
        if ok:
            messagebox.showinfo("Éxito", msg, parent=self)
            self._limpiar_cli_form()
            self._cargar_clientes()
            self._cargar_clientes_carrito()
        else:
            messagebox.showerror("Error", msg, parent=self)

    def _actualizar_cliente(self):
        if not self.cli_selected_id:
            messagebox.showwarning("Selección", "Selecciona un cliente de la tabla.", parent=self)
            return
        nombre = self.cli_entries["nombre"].get().strip()
        if not nombre:
            messagebox.showwarning("Campo requerido", "El nombre es obligatorio.", parent=self)
            return
        ok, msg = db.actualizar_cliente(
            self.cli_selected_id, nombre,
            self.cli_entries["telefono"].get().strip(),
            self.cli_entries["email"].get().strip(),
            self.cli_entries["direccion"].get().strip(),
        )
        if ok:
            messagebox.showinfo("Éxito", msg, parent=self)
            self._limpiar_cli_form()
            self._cargar_clientes()
            self._cargar_clientes_carrito()
        else:
            messagebox.showerror("Error", msg, parent=self)

    def _eliminar_cliente(self):
        if not self.cli_selected_id:
            messagebox.showwarning("Selección", "Selecciona un cliente primero.", parent=self)
            return
        if messagebox.askyesno("Confirmar", "¿Eliminar este cliente y su historial?", parent=self):
            ok, msg = db.eliminar_cliente(self.cli_selected_id)
            if ok:
                if self.cart_active_cliente and self.cart_active_cliente["id"] == self.cli_selected_id:
                    self.cart_active_cliente = None
                self._limpiar_cli_form()
                self._cargar_clientes()
                self._cargar_clientes_carrito()
                self._cargar_carrito()
                messagebox.showinfo("Éxito", msg, parent=self)
            else:
                messagebox.showerror("Error", msg, parent=self)

    def _limpiar_cli_form(self):
        for entry in self.cli_entries.values():
            entry.delete(0, tk.END)
        self.cli_selected_id = None

    # ════════════════════════════════════════════════════
    #  TAB 4 : CARRITO
    # ════════════════════════════════════════════════════
    def _build_carrito(self):
        parent = self.tab_carrito
        self.cart_active_cliente = None
        self.cart_selected_prod_id = None

        # ── Panel izquierdo: Clientes ──
        left = tk.Frame(parent, bg=BG_DARK, width=360)
        left.pack(side="left", fill="y", padx=(8, 4), pady=6)
        left.pack_propagate(False)

        tk.Label(left, text="1. SELECCIONAR CLIENTE", bg=BG_DARK, fg=ACCENT,
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(2, 6))

        # Buscador de clientes
        search_f = tk.Frame(left, bg=BG_DARK)
        search_f.pack(fill="x", pady=(0, 4))
        tk.Label(search_f, text="🔍", bg=BG_DARK, fg=FG_LABEL, font=("Segoe UI", 10)).pack(side="left")
        self.cart_cli_search = tk.Entry(search_f, bg=BG_INPUT, fg=FG_TEXT,
                                        insertbackground=FG_TEXT, font=("Segoe UI", 10),
                                        relief="flat", bd=3)
        self.cart_cli_search.pack(side="left", fill="x", expand=True, padx=4)
        self.cart_cli_search.bind("<KeyRelease>", lambda e: self._cargar_clientes_carrito())

        StyledButton(search_f, text="🔄", bg_color=ACCENT2, padx=6, pady=2,
                     command=self._cargar_clientes_carrito).pack(side="left")

        # Tabla de clientes
        tree_frame = tk.Frame(left, bg=BG_DARK)
        tree_frame.pack(fill="both", expand=True, pady=(2, 6))

        columns = ("id", "nombre", "telefono")
        self.tree_cart_cli = ttk.Treeview(tree_frame, columns=columns, show="headings", selectmode="browse")
        headings = {
            "id": ("ID", 35),
            "nombre": ("Nombre", 185),
            "telefono": ("Teléfono", 110),
        }
        for col, (heading, width) in headings.items():
            self.tree_cart_cli.heading(col, text=heading)
            self.tree_cart_cli.column(col, width=width, anchor="w" if col == "nombre" else "center")

        scr_cli = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree_cart_cli.yview)
        self.tree_cart_cli.configure(yscrollcommand=scr_cli.set)
        self.tree_cart_cli.pack(fill="both", expand=True, side="left")
        scr_cli.pack(fill="y", side="right")

        # Evento: Al hacer clic en un cliente de la tabla
        self.tree_cart_cli.bind("<<TreeviewSelect>>", self._on_select_cliente_carrito_tabla)

        # Tarjeta informativa del cliente seleccionado
        self.cart_cli_card = tk.Frame(left, bg=BG_MID, bd=1, relief="ridge", padx=8, pady=8)
        self.cart_cli_card.pack(fill="x", pady=(0, 4))

        tk.Label(self.cart_cli_card, text="FICHA DEL CLIENTE SELECCIONADO:", bg=BG_MID, fg=ACCENT2,
                 font=("Segoe UI", 9, "bold")).pack(anchor="w")

        self.lbl_cart_cli_info = tk.Label(
            self.cart_cli_card,
            text="Ningún cliente seleccionado.\nHaz clic en un cliente de la tabla de arriba.",
            bg=BG_MID, fg=FG_LABEL, font=("Segoe UI", 9),
            justify="left", anchor="w"
        )
        self.lbl_cart_cli_info.pack(fill="x", anchor="w", pady=(4, 0))

        # ── Panel derecho: Lista de productos del cliente ──
        right = tk.Frame(parent, bg=BG_DARK)
        right.pack(side="left", fill="both", expand=True, padx=(4, 8), pady=6)

        # Banner superior del cliente activo
        header_cart = tk.Frame(right, bg=BG_CARD, height=44)
        header_cart.pack(fill="x", pady=(0, 6))
        header_cart.pack_propagate(False)

        self.lbl_cart_active_banner = tk.Label(
            header_cart,
            text="📋 LISTA DEL CLIENTE — Selecciona un cliente de la tabla izquierda",
            bg=BG_CARD, fg=WHITE, font=("Segoe UI", 11, "bold")
        )
        self.lbl_cart_active_banner.pack(side="left", padx=12)

        # Formulario para agregar producto al cliente activo
        form_box = tk.LabelFrame(right, text="➕ Agregar Producto a la Lista del Cliente",
                                 bg=BG_DARK, fg=ACCENT3, font=("Segoe UI", 10, "bold"),
                                 bd=1, relief="ridge", padx=8, pady=6)
        form_box.pack(fill="x", pady=(0, 6))

        row1 = tk.Frame(form_box, bg=BG_DARK)
        row1.pack(fill="x")

        tk.Label(row1, text="Código Producto:", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))
        self.cart_cod_entry = tk.Entry(row1, bg=BG_INPUT, fg=FG_TEXT,
                                       insertbackground=FG_TEXT,
                                       font=("Segoe UI", 10), relief="flat", bd=3, width=16)
        self.cart_cod_entry.pack(side="left", padx=(0, 4))
        self.cart_cod_entry.bind("<Return>", self._buscar_producto_carrito)

        StyledButton(row1, text="🔍 Buscar", bg_color=ACCENT2, padx=8, pady=2,
                     command=self._buscar_producto_carrito).pack(side="left", padx=(0, 16))

        tk.Label(row1, text="Cantidad:", bg=BG_DARK, fg=FG_LABEL,
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))
        self.cart_cant_entry = tk.Entry(row1, bg=BG_INPUT, fg=FG_TEXT,
                                        insertbackground=FG_TEXT,
                                        font=("Segoe UI", 10), relief="flat", bd=3, width=8)
        self.cart_cant_entry.pack(side="left", padx=(0, 12))
        self.cart_cant_entry.insert(0, "1")

        StyledButton(row1, text="➕ Agregar a la Lista", bg_color=ACCENT3, padx=12, pady=4,
                     command=self._agregar_al_carrito).pack(side="left")

        # Info del producto encontrado
        self.cart_prod_info = tk.Label(
            form_box,
            text="Escribe el código del repuesto y haz clic en Buscar para verificar stock y precio.",
            bg=BG_DARK, fg=FG_LABEL, font=("Segoe UI", 9)
        )
        self.cart_prod_info.pack(anchor="w", pady=(6, 0))

        # Tabla de productos de este cliente
        table_frame = tk.Frame(right, bg=BG_DARK)
        table_frame.pack(fill="both", expand=True, pady=(2, 6))

        cart_cols = ("id", "codigo", "nombre", "modelo", "precio", "cantidad", "subtotal", "fecha")
        self.tree_cart = ttk.Treeview(table_frame, columns=cart_cols, show="headings", selectmode="browse")
        cart_headings = {
            "id": ("ID", 35),
            "codigo": ("Código", 85),
            "nombre": ("Nombre Producto", 180),
            "modelo": ("Marca", 95),
            "precio": ("Precio Unit. (CLP)", 100),
            "cantidad": ("Cant.", 55),
            "subtotal": ("Subtotal (CLP)", 105),
            "fecha": ("Fecha Registro", 130),
        }
        for col, (heading, width) in cart_headings.items():
            self.tree_cart.heading(col, text=heading)
            self.tree_cart.column(col, width=width, anchor="center")

        scr_cart = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree_cart.yview)
        self.tree_cart.configure(yscrollcommand=scr_cart.set)
        self.tree_cart.pack(fill="both", expand=True, side="left")
        scr_cart.pack(fill="y", side="right")

        # Barra inferior: Acciones y Total
        bottom_bar = tk.Frame(right, bg=BG_MID, bd=1, relief="ridge", padx=10, pady=8)
        bottom_bar.pack(fill="x", pady=(2, 2))

        self.cart_actions_frame = tk.Frame(bottom_bar, bg=BG_MID)
        self.cart_actions_frame.pack(side="left", fill="y")

        # Botón PDF: Solo aparece cuando el cliente seleccionado tiene productos registrados
        self.btn_pdf_cart = StyledButton(
            self.cart_actions_frame,
            text="📄 Exportar Lista a PDF",
            bg_color="#10b981",  # Verde esmeralda moderno y destacado
            padx=12, pady=5,
            command=self._generar_pdf_carrito
        )
        # Oculto por defecto

        self.btn_quitar_cart = StyledButton(
            self.cart_actions_frame,
            text="🗑️ Quitar Seleccionado",
            bg_color=ACCENT,
            padx=10, pady=5,
            command=self._quitar_del_carrito
        )
        self.btn_quitar_cart.pack(side="left", padx=(0, 8))

        self.btn_refrescar_cart = StyledButton(
            self.cart_actions_frame,
            text="🔄 Refrescar",
            bg_color=HOVER,
            padx=10, pady=5,
            command=self._cargar_carrito
        )
        self.btn_refrescar_cart.pack(side="left")

        self.lbl_total = tk.Label(bottom_bar, text="TOTAL: $0 CLP", bg=BG_MID,
                                   fg=YELLOW, font=("Segoe UI", 13, "bold"))
        self.lbl_total.pack(side="right", padx=10)

        # Cargar tabla de clientes al iniciar
        self._cargar_clientes_carrito()

    def _cargar_clientes_carrito(self):
        """Carga los clientes disponibles para consultar sus listas."""
        for item in self.tree_cart_cli.get_children():
            self.tree_cart_cli.delete(item)

        busqueda = self.cart_cli_search.get().strip() if hasattr(self, "cart_cli_search") else ""
        clientes = db.obtener_clientes(busqueda)
        for c in clientes:
            self.tree_cart_cli.insert("", "end", values=(
                c["id"], c["nombre"], c["telefono"] or "—"
            ))

        # Si hay un cliente activo, re-seleccionarlo en la tabla
        if self.cart_active_cliente:
            for item in self.tree_cart_cli.get_children():
                vals = self.tree_cart_cli.item(item, "values")
                if len(vals) > 0 and str(vals[0]) == str(self.cart_active_cliente["id"]):
                    self.tree_cart_cli.selection_set(item)
                    self.tree_cart_cli.see(item)
                    break

    def _on_select_cliente_carrito_tabla(self, event=None):
        """Se activa al hacer clic en un cliente de la tabla del carrito."""
        sel = self.tree_cart_cli.selection()
        if not sel:
            return
        try:
            values = self.tree_cart_cli.item(sel[0], "values")
            cli_id = int(values[0])
        except (ValueError, IndexError):
            return

        cli = db.obtener_cliente_por_id(cli_id)
        if not cli:
            return

        self._actualizar_vista_cliente_carrito(cli)

    def _actualizar_vista_cliente_carrito(self, cli):
        """Actualiza la información en pantalla y carga los productos del cliente."""
        self.cart_active_cliente = cli

        # Actualizar banner superior
        self.lbl_cart_active_banner.config(
            text=f"🛒 PRODUCTOS DE: {cli['nombre'].upper()} (ID: {cli['id']})",
            fg=YELLOW
        )

        # Actualizar tarjeta lateral
        info_texto = (
            f"👤 Nombre: {cli['nombre']}\n"
            f"📞 Teléfono: {cli['telefono'] or 'No registrado'}\n"
            f"✉️ Email: {cli['email'] or 'No registrado'}\n"
            f"🏠 Dirección: {cli['direccion'] or 'No registrada'}"
        )
        self.lbl_cart_cli_info.config(text=info_texto, fg=WHITE)

        # Cargar los productos registrados en su lista
        self._cargar_carrito()

    def _buscar_producto_carrito(self, event=None):
        codigo = self.cart_cod_entry.get().strip()
        if not codigo:
            return
        prod = db.obtener_producto_por_codigo(codigo)
        if prod:
            self.cart_selected_prod_id = prod["id"]
            cant_stock = prod["cantidad"]
            stock_str = f"🔴 {cant_stock} (Agotado)" if cant_stock <= 0 else (f"🟡 {cant_stock} (Poco)" if cant_stock <= 5 else f"🟢 {cant_stock}")
            self.cart_prod_info.config(
                text=f"✅ {prod['nombre']} | Marca: {prod['modelo']} | "
                     f"Stock: {stock_str} | Precio Venta: {formatear_clp(prod['precio_venta'], True)}",
                fg=ACCENT3 if cant_stock > 0 else ACCENT
            )
        else:
            self.cart_selected_prod_id = None
            self.cart_prod_info.config(text="❌ Producto no encontrado con ese código", fg=ACCENT)

    def _agregar_al_carrito(self):
        if not self.cart_active_cliente:
            messagebox.showwarning(
                "Cliente",
                "Por favor selecciona primero un cliente en la tabla de la izquierda.",
                parent=self
            )
            return

        if not self.cart_selected_prod_id:
            cod = self.cart_cod_entry.get().strip()
            if cod:
                p = db.obtener_producto_por_codigo(cod)
                if p:
                    self.cart_selected_prod_id = p["id"]

            if not self.cart_selected_prod_id:
                messagebox.showwarning(
                    "Producto",
                    "Escribe el código de un producto válido y haz clic en Buscar.",
                    parent=self
                )
                return

        try:
            cantidad = int(limpiar_numero(self.cart_cant_entry.get(), 1))
            if cantidad <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Error", "La cantidad debe ser un número entero mayor a 0.", parent=self)
            return

        ok, msg = db.agregar_al_carrito(
            self.cart_active_cliente["id"],
            self.cart_selected_prod_id,
            cantidad
        )
        if ok:
            messagebox.showinfo("Éxito", msg, parent=self)
            self._cargar_carrito()
            self._cargar_productos()  # Actualizar stock en inventario
            self._actualizar_alerta_stock()
            self.cart_cod_entry.delete(0, tk.END)
            self.cart_prod_info.config(
                text="Producto agregado a la lista; el stock se descontó. Puedes ingresar otro código.",
                fg=ACCENT3
            )
            self.cart_cant_entry.delete(0, tk.END)
            self.cart_cant_entry.insert(0, "1")
            self.cart_selected_prod_id = None
        else:
            messagebox.showerror("Error", msg, parent=self)

    def _cargar_carrito(self):
        for item in self.tree_cart.get_children():
            self.tree_cart.delete(item)

        if not self.cart_active_cliente:
            self.lbl_total.config(text="TOTAL: $0 CLP")
            if hasattr(self, "btn_pdf_cart"):
                self.btn_pdf_cart.pack_forget()
            return

        cli_id = self.cart_active_cliente["id"]
        items = db.obtener_carrito_cliente(cli_id)
        total = 0.0
        for it in items:
            self.tree_cart.insert("", "end", values=(
                it["id"], it["codigo_producto"], it["nombre_producto"],
                it["modelo_producto"] or "—", formatear_clp(it['precio_unitario']),
                it["cantidad"], formatear_clp(it['subtotal']), it["fecha"]
            ))
            total += it["subtotal"]

        cli_nombre = self.cart_active_cliente["nombre"].upper()
        self.lbl_total.config(text=f"TOTAL DE LA LISTA DE {cli_nombre}: {formatear_clp(total, True)}")

        # El botón de generar PDF aparece cuando el cliente tenga registrado productos
        if hasattr(self, "btn_pdf_cart") and hasattr(self, "btn_quitar_cart"):
            if len(items) > 0:
                self.btn_pdf_cart.pack(side="left", padx=(0, 8), before=self.btn_quitar_cart)
            else:
                self.btn_pdf_cart.pack_forget()

    def _generar_pdf_carrito(self):
        """Genera un archivo PDF con los datos del cliente, productos registrados y totales."""
        try:
            if not self.cart_active_cliente:
                messagebox.showwarning("Cliente", "Selecciona un cliente primero.", parent=self)
                return

            cli_dict = dict(self.cart_active_cliente) if hasattr(self.cart_active_cliente, "keys") else self.cart_active_cliente
            cli_id = cli_dict.get("id")
            items_raw = db.obtener_carrito_cliente(cli_id)
            items = [dict(it) if hasattr(it, "keys") else it for it in items_raw]

            if not items:
                messagebox.showwarning(
                    "Sin Productos",
                    f"El cliente '{cli_dict.get('nombre', 'seleccionado')}' no tiene productos en su lista.",
                    parent=self
                )
                return

            cli_nombre = str(cli_dict.get("nombre", "cliente")).strip()
            nombre_limpio = "".join(c for c in cli_nombre if c.isalnum() or c in (" ", "_", "-")).strip().replace(" ", "_")
            if not nombre_limpio:
                nombre_limpio = f"cliente_{cli_id}"
            fecha_str = datetime.now().strftime("%Y%m%d_%H%M%S")
            sufijo = uuid.uuid4().hex[:6].upper()
            sugerido = f"Lista_{nombre_limpio}_{fecha_str}_{sufijo}.pdf"

            # Directorio inicial sugerido: Documentos del usuario o carpeta del proyecto
            docs_dir = os.path.join(os.path.expanduser("~"), "Documents")
            if not os.path.exists(docs_dir):
                docs_dir = BASE_DIR

            ruta_guardar = filedialog.asksaveasfilename(
                parent=self,
                title="Guardar Lista del Cliente",
                initialdir=docs_dir,
                initialfile=sugerido,
                defaultextension=".pdf",
                filetypes=[("Documentos PDF (*.pdf)", "*.pdf"), ("Todos los archivos", "*.*")]
            )
            if not ruta_guardar:
                return

            icon_path = os.path.join(BASE_DIR, "icon.ico")
            ok, msg = pdf_export.generar_pdf_comprobante(
                cliente=cli_dict,
                items=items,
                filepath=ruta_guardar,
                icon_path=icon_path
            )

            if ok:
                abrir = messagebox.askyesno(
                    "Lista exportada",
                    f"La lista del cliente se exportó correctamente.\n\nUbicación:\n{ruta_guardar}\n\n¿Deseas abrir el PDF ahora?",
                    parent=self
                )
                if abrir:
                    try:
                        os.startfile(ruta_guardar)
                    except Exception as err:
                        messagebox.showinfo("Abrir PDF", f"El archivo se guardó correctamente en:\n{ruta_guardar}\n\nPuedes abrirlo manualmente desde esa ubicación.", parent=self)
            else:
                messagebox.showerror("Error al generar PDF", msg, parent=self)

        except Exception as e:
            import traceback
            traceback.print_exc()
            messagebox.showerror("Error inesperado", f"Ocurrió un error al preparar la lista del cliente:\n{e}", parent=self)

    def _quitar_del_carrito(self):
        if not self.cart_active_cliente:
            messagebox.showwarning("Cliente", "Selecciona un cliente primero.", parent=self)
            return

        sel = self.tree_cart.selection()
        if not sel:
            messagebox.showwarning(
                "Selección",
                "Selecciona un producto de la lista para quitarlo.",
                parent=self
            )
            return

        try:
            values = self.tree_cart.item(sel[0], "values")
            item_id = int(values[0])
            prod_nombre = str(values[2])
        except (ValueError, IndexError):
            return

        confirmar = messagebox.askyesno(
            "Confirmar",
            f"¿Deseas quitar '{prod_nombre}' de la lista?\n(El stock se devolverá al inventario automáticamente)",
            parent=self
        )
        if confirmar:
            ok, msg = db.eliminar_item_carrito(item_id)
            if ok:
                self._cargar_carrito()
                self._cargar_productos()
                self._actualizar_alerta_stock()
                messagebox.showinfo("Éxito", msg, parent=self)
            else:
                messagebox.showerror("Error", msg, parent=self)

    # ════════════════════════════════════════════════════
    #  TAB 5 : CONFIGURACIÓN (Ubicaciones y Respaldos)
    # ════════════════════════════════════════════════════
    def _build_config(self):
        parent = self.tab_config

        tk.Label(parent, text="GESTIÓN DE UBICACIONES Y RESPALDOS", bg=BG_DARK, fg=ACCENT,
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=12, pady=(8, 12))

        container = tk.Frame(parent, bg=BG_DARK)
        container.pack(fill="both", expand=True, padx=8)

        # ── Ubicaciones ──
        ubi_frame = tk.LabelFrame(container, text="📍 Ubicaciones de Repuestos", bg=BG_DARK,
                                   fg=ACCENT2, font=("Segoe UI", 11, "bold"),
                                   bd=2, relief="groove")
        ubi_frame.pack(fill="both", expand=True, pady=4)

        ubi_input = tk.Frame(ubi_frame, bg=BG_DARK)
        ubi_input.pack(fill="x", padx=8, pady=8)
        self.ubi_entry = tk.Entry(ubi_input, bg=BG_INPUT, fg=FG_TEXT,
                                   insertbackground=FG_TEXT,
                                   font=("Segoe UI", 10), relief="flat", bd=4)
        self.ubi_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.ubi_entry.bind("<Return>", lambda e: self._agregar_ubicacion())

        StyledButton(ubi_input, text="➕ Agregar", bg_color=ACCENT3,
                     command=self._agregar_ubicacion).pack(side="left")
        StyledButton(ubi_input, text="🗑️ Eliminar", bg_color=ACCENT,
                     command=self._eliminar_ubicacion).pack(side="left", padx=(8, 0))

        self.list_ubis = tk.Listbox(ubi_frame, bg=BG_MID, fg=FG_TEXT,
                                     font=("Segoe UI", 10), relief="flat",
                                     selectbackground=ACCENT2, selectforeground=WHITE,
                                     bd=0, highlightthickness=0)
        self.list_ubis.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        self._cargar_listas_config()

        backup_frame = tk.LabelFrame(
            parent,
            text="💾 Copias de seguridad",
            bg=BG_DARK,
            fg=ACCENT2,
            font=("Segoe UI", 11, "bold"),
            bd=2,
            relief="groove"
        )
        backup_frame.pack(fill="x", padx=8, pady=(8, 10))

        tk.Label(
            backup_frame,
            text="Guarda una copia de la base de datos y las fotos de los productos.",
            bg=BG_DARK,
            fg=FG_LABEL,
            font=("Segoe UI", 9)
        ).pack(side="left", padx=10, pady=10)

        StyledButton(
            backup_frame,
            text="Crear copia",
            bg_color=ACCENT3,
            command=self._crear_copia_seguridad
        ).pack(side="right", padx=(4, 10), pady=6)
        StyledButton(
            backup_frame,
            text="Restaurar copia",
            bg_color=ACCENT,
            command=self._restaurar_copia_seguridad
        ).pack(side="right", padx=4, pady=6)

    def _crear_copia_seguridad(self):
        docs_dir = os.path.join(os.path.expanduser("~"), "Documents")
        if not os.path.isdir(docs_dir):
            docs_dir = os.path.expanduser("~")
        nombre = f"Inventario_respaldo_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"

        ruta = filedialog.asksaveasfilename(
            parent=self,
            title="Guardar copia de seguridad",
            initialdir=docs_dir,
            initialfile=nombre,
            defaultextension=".zip",
            filetypes=[("Copia de inventario (*.zip)", "*.zip")]
        )
        if not ruta:
            return

        ok, mensaje = db.crear_copia_seguridad(ruta)
        if ok:
            messagebox.showinfo("Copia creada", mensaje, parent=self)
        else:
            messagebox.showerror("Error de copia", mensaje, parent=self)

    def _restaurar_copia_seguridad(self):
        ruta = filedialog.askopenfilename(
            parent=self,
            title="Seleccionar copia de seguridad",
            filetypes=[("Copia de inventario (*.zip)", "*.zip")]
        )
        if not ruta:
            return

        confirmar = messagebox.askyesno(
            "Confirmar restauración",
            "La restauración reemplazará los datos actuales del inventario y las fotos.\n\n"
            "Se recomienda crear una copia de seguridad actual antes de continuar.\n\n"
            "¿Deseas continuar?",
            parent=self
        )
        if not confirmar:
            return

        ok, mensaje = db.restaurar_copia_seguridad(ruta)
        if not ok:
            messagebox.showerror("Error de restauración", mensaje, parent=self)
            return

        self.cart_active_cliente = None
        self.cart_selected_prod_id = None
        self._cargar_combos_inventario()
        self._cargar_productos()
        self._cargar_tabla_reposicion()
        self._cargar_clientes()
        self._cargar_clientes_carrito()
        self._cargar_carrito()
        self._cargar_listas_config()
        self._actualizar_alerta_stock()
        messagebox.showinfo("Copia restaurada", mensaje, parent=self)

    def _cargar_listas_config(self):
        self.list_ubis.delete(0, tk.END)
        for ubi in db.obtener_ubicaciones():
            self.list_ubis.insert(tk.END, f"  {ubi['id']}  │  {ubi['nombre']}")

    def _agregar_ubicacion(self):
        nombre = self.ubi_entry.get().strip()
        if not nombre:
            messagebox.showwarning("Vacío", "Escribe un nombre de ubicación.", parent=self)
            return
        ok, msg = db.agregar_ubicacion(nombre)
        if ok:
            self.ubi_entry.delete(0, tk.END)
            self._cargar_listas_config()
            self._cargar_combos_inventario()
            messagebox.showinfo("Éxito", f"Ubicación '{nombre}' creada correctamente.", parent=self)
        else:
            messagebox.showwarning("Aviso", msg, parent=self)

    def _eliminar_ubicacion(self):
        sel = self.list_ubis.curselection()
        if not sel:
            messagebox.showwarning("Selección", "Selecciona una ubicación de la lista para eliminar.", parent=self)
            return
        text = self.list_ubis.get(sel[0])
        ubi_id = int(text.strip().split("│")[0].strip())
        ubi_nom = text.strip().split("│")[1].strip()
        if messagebox.askyesno("Confirmar", f"¿Eliminar la ubicación '{ubi_nom}'?\n(Los productos con esta ubicación no se borrarán)", parent=self):
            ok, msg = db.eliminar_ubicacion(ubi_id)
            if ok:
                self._cargar_listas_config()
                self._cargar_combos_inventario()
                self._cargar_productos()
                messagebox.showinfo("Éxito", msg, parent=self)
            else:
                messagebox.showerror("Error", msg, parent=self)


if __name__ == "__main__":
    app = App()
    app.mainloop()
