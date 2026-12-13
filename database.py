"""
Módulo de base de datos SQLite para el sistema de inventario automotriz.
"""
import sqlite3
import os
import shutil
import stat
import sys
import tempfile
import zipfile
from datetime import datetime


def _get_data_dir():
    if not getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(__file__))

    local_app_data = os.environ.get("LOCALAPPDATA")
    if not local_app_data:
        local_app_data = os.path.join(os.path.expanduser("~"), "AppData", "Local")
    return os.path.join(local_app_data, "InventarioAutomotriz")


DATA_DIR = _get_data_dir()
DB_PATH = os.path.join(DATA_DIR, "inventario.db")
IMG_DIR = os.path.join(DATA_DIR, "imagenes")


def _migrate_legacy_data():
    """Copies data beside the executable (or its parent) into the persistent data directory."""
    if not getattr(sys, "frozen", False) or os.path.exists(DB_PATH):
        return

    executable_dir = os.path.dirname(os.path.abspath(sys.executable))
    for source_dir in (executable_dir, os.path.dirname(executable_dir)):
        source_db = os.path.join(source_dir, "inventario.db")
        if not os.path.isfile(source_db):
            continue

        source = sqlite3.connect(source_db)
        destination = sqlite3.connect(DB_PATH)
        try:
            source.backup(destination)
        finally:
            destination.close()
            source.close()

        source_images = os.path.join(source_dir, "imagenes")
        if os.path.isdir(source_images):
            shutil.copytree(source_images, IMG_DIR, dirs_exist_ok=True)
        return


def get_connection():
    """Obtiene una conexión con timeout y modo WAL para evitar bloqueos."""
    conn = sqlite3.connect(DB_PATH, timeout=20.0)
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA journal_mode = WAL")
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    """Crea todas las tablas si no existen y actualiza esquema si es necesario."""
    os.makedirs(DATA_DIR, exist_ok=True)
    _migrate_legacy_data()
    os.makedirs(IMG_DIR, exist_ok=True)
    conn = get_connection()
    cur = conn.cursor()

    cur.executescript("""
        CREATE TABLE IF NOT EXISTS categorias (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL UNIQUE
        );

        CREATE TABLE IF NOT EXISTS ubicaciones (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL UNIQUE
        );

        CREATE TABLE IF NOT EXISTS productos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            codigo TEXT NOT NULL UNIQUE,
            nombre TEXT NOT NULL,
            detalle TEXT DEFAULT '',
            modelo TEXT DEFAULT '',
            cantidad INTEGER DEFAULT 0,
            categoria_id INTEGER,
            ubicacion_id INTEGER,
            precio_neto REAL DEFAULT 0.0,
            porcentaje_ganancia REAL DEFAULT 0.0,
            ganancia REAL DEFAULT 0.0,
            precio_venta REAL DEFAULT 0.0,
            imagen TEXT DEFAULT '',
            fecha_creacion TEXT DEFAULT (datetime('now','localtime')),
            FOREIGN KEY (categoria_id) REFERENCES categorias(id),
            FOREIGN KEY (ubicacion_id) REFERENCES ubicaciones(id)
        );

        CREATE TABLE IF NOT EXISTS clientes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL,
            telefono TEXT DEFAULT '',
            email TEXT DEFAULT '',
            direccion TEXT DEFAULT '',
            fecha_registro TEXT DEFAULT (datetime('now','localtime'))
        );

        CREATE TABLE IF NOT EXISTS carrito (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            cliente_id INTEGER NOT NULL,
            producto_id INTEGER NOT NULL,
            codigo_producto TEXT NOT NULL,
            nombre_producto TEXT NOT NULL,
            modelo_producto TEXT DEFAULT '',
            precio_unitario REAL DEFAULT 0.0,
            cantidad INTEGER DEFAULT 1,
            subtotal REAL DEFAULT 0.0,
            fecha TEXT DEFAULT (datetime('now','localtime')),
            FOREIGN KEY (cliente_id) REFERENCES clientes(id),
            FOREIGN KEY (producto_id) REFERENCES productos(id)
        );

        CREATE TABLE IF NOT EXISTS historial_importaciones (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT DEFAULT (datetime('now','localtime')),
            usuario TEXT DEFAULT '',
            archivo TEXT NOT NULL,
            formato TEXT NOT NULL,
            hash_archivo TEXT DEFAULT '',
            total_filas INTEGER DEFAULT 0,
            importados INTEGER DEFAULT 0,
            actualizados INTEGER DEFAULT 0,
            omitidos INTEGER DEFAULT 0,
            errores INTEGER DEFAULT 0,
            detalle_errores TEXT DEFAULT ''
        );
    """)

    # Migración: Verificar si la columna 'imagen' existe en productos
    cur.execute("PRAGMA table_info(productos)")
    cols = [col[1] for col in cur.fetchall()]
    if "imagen" not in cols:
        cur.execute("ALTER TABLE productos ADD COLUMN imagen TEXT DEFAULT ''")

    conn.commit()
    conn.close()


def crear_copia_seguridad(ruta_destino):
    """Creates a consistent ZIP backup containing the SQLite database and product images."""
    snapshot_path = None
    source = None
    snapshot = None
    try:
        fd, snapshot_path = tempfile.mkstemp(prefix="inventario-backup-", suffix=".db", dir=DATA_DIR)
        os.close(fd)

        source = get_connection()
        snapshot = sqlite3.connect(snapshot_path)
        source.backup(snapshot)
        snapshot.close()
        snapshot = None
        source.close()
        source = None

        with zipfile.ZipFile(ruta_destino, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            archive.write(snapshot_path, "inventario.db")
            archive.writestr("imagenes/", "")
            for root, _, filenames in os.walk(IMG_DIR):
                for filename in filenames:
                    image_path = os.path.join(root, filename)
                    if os.path.islink(image_path):
                        raise ValueError(f"No se puede incluir un enlace simbólico: {filename}")
                    relative_path = os.path.relpath(image_path, IMG_DIR)
                    archive.write(image_path, f"imagenes/{relative_path.replace(os.sep, '/')}")

        return True, f"Copia de seguridad creada correctamente:\n{ruta_destino}"
    except Exception as e:
        return False, f"Error al crear la copia de seguridad: {e}"
    finally:
        if snapshot is not None:
            snapshot.close()
        if source is not None:
            source.close()
        if snapshot_path and os.path.exists(snapshot_path):
            os.remove(snapshot_path)


def _validar_base_de_datos_respaldo(db_path):
    conn = sqlite3.connect(db_path)
    try:
        resultado = conn.execute("PRAGMA integrity_check").fetchone()
        if not resultado or resultado[0] != "ok":
            raise ValueError("La base de datos de la copia está dañada.")

        tablas = {
            row[0] for row in conn.execute(
                "SELECT name FROM sqlite_master WHERE type = 'table'"
            ).fetchall()
        }
        requeridas = {"categorias", "ubicaciones", "productos", "clientes", "carrito"}
        if not requeridas.issubset(tablas):
            raise ValueError("La copia no contiene el esquema de inventario esperado.")
    finally:
        conn.close()


def restaurar_copia_seguridad(ruta_origen):
    """Validates and restores a ZIP backup without extracting untrusted paths."""
    os.makedirs(DATA_DIR, exist_ok=True)
    staging_dir = tempfile.mkdtemp(prefix="inventario-restore-", dir=DATA_DIR)
    staged_db = os.path.join(staging_dir, "inventario.db")
    staged_images = os.path.join(staging_dir, "imagenes")
    previous_db = os.path.join(staging_dir, "previous.db")
    previous_images = os.path.join(staging_dir, "previous_images")
    db_moved = False
    images_moved = False
    new_db_placed = False
    new_images_placed = False
    keep_staging = False

    try:
        os.makedirs(staged_images)
        seen_members = set()
        has_database = False
        with zipfile.ZipFile(ruta_origen, "r") as archive:
            for info in archive.infolist():
                name = info.filename
                if "\\" in name or name.startswith("/") or ":" in name or name in seen_members:
                    raise ValueError("La copia contiene rutas inválidas o duplicadas.")
                seen_members.add(name)

                if stat.S_ISLNK(info.external_attr >> 16):
                    raise ValueError("La copia contiene un enlace simbólico no permitido.")

                if info.is_dir():
                    if name != "imagenes/":
                        raise ValueError("La copia contiene una carpeta no reconocida.")
                    continue

                if name == "inventario.db":
                    target_path = staged_db
                    has_database = True
                elif name.startswith("imagenes/"):
                    image_name = name[len("imagenes/"):]
                    if not image_name or "/" in image_name or image_name in (".", ".."):
                        raise ValueError("La copia contiene una ruta de imagen inválida.")
                    target_path = os.path.join(staged_images, image_name)
                else:
                    raise ValueError("La copia contiene archivos no reconocidos.")

                with archive.open(info, "r") as source_file, open(target_path, "wb") as target_file:
                    shutil.copyfileobj(source_file, target_file)

        if not has_database:
            raise ValueError("La copia no contiene la base de datos.")
        _validar_base_de_datos_respaldo(staged_db)

        if os.path.isfile(DB_PATH):
            conn = sqlite3.connect(DB_PATH, timeout=20.0)
            try:
                checkpoint = conn.execute("PRAGMA wal_checkpoint(TRUNCATE)").fetchone()
                if checkpoint and checkpoint[0]:
                    raise RuntimeError("La base de datos está ocupada; ciérrala e inténtalo de nuevo.")
            finally:
                conn.close()

        for suffix in ("-wal", "-shm"):
            sidecar = DB_PATH + suffix
            if os.path.exists(sidecar):
                os.remove(sidecar)

        if os.path.exists(DB_PATH):
            os.replace(DB_PATH, previous_db)
            db_moved = True
        if os.path.exists(IMG_DIR):
            os.replace(IMG_DIR, previous_images)
            images_moved = True

        os.replace(staged_db, DB_PATH)
        new_db_placed = True
        os.replace(staged_images, IMG_DIR)
        new_images_placed = True
        init_db()
        return True, "Copia de seguridad restaurada correctamente."
    except Exception as e:
        try:
            for suffix in ("-wal", "-shm"):
                sidecar = DB_PATH + suffix
                if os.path.exists(sidecar):
                    os.remove(sidecar)
            if new_db_placed and os.path.exists(DB_PATH):
                os.remove(DB_PATH)
            if new_images_placed and os.path.exists(IMG_DIR):
                shutil.rmtree(IMG_DIR)
            if db_moved and os.path.exists(previous_db):
                os.replace(previous_db, DB_PATH)
            if images_moved and os.path.exists(previous_images):
                os.replace(previous_images, IMG_DIR)
        except Exception as rollback_error:
            keep_staging = True
            return False, (
                f"Error al restaurar la copia: {e}. "
                f"También falló la recuperación de los datos anteriores: {rollback_error}. "
                f"Los archivos previos se conservaron en: {staging_dir}"
            )
        return False, f"Error al restaurar la copia: {e}"
    finally:
        if not keep_staging:
            shutil.rmtree(staging_dir, ignore_errors=True)


# ── Categorías ──────────────────────────────────────────
def agregar_categoria(nombre):
    conn = get_connection()
    try:
        conn.execute("INSERT INTO categorias (nombre) VALUES (?)", (nombre,))
        conn.commit()
        return True, "Categoría agregada correctamente."
    except sqlite3.IntegrityError:
        return False, "Esa categoría ya existe."
    except Exception as e:
        return False, f"Error: {e}"
    finally:
        conn.close()


def obtener_categorias():
    conn = get_connection()
    rows = conn.execute("SELECT * FROM categorias ORDER BY nombre").fetchall()
    conn.close()
    return rows


def eliminar_categoria(cat_id):
    conn = get_connection()
    try:
        # Desenlazar productos antes de borrar categoría para no violar la Foreign Key
        conn.execute("UPDATE productos SET categoria_id = NULL WHERE categoria_id = ?", (cat_id,))
        conn.execute("DELETE FROM categorias WHERE id = ?", (cat_id,))
        conn.commit()
        return True, "Categoría eliminada correctamente."
    except Exception as e:
        conn.rollback()
        return False, f"Error al eliminar categoría: {e}"
    finally:
        conn.close()


# ── Ubicaciones ─────────────────────────────────────────
def agregar_ubicacion(nombre):
    conn = get_connection()
    try:
        conn.execute("INSERT INTO ubicaciones (nombre) VALUES (?)", (nombre,))
        conn.commit()
        return True, "Ubicación agregada correctamente."
    except sqlite3.IntegrityError:
        return False, "Esa ubicación ya existe."
    except Exception as e:
        return False, f"Error: {e}"
    finally:
        conn.close()


def obtener_ubicaciones():
    conn = get_connection()
    rows = conn.execute("SELECT * FROM ubicaciones ORDER BY nombre").fetchall()
    conn.close()
    return rows


def eliminar_ubicacion(ubi_id):
    conn = get_connection()
    try:
        # Desenlazar productos antes de borrar ubicación para no violar la Foreign Key
        conn.execute("UPDATE productos SET ubicacion_id = NULL WHERE ubicacion_id = ?", (ubi_id,))
        conn.execute("DELETE FROM ubicaciones WHERE id = ?", (ubi_id,))
        conn.commit()
        return True, "Ubicación eliminada correctamente."
    except Exception as e:
        conn.rollback()
        return False, f"Error al eliminar ubicación: {e}"
    finally:
        conn.close()


# ── Productos ───────────────────────────────────────────
def agregar_producto(codigo, nombre, detalle, modelo, cantidad,
                     categoria_id, ubicacion_id, precio_neto, porcentaje_ganancia,
                     imagen=""):
    ganancia = precio_neto * (porcentaje_ganancia / 100)
    precio_venta = precio_neto + ganancia
    conn = get_connection()
    try:
        conn.execute("""
            INSERT INTO productos
            (codigo, nombre, detalle, modelo, cantidad, categoria_id, ubicacion_id,
             precio_neto, porcentaje_ganancia, ganancia, precio_venta, imagen)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (codigo, nombre, detalle, modelo, cantidad,
              categoria_id, ubicacion_id, precio_neto, porcentaje_ganancia,
              ganancia, precio_venta, imagen))
        conn.commit()
        return True, "Producto guardado correctamente."
    except sqlite3.IntegrityError:
        return False, "Ya existe un producto con ese código."
    except Exception as e:
        return False, f"Error al guardar producto: {e}"
    finally:
        conn.close()


def actualizar_producto(prod_id, codigo, nombre, detalle, modelo, cantidad,
                        categoria_id, ubicacion_id, precio_neto, porcentaje_ganancia,
                        imagen=""):
    ganancia = precio_neto * (porcentaje_ganancia / 100)
    precio_venta = precio_neto + ganancia
    conn = get_connection()
    try:
        conn.execute("""
            UPDATE productos SET
                codigo=?, nombre=?, detalle=?, modelo=?, cantidad=?,
                categoria_id=?, ubicacion_id=?,
                precio_neto=?, porcentaje_ganancia=?, ganancia=?, precio_venta=?,
                imagen=?
            WHERE id=?
        """, (codigo, nombre, detalle, modelo, cantidad,
              categoria_id, ubicacion_id, precio_neto, porcentaje_ganancia,
              ganancia, precio_venta, imagen, prod_id))
        conn.commit()
        return True, "Producto actualizado correctamente."
    except sqlite3.IntegrityError:
        return False, "Ya existe otro producto con ese código."
    except Exception as e:
        return False, f"Error al actualizar producto: {e}"
    finally:
        conn.close()


def eliminar_producto(prod_id):
    conn = get_connection()
    try:
        # Eliminar archivo de imagen si existe en disco
        row = conn.execute("SELECT imagen FROM productos WHERE id = ?", (prod_id,)).fetchone()
        if row and row["imagen"]:
            img_name = row["imagen"]
            img_path = os.path.join(IMG_DIR, img_name)
            if os.path.exists(img_path):
                try:
                    os.remove(img_path)
                except Exception:
                    pass

        # Eliminar primero los items del carrito que referencian este producto
        conn.execute("DELETE FROM carrito WHERE producto_id = ?", (prod_id,))
        conn.execute("DELETE FROM productos WHERE id = ?", (prod_id,))
        conn.commit()
        return True, "Producto eliminado correctamente."
    except Exception as e:
        conn.rollback()
        return False, f"Error al eliminar producto: {e}"
    finally:
        conn.close()


def obtener_productos(busqueda=""):
    conn = get_connection()
    if busqueda:
        query = """
            SELECT p.*, c.nombre AS categoria_nombre, u.nombre AS ubicacion_nombre
            FROM productos p
            LEFT JOIN categorias c ON p.categoria_id = c.id
            LEFT JOIN ubicaciones u ON p.ubicacion_id = u.id
            WHERE p.codigo LIKE ? OR p.nombre LIKE ? OR p.modelo LIKE ?
            ORDER BY p.id DESC
        """
        like = f"%{busqueda}%"
        rows = conn.execute(query, (like, like, like)).fetchall()
    else:
        query = """
            SELECT p.*, c.nombre AS categoria_nombre, u.nombre AS ubicacion_nombre
            FROM productos p
            LEFT JOIN categorias c ON p.categoria_id = c.id
            LEFT JOIN ubicaciones u ON p.ubicacion_id = u.id
            ORDER BY p.id DESC
        """
        rows = conn.execute(query).fetchall()
    conn.close()
    return rows


def obtener_producto_por_codigo(codigo):
    conn = get_connection()
    row = conn.execute("""
        SELECT p.*, c.nombre AS categoria_nombre, u.nombre AS ubicacion_nombre
        FROM productos p
        LEFT JOIN categorias c ON p.categoria_id = c.id
        LEFT JOIN ubicaciones u ON p.ubicacion_id = u.id
        WHERE p.codigo = ?
    """, (codigo,)).fetchone()
    conn.close()
    return row


def obtener_producto_por_id(prod_id):
    conn = get_connection()
    row = conn.execute("""
        SELECT p.*, c.nombre AS categoria_nombre, u.nombre AS ubicacion_nombre
        FROM productos p
        LEFT JOIN categorias c ON p.categoria_id = c.id
        LEFT JOIN ubicaciones u ON p.ubicacion_id = u.id
        WHERE p.id = ?
    """, (prod_id,)).fetchone()
    conn.close()
    return row


def obtener_resumen_stock(umbral_bajo=5):
    """Devuelve conteo de productos totales, sin stock (0) y con bajo stock (<= umbral)."""
    conn = get_connection()
    totales = conn.execute("SELECT count(*) FROM productos").fetchone()[0]
    sin_stock = conn.execute("SELECT count(*) FROM productos WHERE cantidad <= 0").fetchone()[0]
    bajo_stock = conn.execute("SELECT count(*) FROM productos WHERE cantidad > 0 AND cantidad <= ?", (umbral_bajo,)).fetchone()[0]
    conn.close()
    return {
        "totales": totales,
        "sin_stock": sin_stock,
        "bajo_stock": bajo_stock,
        "requieren_reposicion": sin_stock + bajo_stock
    }


def obtener_productos_necesitan_stock(umbral=5, solo_agotados=False):
    """Obtiene los productos que requieren reposición urgente."""
    conn = get_connection()
    if solo_agotados:
        query = """
            SELECT p.*, c.nombre AS categoria_nombre, u.nombre AS ubicacion_nombre
            FROM productos p
            LEFT JOIN categorias c ON p.categoria_id = c.id
            LEFT JOIN ubicaciones u ON p.ubicacion_id = u.id
            WHERE p.cantidad <= 0
            ORDER BY p.nombre ASC
        """
        rows = conn.execute(query).fetchall()
    else:
        query = """
            SELECT p.*, c.nombre AS categoria_nombre, u.nombre AS ubicacion_nombre
            FROM productos p
            LEFT JOIN categorias c ON p.categoria_id = c.id
            LEFT JOIN ubicaciones u ON p.ubicacion_id = u.id
            WHERE p.cantidad <= ?
            ORDER BY p.cantidad ASC, p.nombre ASC
        """
        rows = conn.execute(query, (umbral,)).fetchall()
    conn.close()
    return rows


def reponer_stock_producto(prod_id, cantidad_a_sumar):
    """Añade unidades al inventario existente de un producto."""
    conn = get_connection()
    try:
        conn.execute("UPDATE productos SET cantidad = cantidad + ? WHERE id = ?",
                     (cantidad_a_sumar, prod_id))
        conn.commit()
        return True, "Stock reabastecido correctamente."
    except Exception as e:
        conn.rollback()
        return False, f"Error al reponer stock: {e}"
    finally:
        conn.close()


# ── Clientes ────────────────────────────────────────────
def agregar_cliente(nombre, telefono="", email="", direccion=""):
    conn = get_connection()
    try:
        conn.execute("""
            INSERT INTO clientes (nombre, telefono, email, direccion)
            VALUES (?, ?, ?, ?)
        """, (nombre, telefono, email, direccion))
        conn.commit()
        return True, "Cliente registrado correctamente."
    except Exception as e:
        return False, f"Error: {e}"
    finally:
        conn.close()


def actualizar_cliente(cli_id, nombre, telefono, email, direccion):
    conn = get_connection()
    try:
        conn.execute("""
            UPDATE clientes SET nombre=?, telefono=?, email=?, direccion=?
            WHERE id=?
        """, (nombre, telefono, email, direccion, cli_id))
        conn.commit()
        return True, "Cliente actualizado correctamente."
    except Exception as e:
        return False, f"Error: {e}"
    finally:
        conn.close()


def eliminar_cliente(cli_id):
    conn = get_connection()
    try:
        conn.execute("DELETE FROM carrito WHERE cliente_id = ?", (cli_id,))
        conn.execute("DELETE FROM clientes WHERE id = ?", (cli_id,))
        conn.commit()
        return True, "Cliente eliminado correctamente."
    except Exception as e:
        conn.rollback()
        return False, f"Error: {e}"
    finally:
        conn.close()


def obtener_clientes(busqueda=""):
    conn = get_connection()
    if busqueda:
        like = f"%{busqueda}%"
        rows = conn.execute(
            "SELECT * FROM clientes WHERE nombre LIKE ? OR telefono LIKE ? ORDER BY nombre",
            (like, like)
        ).fetchall()
    else:
        rows = conn.execute("SELECT * FROM clientes ORDER BY nombre").fetchall()
    conn.close()
    return rows


def obtener_cliente_por_id(cli_id):
    conn = get_connection()
    row = conn.execute("SELECT * FROM clientes WHERE id = ?", (cli_id,)).fetchone()
    conn.close()
    return row


# ── Carrito ─────────────────────────────────────────────
def agregar_al_carrito(cliente_id, producto_id, cantidad):
    prod = obtener_producto_por_id(producto_id)
    if not prod:
        return False, "Producto no encontrado."
    if prod["cantidad"] < cantidad:
        return False, f"Stock insuficiente (disponible: {prod['cantidad']})"

    subtotal = prod["precio_venta"] * cantidad
    conn = get_connection()
    try:
        conn.execute("""
            INSERT INTO carrito
            (cliente_id, producto_id, codigo_producto, nombre_producto,
             modelo_producto, precio_unitario, cantidad, subtotal)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (cliente_id, producto_id, prod["codigo"], prod["nombre"],
              prod["modelo"], prod["precio_venta"], cantidad, subtotal))

        # Descontar del inventario
        conn.execute("UPDATE productos SET cantidad = cantidad - ? WHERE id = ?",
                     (cantidad, producto_id))
        conn.commit()
        return True, "Agregado a la lista del cliente. El stock se descontó."
    except Exception as e:
        conn.rollback()
        return False, f"Error al agregar a la lista del cliente: {e}"
    finally:
        conn.close()


def obtener_carrito_cliente(cliente_id):
    conn = get_connection()
    rows = conn.execute("""
        SELECT * FROM carrito WHERE cliente_id = ? ORDER BY fecha DESC
    """, (cliente_id,)).fetchall()
    conn.close()
    return rows


def eliminar_item_carrito(item_id):
    conn = get_connection()
    try:
        item = conn.execute("SELECT * FROM carrito WHERE id = ?", (item_id,)).fetchone()
        if item:
            # Devolver stock
            conn.execute("UPDATE productos SET cantidad = cantidad + ? WHERE id = ?",
                         (item["cantidad"], item["producto_id"]))
            conn.execute("DELETE FROM carrito WHERE id = ?", (item_id,))
            conn.commit()
            return True, "Producto retirado de la lista del cliente."
        return False, "Item no encontrado."
    except Exception as e:
        conn.rollback()
        return False, f"Error: {e}"
    finally:
        conn.close()


def obtener_historial_compras(cliente_id=None):
    conn = get_connection()
    if cliente_id:
        rows = conn.execute("""
            SELECT ca.*, cl.nombre AS cliente_nombre
            FROM carrito ca
            JOIN clientes cl ON ca.cliente_id = cl.id
            WHERE ca.cliente_id = ?
            ORDER BY ca.fecha DESC
        """, (cliente_id,)).fetchall()
    else:
        rows = conn.execute("""
            SELECT ca.*, cl.nombre AS cliente_nombre
            FROM carrito ca
            JOIN clientes cl ON ca.cliente_id = cl.id
            ORDER BY ca.fecha DESC
        """).fetchall()
    conn.close()
    return rows


# ── Importación Masiva e Historial ──────────────────────
def obtener_productos_para_importacion():
    """Devuelve productos existentes indexados por código (exacto y en minúsculas) para validar duplicados."""
    conn = get_connection()
    try:
        rows = conn.execute("""
            SELECT p.id, p.codigo, p.nombre, p.detalle, p.modelo, p.cantidad,
                   p.ubicacion_id, u.nombre AS ubicacion_nombre,
                   p.precio_neto, p.porcentaje_ganancia, p.ganancia, p.precio_venta
            FROM productos p
            LEFT JOIN ubicaciones u ON p.ubicacion_id = u.id
        """).fetchall()
        por_exacto = {}
        por_lower = {}
        for r in rows:
            d = dict(r)
            cod = str(d["codigo"]).strip()
            por_exacto[cod] = d
            por_lower[cod.lower()] = d
        return por_exacto, por_lower
    finally:
        conn.close()


def obtener_mapa_ubicaciones():
    """Devuelve diccionario {nombre_en_minusculas: {'id': id, 'nombre': nombre}}."""
    conn = get_connection()
    try:
        rows = conn.execute("SELECT id, nombre FROM ubicaciones ORDER BY nombre").fetchall()
        return {str(r["nombre"]).strip().lower(): {"id": r["id"], "nombre": r["nombre"]} for r in rows}
    finally:
        conn.close()


def importar_productos_lote(registros_nuevos, registros_actualizar=None, nuevas_ubicaciones=None):
    """
    Inserta productos nuevos y actualiza duplicados autorizados en una única transacción atómica.
    No modifica filas ni columnas fuera de `ubicaciones` y `productos`.
    """
    registros_actualizar = registros_actualizar or []
    nuevas_ubicaciones = nuevas_ubicaciones or []
    conn = get_connection()
    try:
        conn.execute("BEGIN")

        # 1. Crear ubicaciones nuevas confirmadas por el usuario
        for ubi_nom in nuevas_ubicaciones:
            limpia = str(ubi_nom).strip()
            if limpia:
                conn.execute("INSERT OR IGNORE INTO ubicaciones (nombre) VALUES (?)", (limpia,))

        ubi_rows = conn.execute("SELECT id, nombre FROM ubicaciones").fetchall()
        ubi_map = {str(r["nombre"]).strip().lower(): r["id"] for r in ubi_rows}

        def _resolver_ubi_id(reg):
            if reg.get("ubicacion_id"):
                return reg["ubicacion_id"]
            nom = str(reg.get("ubicacion_nombre", "") or "").strip().lower()
            return ubi_map.get(nom)

        # 2. Insertar nuevos productos respetando el cálculo oficial del sistema
        insertados = 0
        for reg in registros_nuevos:
            neto = float(reg["precio_neto"])
            pct = float(reg["porcentaje_ganancia"])
            ganancia = neto * (pct / 100.0)
            venta = neto + ganancia
            ubi_id = _resolver_ubi_id(reg)
            conn.execute("""
                INSERT INTO productos
                (codigo, nombre, detalle, modelo, cantidad, categoria_id, ubicacion_id,
                 precio_neto, porcentaje_ganancia, ganancia, precio_venta, imagen)
                VALUES (?, ?, ?, ?, ?, NULL, ?, ?, ?, ?, ?, '')
            """, (
                reg["codigo"],
                reg["nombre"],
                reg.get("detalle", ""),
                reg.get("modelo", ""),
                int(reg["cantidad"]),
                ubi_id,
                neto,
                pct,
                ganancia,
                venta,
            ))
            insertados += 1

        # 3. Actualizar productos existentes autorizados explícitamente por el usuario
        actualizados = 0
        for reg in registros_actualizar:
            neto = float(reg["precio_neto"])
            pct = float(reg["porcentaje_ganancia"])
            ganancia = neto * (pct / 100.0)
            venta = neto + ganancia
            ubi_id = _resolver_ubi_id(reg)
            conn.execute("""
                UPDATE productos SET
                    nombre = ?, detalle = ?, modelo = ?, cantidad = ?,
                    ubicacion_id = ?, precio_neto = ?, porcentaje_ganancia = ?,
                    ganancia = ?, precio_venta = ?
                WHERE id = ?
            """, (
                reg["nombre"],
                reg.get("detalle", ""),
                reg.get("modelo", ""),
                int(reg["cantidad"]),
                ubi_id,
                neto,
                pct,
                ganancia,
                venta,
                int(reg["prod_id"]),
            ))
            actualizados += 1

        conn.commit()
        return True, insertados, actualizados, "Importación completada correctamente."
    except sqlite3.IntegrityError as e:
        conn.rollback()
        return False, 0, 0, f"Conflicto de integridad en base de datos: {e}"
    except Exception as e:
        conn.rollback()
        return False, 0, 0, f"Error transaccional al importar productos: {e}"
    finally:
        conn.close()


def buscar_importacion_por_hash(hash_archivo):
    """Devuelve el último registro previo del mismo archivo (por SHA-256) si ya fue importado."""
    if not hash_archivo:
        return None
    conn = get_connection()
    try:
        row = conn.execute("""
            SELECT * FROM historial_importaciones
            WHERE hash_archivo = ? AND (importados > 0 OR actualizados > 0)
            ORDER BY id DESC LIMIT 1
        """, (hash_archivo,)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


def registrar_historial_importacion(usuario, archivo, formato, hash_archivo,
                                    total_filas, importados, actualizados, omitidos,
                                    errores, detalle_errores=""):
    """Guarda el registro de auditoría de una importación realizada."""
    conn = get_connection()
    try:
        conn.execute("""
            INSERT INTO historial_importaciones
            (usuario, archivo, formato, hash_archivo, total_filas,
             importados, actualizados, omitidos, errores, detalle_errores)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            usuario, archivo, formato, hash_archivo,
            int(total_filas), int(importados), int(actualizados),
            int(omitidos), int(errores), detalle_errores
        ))
        conn.commit()
        return True
    except Exception as e:
        conn.rollback()
        print(f"Error registrando historial de importación: {e}")
        return False
    finally:
        conn.close()


def obtener_historial_importaciones(limite=100):
    """Lista el historial reciente de importaciones."""
    conn = get_connection()
    try:
        rows = conn.execute("""
            SELECT * FROM historial_importaciones
            ORDER BY id DESC
            LIMIT ?
        """, (int(limite),)).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()
