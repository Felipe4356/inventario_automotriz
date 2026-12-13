# Sistema de Inventario Automotriz

Aplicación de escritorio para Windows orientada a la gestión de repuestos automotrices, control de stock, registro de clientes y armado de listas de compra en Pesos Chilenos (CLP). Funciona de forma local con SQLite y está optimizada para equipos desde 4 GB de RAM.

---

## Descripción del proyecto

Este programa permite administrar el inventario y los pedidos de un taller o tienda de repuestos sin necesidad de conexión a internet:

- Control del catálogo de repuestos (código, nombre, detalle, marca, fotografía, ubicación física, costo neto, porcentaje de ganancia y precio de venta calculado en CLP).
- Alertas de productos agotados o con stock bajo y reposición rápida de unidades.
- Registro de clientes y armado de listas de productos con descuento automático de stock.
- Exportación de listas por cliente a documento PDF tamaño A4.
- Importación masiva desde archivos Excel (`.xlsx` y `.xls`), CSV, JSON y XML con detección de columnas, vista previa, validaciones, control de duplicados e historial.
- Creación y restauración de copias de seguridad completas (`.zip`) de la base de datos y fotografías.

---

## Requisitos

- **Sistema operativo:** Windows 10 o 11 (compatible con equipos de 4 GB de RAM en adelante).
- **Python:** 3.10 o superior (incluyendo `tkinter`, que viene incluido en el instalador oficial de Python para Windows).
- **Dependencias:**
  - `pillow`: carga y redimensionado de imágenes e iconos.
  - `matplotlib`: generación de documentos PDF.
  - `openpyxl`: lectura de archivos Excel modernos (`.xlsx`).
  - `xlrd`: lectura de archivos Excel antiguos (`.xls`).
  - `pyinstaller` *(opcional)*: solo si se desea compilar el ejecutable `.exe`.

---

## Instalación

### 1. Descargar el proyecto

```bash
git clone <URL_DEL_REPOSITORIO>
cd inventario
```

### 2. Instalar Python

Descarga Python desde [python.org](https://www.python.org/downloads/). Durante la instalación marca la opción **"Add python.exe to PATH"** y asegúrate de incluir **tcl/tk and IDLE**.

### 3. Instalar las dependencias

Instala las librerías necesarias en el Python del sistema (para que el acceso directo las encuentre al iniciar sin consola):

```powershell
pip install pillow matplotlib openpyxl xlrd
```

---

## Cómo abrir el programa

Este programa está pensado para ejecutarse directamente con doble clic desde su acceso directo, sin mostrar ventana de consola (`CMD`):

1. **Crear acceso directo en el Escritorio (recomendado):**
   Haz doble clic una vez en [Crear_Acceso_Directo.bat](Crear_Acceso_Directo.bat). Se creará el acceso directo `Inventario Automotriz` con su icono ([icon.ico](icon.ico)) en el Escritorio; luego basta con abrirlo desde ahí con doble clic.
2. **Abrir desde esta carpeta sin consola:**
   Haz doble clic en [Inventario Automotriz.vbs](Inventario%20Automotriz.vbs) o en [Inventario Automotriz.bat](Inventario%20Automotriz.bat).
3. **Compilar un ejecutable independiente (opcional):**
   Ejecuta [Compilar_a_EXE.bat](Compilar_a_EXE.bat) para generar `dist\Inventario Automotriz.exe` con el icono incrustado y apertura directa sin depender de Python instalado en otros equipos.

---

## Funcionalidades principales

### 1. Inventario Automotriz e Importación Masiva
- Registro de repuestos con Código, Nombre, Detalle, Marca, Cantidad, Ubicación, Precio Neto (CLP), `% Ganancia` y cálculo automático de Ganancia y Precio de Venta en CLP.
- Carga y vista previa de fotografía del repuesto, más ficha de detalle ampliada al hacer doble clic o desde **Ver Ficha de Detalle**.
- Filtros rápidos de stock (*Todos*, *Sin Stock*, *Poco Stock*) con indicadores visuales en la tabla.
- **Importación multiformato e historial:**
  - Compatible con `.xlsx`, `.xls`, `.csv`, `.json` y `.xml`.
  - Detección automática de columnas (sin distinguir mayúsculas, acentos ni espacios) y asignación manual o descarte de columnas.
  - Lectura correcta de celdas con formato porcentaje en Excel (por ejemplo `30%`).
  - Vista previa con contadores, validación de campos obligatorios y precios CLP, marcado para revisión cuando un archivo incluye solo Precio de Venta, confirmación o edición de ubicaciones nuevas, control explícito de duplicados (nunca sobrescribe sin autorización), detección de archivos ya importados y registro en historial.

### 2. Reposición de Stock
- Botón superior de alerta que indica la cantidad de productos sin stock o con stock bajo y lleva directamente a esta pestaña.
- Tarjetas de resumen y filtros configurables por umbral (`0`, `<= 3`, `<= 5`, `<= 10`, `<= 25` o todos).
- Reposición rápida de unidades mediante doble clic o el botón **Reponer Stock**.

### 3. Clientes
- Registro, búsqueda, edición y eliminación segura de clientes (Nombre, Teléfono, Email y Dirección).

### 4. Lista del cliente y exportación a PDF
- Selección de cliente para ver y administrar los productos de su lista.
- Búsqueda por código, descuento automático de stock al agregar y devolución automática al quitar productos.
- Botón **Exportar Lista a PDF** (visible cuando el cliente tiene productos agregados) para generar un PDF tamaño A4 con los datos del cliente, el detalle de repuestos en CLP y el total estimado.

### 5. Ubicaciones y Respaldos
- Creación y eliminación de ubicaciones físicas de repuestos protegida frente a claves foráneas.
- Exportación y restauración de copias de seguridad completas en formato `.zip`.

---

## Estructura del código

| Archivo | Descripción |
| :--- | :--- |
| [main.py](main.py) | Interfaz gráfica principal en Tkinter y flujo de las pestañas. |
| [database.py](database.py) | Base de datos SQLite, operaciones CRUD, importación transaccional y respaldos `.zip`. |
| [importer.py](importer.py) | Lectores `.xlsx`, `.xls`, `.csv`, `.json` y `.xml`, detección de columnas y validaciones. |
| [import_ui.py](import_ui.py) | Asistente gráfico de importación y visor de historial. |
| [pdf_export.py](pdf_export.py) | Generación de listados por cliente en PDF (A4) y formato CLP. |
| [Compilar_a_EXE.bat](Compilar_a_EXE.bat) | Script para generar el archivo `.exe` con PyInstaller. |

---

## Almacenamiento de datos y respaldos

- Al abrir el programa desde el acceso directo o [Inventario Automotriz.vbs](Inventario%20Automotriz.vbs), la base de datos `inventario.db` y la carpeta `imagenes/` se guardan en la carpeta raíz del proyecto.
- Al usar el archivo `.exe` compilado, los datos e imágenes se almacenan en `%LOCALAPPDATA%\InventarioAutomotriz` (si existe una base previa junto al ejecutable al iniciar por primera vez, se migra automáticamente).
- Desde **Ubicaciones y Respaldos -> Copias de seguridad** se puede guardar o restaurar un `.zip` completo con la base de datos y las fotos.

---

## Cambiar el icono del programa

1. Convierte tu imagen o logotipo a formato `.ico`.
2. Reemplaza el archivo `icon.ico` en esta carpeta manteniendo el mismo nombre.
3. Si utilizas el `.exe`, vuelve a ejecutar [Compilar_a_EXE.bat](Compilar_a_EXE.bat) para incrustar el icono nuevo.
