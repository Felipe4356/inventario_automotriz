"""
Módulo de Generación y Exportación de Comprobantes PDF
Para el Sistema de Inventario Automotriz y Clientes.
Diseño formal y ejecutivo en tamaño A4 con fondo blanco y estilo comercial.
"""
import os
import datetime
import matplotlib
matplotlib.use("Agg")  # Backend sin interfaz gráfica
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle
from matplotlib.backends.backend_pdf import PdfPages


def formatear_moneda(valor, incluir_clp=False):
    """Formatea un monto en Pesos Chilenos (CLP): '$1.350' o '$1.350 CLP'."""
    try:
        v = int(round(float(valor)))
    except (ValueError, TypeError):
        v = 0
    signo = "-" if v < 0 else ""
    cuerpo = f"{abs(v):,}".replace(",", ".")
    res = f"{signo}${cuerpo}"
    return f"{res} CLP" if incluir_clp else res


def to_dict(obj):
    """Convierte sqlite3.Row o dict a diccionario estándar de Python."""
    if obj is None:
        return {}
    if isinstance(obj, dict):
        return obj
    try:
        return dict(obj)
    except Exception:
        return obj


def generar_pdf_comprobante(cliente, items, filepath, icon_path=None):
    """
    Genera un documento PDF formal y comercial con los datos del cliente,
    la lista de productos adquiridos/registrados y los totales correspondientes.

    :param cliente: dict o sqlite3.Row con keys ('id', 'nombre', 'telefono', 'email', 'direccion')
    :param items: lista de dicts o sqlite3.Row de productos en el carrito
    :param filepath: ruta destino para guardar el archivo PDF
    :param icon_path: parámetro preservado por compatibilidad (no dibuja franja oscura)
    :return: (bool, str) -> (Éxito, Mensaje descriptivo)
    """
    if not cliente:
        return False, "No se ha seleccionado ningún cliente."
    if not items:
        return False, "El cliente no tiene productos registrados en su carrito."

    cliente = to_dict(cliente)
    items = [to_dict(it) for it in items]

    try:
        total_unidades = sum(int(it.get("cantidad", 0)) for it in items)
        total_monto = sum(float(it.get("subtotal", 0.0)) for it in items)
        total_items = len(items)

        # Paginación: cálculo de páginas (12 ítems en la primera, 16 en siguientes)
        items_por_pagina = 12
        paginas_items = [items[i:i + items_por_pagina] for i in range(0, len(items), items_por_pagina)]
        total_paginas = len(paginas_items)

        now = datetime.datetime.now()
        folio = f"AUT-{now.strftime('%Y%m%d')}-{cliente.get('id', 0):03d}"
        fecha_str = now.strftime("%d/%m/%Y %H:%M")

        with PdfPages(filepath) as pdf:
            for num_pag, grupo in enumerate(paginas_items, start=1):
                fig = plt.figure(figsize=(8.27, 11.69), dpi=150)  # Dimensiones A4 estándar (210 x 297 mm)
                ax = fig.add_axes([0, 0, 1, 1])
                ax.set_axis_off()
                ax.set_xlim(0, 100)
                ax.set_ylim(0, 141.4)

                # ── 1. Encabezado de la lista ──
                ax.text(6.0, 134.0, "LISTA DEL CLIENTE",
                        fontsize=17, fontweight="bold", color="#0f172a", va="center")
                ax.text(6.0, 129.0, "Productos seleccionados y total estimado (Moneda: CLP)",
                        fontsize=9.0, color="#475569", va="center")

                # Cuadro formal de Folio y Fecha a la derecha (Estilo Factura Comercial)
                ax.add_patch(Rectangle((60, 124.0), 34, 13.0, facecolor="#ffffff",
                                       edgecolor="#334155", linewidth=1.2))
                ax.text(77.0, 133.5, "COMPROBANTE DE COMPRA",
                        fontsize=7.5, fontweight="bold", color="#475569", ha="center", va="center")
                ax.text(77.0, 129.5, f"FOLIO: {folio}",
                        fontsize=10.0, fontweight="bold", color="#0f172a", ha="center", va="center")
                ax.text(77.0, 126.0, f"Emisión: {fecha_str}",
                        fontsize=7.5, color="#64748b", ha="center", va="center")

                # Línea divisoria superior formal
                ax.plot([6, 94], [121.5, 121.5], color="#334155", linewidth=1.0)

                # ── 2. Información del Cliente (Solo en la primera página) ──
                if num_pag == 1:
                    ax.add_patch(Rectangle((6, 103.0), 88, 16.0, facecolor="#f8fafc",
                                           edgecolor="#cbd5e1", linewidth=0.8))
                    # Barra superior de la tarjeta de cliente
                    ax.add_patch(Rectangle((6, 115.5), 88, 3.5, facecolor="#f1f5f9",
                                           edgecolor="#cbd5e1", linewidth=0.8))
                    ax.text(8.0, 117.2, "INFORMACIÓN DEL CLIENTE",
                            fontsize=8.0, fontweight="bold", color="#1e293b", va="center")
                    ax.text(92.0, 117.2, f"ID CLIENTE: #{cliente.get('id', '—')}",
                            fontsize=8.0, fontweight="bold", color="#475569", ha="right", va="center")

                    # Contenido del cliente
                    cli_nombre = str(cliente.get("nombre", "Sin nombre")).strip()
                    cli_tel = str(cliente.get("telefono", "—")).strip() or "—"
                    cli_email = str(cliente.get("email", "—")).strip() or "—"
                    cli_dir = str(cliente.get("direccion", "—")).strip() or "—"

                    ax.text(8.0, 111.5, f"Cliente / Razón Social:  {cli_nombre}",
                            fontsize=8.5, fontweight="bold", color="#0f172a", va="center")
                    ax.text(54.0, 111.5, f"Teléfono:  {cli_tel}",
                            fontsize=8.0, color="#334155", va="center")

                    dir_display = (cli_dir[:48] + "...") if len(cli_dir) > 48 else cli_dir
                    ax.text(8.0, 106.5, f"Dirección:  {dir_display}",
                            fontsize=8.0, color="#334155", va="center")
                    ax.text(54.0, 106.5, f"Email:  {cli_email}",
                            fontsize=8.0, color="#334155", va="center")

                    y_tabla_inicio = 97.0
                else:
                    # En páginas posteriores la tabla arranca más arriba
                    ax.text(6.0, 122.0, f"Continuación de productos - Folio {folio}",
                            fontsize=8.5, color="#475569", va="center")
                    y_tabla_inicio = 117.0

                # ── 3. Encabezado de la Tabla de Productos ──
                # Columnas: (x_start, width, align, label)
                cols_def = [
                    (6.0, 5.0, "center", "N°"),
                    (11.0, 14.0, "center", "Código"),
                    (25.0, 27.0, "left", "Descripción del Repuesto"),
                    (52.0, 10.0, "center", "Marca"),
                    (62.0, 6.0, "center", "Cant."),
                    (68.0, 13.0, "right", "P. Unit. (CLP)"),
                    (81.0, 13.0, "right", "Subtotal (CLP)"),
                ]

                # Cabecera formal con fondo gris claro y borde superior/inferior
                ax.add_patch(Rectangle((6, y_tabla_inicio - 5.0), 88, 5.0,
                                       facecolor="#f1f5f9", edgecolor="#475569", linewidth=0.8))
                for col_x, col_w, col_align, col_label in cols_def:
                    if col_align == "center":
                        pos_x = col_x + col_w / 2.0
                    elif col_align == "right":
                        pos_x = col_x + col_w - 1.0
                    else:
                        pos_x = col_x + 1.0
                    ax.text(pos_x, y_tabla_inicio - 2.5, col_label,
                            fontsize=8.0, fontweight="bold", color="#0f172a",
                            ha=col_align, va="center")

                # ── 4. Filas de la Tabla ──
                row_h = 5.0
                current_y = y_tabla_inicio - 5.0

                start_idx = (num_pag - 1) * items_por_pagina
                for idx, prod in enumerate(grupo, start=start_idx + 1):
                    current_y -= row_h
                    bg_color = "#ffffff" if (idx % 2 == 1) else "#f8fafc"
                    ax.add_patch(Rectangle((6, current_y), 88, row_h,
                                           facecolor=bg_color, edgecolor="#e2e8f0", linewidth=0.5))

                    codigo = str(prod.get("codigo_producto", prod.get("codigo", "—"))).strip()
                    nombre = str(prod.get("nombre_producto", prod.get("nombre", "—"))).strip()
                    marca = str(prod.get("modelo_producto", prod.get("modelo", "—"))).strip() or "—"
                    cant = int(prod.get("cantidad", 1))
                    precio = float(prod.get("precio_unitario", prod.get("precio", 0.0)))
                    subtotal = float(prod.get("subtotal", cant * precio))

                    # Truncar textos largos para que quepan estéticamente
                    nombre_disp = (nombre[:24] + "...") if len(nombre) > 24 else nombre
                    marca_disp = (marca[:9] + "...") if len(marca) > 9 else marca
                    cod_disp = (codigo[:12] + "...") if len(codigo) > 12 else codigo

                    row_vals = [
                        (6.0, 5.0, "center", str(idx)),
                        (11.0, 14.0, "center", cod_disp),
                        (25.0, 27.0, "left", nombre_disp),
                        (52.0, 10.0, "center", marca_disp),
                        (62.0, 6.0, "center", str(cant)),
                        (68.0, 13.0, "right", formatear_moneda(precio)),
                        (81.0, 13.0, "right", formatear_moneda(subtotal)),
                    ]

                    for col_x, col_w, col_align, val_str in row_vals:
                        if col_align == "center":
                            pos_x = col_x + col_w / 2.0
                        elif col_align == "right":
                            pos_x = col_x + col_w - 1.0
                        else:
                            pos_x = col_x + 1.0
                        ax.text(pos_x, current_y + row_h / 2.0, val_str,
                                fontsize=8.0, color="#1e293b",
                                ha=col_align, va="center")

                # ── 5. Tarjeta de Totales (En la última página) ──
                if num_pag == total_paginas:
                    y_total_box = max(current_y - 17.0, 16.0)

                    # Cuadro formal de totales
                    ax.add_patch(Rectangle((48, y_total_box), 46, 14,
                                           facecolor="#f8fafc", edgecolor="#cbd5e1", linewidth=0.8))

                    # Línea resumen items/unidades
                    ax.text(50.0, y_total_box + 10.5,
                            f"Total Artículos: {total_items}  ({total_unidades} unidades)",
                            fontsize=8.0, color="#475569", va="center")

                    # Separador interno
                    ax.plot([48, 94], [y_total_box + 7.5, y_total_box + 7.5], color="#cbd5e1", linewidth=0.8)

                    # Línea de Total formal en texto oscuro
                    ax.text(50.0, y_total_box + 3.8, "TOTAL (CLP):",
                            fontsize=9.5, fontweight="bold", color="#0f172a", va="center")
                    ax.text(92.0, y_total_box + 3.8, formatear_moneda(total_monto, incluir_clp=True),
                            fontsize=11.5, fontweight="bold", color="#0f172a", ha="right", va="center")

                # ── 6. Pie de Página Formal ──
                ax.plot([6, 94], [9.0, 9.0], color="#cbd5e1", linewidth=0.8)
                ax.text(6.0, 6.0, "Documento emitido electrónicamente • Valores en Pesos Chilenos (CLP) • Sistema de Inventario Automotriz",
                        fontsize=7.0, color="#64748b", va="center")
                ax.text(94.0, 6.0, f"Página {num_pag} de {total_paginas}",
                        fontsize=7.5, color="#64748b", ha="right", va="center")

                pdf.savefig(fig)
                plt.close(fig)

        return True, f"Documento PDF generado con éxito en:\n{filepath}"

    except Exception as e:
        import traceback
        traceback.print_exc()
        return False, f"Ocurrió un error al generar el PDF: {e}"
