"""Utilidades compartidas de encabezado institucional y firmas para reportes.

Centraliza la inserción del banner oficial PAE UT Apurímac y de las 4
firmas horizontales en reportes PDF (ReportLab), JPG (Pillow) y Excel (OpenPyXL).
Los cargos de entrega y devolución se asignan según el sentido del movimiento.
"""

import json
import os

from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.styles import Alignment, Border, Font, Side
from PIL import Image as PilImage
from PIL import ImageDraw, ImageFont
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import Image as RlImage
from reportlab.platypus import KeepTogether, Paragraph, Spacer, Table, TableStyle
from xml.sax.saxutils import escape as escape_xml

from config import BASE_DIR


ENCABEZADO_PAE_PATH = os.path.join(BASE_DIR, "static", "encabezado_pae.png")
CARGOS_FIRMA = (
    "JEFE DE UNIDAD TERRITORIAL",
    "ADMINISTRADORA",
    "PERSONAL DE UTI - ENTREGA",
    "PERSONA QUE RECIBE",
)


def cargos_firma_para_acta(tipo_acta="entrega"):
    """Retorna los cargos de firma en el orden de participación del acta."""
    cargos_base = CARGOS_FIRMA[:2]
    if normalizar_tipo_acta(tipo_acta) == "devolucion":
        return cargos_base + (
            "PERSONA QUE DEVUELVE",
            "PERSONAL DE UTI - RECIBE",
        )
    return CARGOS_FIRMA


def firmantes_para_acta(firmantes, tipo_acta="entrega"):
    """Ordena al trabajador y al personal de UTI según el tipo de movimiento."""
    resultado = parsear_firmantes(firmantes)
    if normalizar_tipo_acta(tipo_acta) != "devolucion":
        return resultado[:2] + [resultado[3], resultado[2]]
    return resultado


def normalizar_tipo_acta(fuente):
    """Extrae y normaliza el tipo de acta ('entrega' o 'devolucion') desde dict/request."""
    raw = ""
    if isinstance(fuente, str):
        raw = fuente
    elif hasattr(fuente, "get"):
        raw = str(fuente.get("tipo_acta") or "")
    tipo = raw.strip().lower()
    if tipo in ("devolucion", "devolución", "recepcion", "recepción"):
        return "devolucion"
    if tipo == "entrega":
        return "entrega"
    return ""


def obtener_titulo_acta(tipo_acta, default_titulo="ACTA DE ENTREGA DE BIENES PATRIMONIALES"):
    """Retorna el título oficial del acta según sea entrega o devolución."""
    tipo = normalizar_tipo_acta(tipo_acta)
    if tipo == "devolucion":
        return "ACTA DE DEVOLUCIÓN DE BIENES PATRIMONIALES"
    if tipo == "entrega":
        return "ACTA DE ENTREGA DE BIENES PATRIMONIALES"
    return default_titulo


def cargar_fuente_pil(size, bold=False):
    """Carga una fuente TrueType legible en Windows con respaldo predeterminado."""
    candidates = (
        [r"C:\Windows\Fonts\segoeuib.ttf", r"C:\Windows\Fonts\arialbd.ttf"]
        if bold
        else [r"C:\Windows\Fonts\segoeui.ttf", r"C:\Windows\Fonts\arial.ttf"]
    )
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except OSError:
                pass
    return ImageFont.load_default()


def parsear_firmantes(fuente):
    """Extrae exactamente 4 bloques de firma desde JSON, dict o request.form/args."""
    if isinstance(fuente, list):
        lista = fuente
    elif isinstance(fuente, str):
        try:
            lista = json.loads(fuente)
        except (TypeError, ValueError):
            lista = []
    elif hasattr(fuente, "get"):
        raw = fuente.get("firmantes_json") or fuente.get("firmantes")
        if isinstance(raw, list):
            lista = raw
        elif isinstance(raw, str) and raw.strip():
            try:
                lista = json.loads(raw)
            except (TypeError, ValueError):
                lista = []
        else:
            lista = [
                {
                    "nombre": str(fuente.get(f"firma_nombre_{i}") or "").strip(),
                    "dni": str(fuente.get(f"firma_dni_{i}") or "").strip(),
                }
                for i in range(1, 5)
            ]
    else:
        lista = []

    resultado = []
    for idx in range(4):
        item = lista[idx] if idx < len(lista) and isinstance(lista[idx], dict) else {}
        resultado.append({
            "nombre": str(item.get("nombre") or "").strip(),
            "dni": str(item.get("dni") or "").strip(),
        })
    return resultado


def agregar_encabezado_pae_pdf(story, usable_width):
    """Agrega la imagen de encabezado institucional al inicio de un PDF ReportLab."""
    if not os.path.exists(ENCABEZADO_PAE_PATH):
        return
    try:
        with PilImage.open(ENCABEZADO_PAE_PATH) as im:
            w, h = im.size
        ratio = (h / w) if w else 0.1
        img_h = round(usable_width * ratio, 1)
        story.append(RlImage(ENCABEZADO_PAE_PATH, width=usable_width, height=img_h))
        story.append(Spacer(1, 8))
    except Exception:
        pass


def agregar_firmas_pdf(story, firmantes, usable_width, tipo_acta="entrega"):
    """Agrega 4 post-firmas en una sola fila horizontal con cargo y espacio prudencial."""
    firmas = firmantes_para_acta(firmantes, tipo_acta)
    cargos = cargos_firma_para_acta(tipo_acta)
    styles = getSampleStyleSheet()
    sig_style = ParagraphStyle(
        "SigBlock",
        parent=styles["Normal"],
        fontSize=7.2,
        leading=9.5,
        textColor=colors.HexColor("#0f172a"),
    )

    celdas = []
    for cargo, f in zip(cargos, firmas):
        nombre = escape_xml(f["nombre"]) if f["nombre"] else "&nbsp;"
        dni = escape_xml(f["dni"]) if f["dni"] else "________"
        html = (
            "____________________________<br/>"
            f"<b>{escape_xml(cargo)}</b><br/>"
            "Apellidos y nombres:<br/>"
            f"<b>{nombre}</b><br/>"
            f"DNI N°: {dni}"
        )
        celdas.append(Paragraph(html, sig_style))

    col_w = round(usable_width / 4.0, 1)
    tabla = Table([celdas], colWidths=[col_w, col_w, col_w, col_w])
    tabla.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 24),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("LINEAFTER", (0, 0), (2, 0), 0.4, colors.HexColor("#cbd5e1")),
    ]))
    story.append(KeepTogether([Spacer(1, 14), tabla]))


def altura_encabezado_pae_jpg(target_width):
    """Calcula la altura proporcional del banner institucional para un ancho dado."""
    if not os.path.exists(ENCABEZADO_PAE_PATH):
        return 0
    try:
        with PilImage.open(ENCABEZADO_PAE_PATH) as im:
            w, h = im.size
        return max(60, int(round(target_width * (h / w)))) if w else 90
    except Exception:
        return 0


def pegar_encabezado_pae_jpg(img, target_width):
    """Pega el banner oficial en la parte superior de una imagen JPG y retorna su altura."""
    banner_h = altura_encabezado_pae_jpg(target_width)
    if banner_h <= 0:
        return 0
    try:
        with PilImage.open(ENCABEZADO_PAE_PATH) as banner:
            banner_rgb = banner.convert("RGB").resize(
                (target_width, banner_h),
                PilImage.Resampling.LANCZOS,
            )
            img.paste(banner_rgb, (0, 0))
        return banner_h
    except Exception:
        return 0


ALTURA_BLOQUE_FIRMAS_JPG = 165


def dibujar_firmas_jpg(draw, width, y_start, firmantes, tipo_acta="entrega"):
    """Dibuja 4 post-firmas horizontales pegadas al cuadro con cargo y espacio prudencial."""
    firmas = firmantes_para_acta(firmantes, tipo_acta)
    cargos = cargos_firma_para_acta(tipo_acta)
    font_label = cargar_fuente_pil(12, bold=False)
    font_name = cargar_fuente_pil(12, bold=True)
    font_cargo = cargar_fuente_pil(12, bold=True)

    col_w = width // 4
    line_y = y_start + 54

    for idx, (cargo, f) in enumerate(zip(cargos, firmas)):
        x0 = idx * col_w + 22
        x1 = (idx + 1) * col_w - 22
        if idx > 0:
            draw.line([(idx * col_w, y_start + 10), (idx * col_w, y_start + 150)], fill=(203, 213, 225), width=1)

        draw.line([(x0, line_y), (min(x0 + 235, x1), line_y)], fill=(15, 23, 42), width=2)
        draw.text((x0, line_y + 6), cargo, fill=(31, 78, 121), font=font_cargo)
        draw.text((x0, line_y + 24), "Apellidos y nombres:", fill=(51, 65, 85), font=font_label)
        nombre_txt = (f["nombre"] or " ").upper()[:32]
        draw.text((x0, line_y + 42), nombre_txt, fill=(15, 23, 42), font=font_name)
        dni_txt = f["dni"] or "________"
        draw.text((x0, line_y + 60), f"DNI N°: {dni_txt}", fill=(51, 65, 85), font=font_label)


def agregar_encabezado_pae_excel(ws, num_cols):
    """Inserta la imagen institucional en la fila 1 de una hoja OpenPyXL."""
    if not os.path.exists(ENCABEZADO_PAE_PATH):
        return 0
    try:
        with PilImage.open(ENCABEZADO_PAE_PATH) as im:
            orig_w, orig_h = im.size
        xl_img = OpenpyxlImage(ENCABEZADO_PAE_PATH)
        target_w = max(720, min(1250, num_cols * 95))
        xl_img.width = target_w
        xl_img.height = int(target_w * (orig_h / orig_w)) if orig_w else 75
        ws.add_image(xl_img, "A1")
        ws.row_dimensions[1].height = max(58, int(xl_img.height * 0.78))
        return 1
    except Exception:
        return 0


def agregar_firmas_excel(ws, start_row, num_cols, firmantes, tipo_acta="entrega"):
    """Agrega 4 bloques de post-firma horizontales pegados al cuadro con espacio prudencial."""
    firmas = firmantes_para_acta(firmantes, tipo_acta)
    cargos = cargos_firma_para_acta(tipo_acta)
    top_line = Border(top=Side(style="medium", color="0F172A"))
    font_cargo = Font(name="Calibri", size=10, bold=True, color="1F4E79")
    font_label = Font(name="Calibri", size=10, color="334155")
    font_name = Font(name="Calibri", size=10, bold=True, color="0F172A")

    # Dejar 2 filas en blanco (espacio prudencial para firma y sello)
    sig_row = start_row + 3
    ws.row_dimensions[start_row + 1].height = 22
    ws.row_dimensions[start_row + 2].height = 22

    total_cols = max(4, num_cols)
    span = max(1, total_cols // 4)

    for idx, (cargo, f) in enumerate(zip(cargos, firmas)):
        col_ini = idx * span + 1
        col_fin = (col_ini + span - 1) if idx < 3 else total_cols
        if col_fin < col_ini:
            col_fin = col_ini

        for c in range(col_ini, col_fin + 1):
            ws.cell(row=sig_row, column=c).border = top_line

        if col_fin > col_ini:
            for offset in range(4):
                ws.merge_cells(start_row=sig_row + offset, start_column=col_ini, end_row=sig_row + offset, end_column=col_fin)

        c0 = ws.cell(row=sig_row, column=col_ini, value=cargo)
        c0.font = font_cargo
        c0.alignment = Alignment(horizontal="left", vertical="center")

        c1 = ws.cell(row=sig_row + 1, column=col_ini, value="Apellidos y nombres:")
        c1.font = font_label
        c1.alignment = Alignment(horizontal="left", vertical="center")

        c2 = ws.cell(row=sig_row + 2, column=col_ini, value=(f["nombre"] or "").upper())
        c2.font = font_name
        c2.alignment = Alignment(horizontal="left", vertical="center")

        c3 = ws.cell(row=sig_row + 3, column=col_ini, value=f"DNI N°: {f['dni'] or '________'}")
        c3.font = font_label
        c3.alignment = Alignment(horizontal="left", vertical="center")
