import os
import json
import hashlib
import hmac
import ipaddress
import math
import re
import secrets
import unicodedata
import urllib.parse
import urllib.error
import urllib.request
import time
from xml.sax.saxutils import escape as escape_xml
from io import BytesIO
from datetime import datetime, date, timedelta
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, send_file, flash, jsonify, session
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import Flow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from PIL import Image, ImageDraw, ImageFont
from database import (
    get_db, init_db, get_biblioteca_db, init_biblioteca_db,
    ensure_apowerrec_schema, ensure_access_matrix_schema, normalizar_numero_celular,
    normalizar_texto_busqueda,
)
from network_inventory import (
    DEVICE_TYPES as NETWORK_DEVICE_TYPES,
    detect_local_network,
    infer_device_type,
    infer_vendor_from_mac,
    normalize_mac,
    run_speed_test,
    scan_local_network,
)
from excel_loader import importar_trabajadores_excel, formatear_solo_fecha
from equipos_loader import importar_equipos_excel
from docx_generator import rellenar_plantilla_docx, generar_informe_mensual_docx
from docx_generator import rellenar_plantilla_docx, generar_informe_mensual_docx, generar_reporte_actividades_docx
from sgd_processor import (
    procesar_sgd_excel, generar_excel_sgd, aplicar_destinatarios_ocultos,
    aplicar_umbral_antiguedad,
)
from config import GRAPHRAG_SOURCE_DIR
from analista_documental_service import (
    AnalistaDocumentalError,
    listar_mapa_documental,
    obtener_configuracion_analista,
    guardar_configuracion_analista,
    responder_pregunta_documentos,
    sincronizar_y_analizar_carpeta,
)
from report_helpers import (
    ALTURA_BLOQUE_FIRMAS_JPG,
    agregar_encabezado_pae_excel,
    agregar_encabezado_pae_pdf,
    agregar_firmas_excel,
    agregar_firmas_pdf,
    altura_encabezado_pae_jpg,
    dibujar_firmas_jpg,
    normalizar_tipo_acta,
    obtener_titulo_acta,
    parsear_firmantes,
    pegar_encabezado_pae_jpg,
)
from cpanel_helpers import (
    APARIENCIA_DEFECTO,
    ICONOS_CPANEL,
    MODULOS_DEFECTO,
    guardar_config_cpanel,
    obtener_config_cpanel,
    restaurar_config_cpanel,
)
from so_helpers import (
    EDICIONES_SO,
    ESTADOS_BACKUP,
    ESTADOS_LICENCIA,
    MODALIDADES_TRABAJO,
    SISTEMAS_OPERATIVOS,
    TIPOS_BACKUP,
    TIPOS_EQUIPO_SO,
    VERSIONES_OFFICE,
    asegurar_tarea_mensual_backup_nas,
    ensure_so_schema,
    obtener_alerta_backup_nas,
    obtener_config_backup_mensual,
)
from accesos_helpers import (
    COMITES_COMPRA,
    calcular_acceso_sgd,
    ensure_accesos_schema,
)
from graph_rag import (
    GraphRAGError,
    analyze_document_content as graph_rag_analyze_document_content,
    answer_question as graph_rag_answer_question,
    check_services as graph_rag_check_services,
    get_document_content as graph_rag_get_document_content,
    list_graph_data as graph_rag_list_data,
    process_source_documents as graph_rag_process_documents,
)

app = Flask(__name__)
app.config["TEMPLATES_AUTO_RELOAD"] = True
PRODUCTION_MODE = os.environ.get("SISGEMOSI_ENV", "development").lower() == "production"
secret_key = os.environ.get("SISGEMOSI_SECRET_KEY")
SISGEMOSI_SECRET_KEY_CONFIGURED = bool(secret_key)
if PRODUCTION_MODE and not secret_key:
    raise RuntimeError("Defina SISGEMOSI_SECRET_KEY antes de iniciar en producción.")
app.secret_key = secret_key or "sisgemosi_dev_secret_key_default_2026_fixed"
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=PRODUCTION_MODE,
    MAX_CONTENT_LENGTH=32 * 1024 * 1024,
)

UPLOAD_FOLDER = "uploads"
ACTAS_FOLDER = "actas_generadas"
PLANTILLAS_FOLDER = "plantillas"
SGD_FOLDER = "uploads_sgd"
DOCUMENTOS_FOLDER = "uploads_documentos"
CONTRATOS_FOLDER = os.path.join(UPLOAD_FOLDER, "contratos")
BIBLIOTECA_FOLDER = os.path.join(UPLOAD_FOLDER, "biblioteca")
RESOLUCIONES_COMITES_FOLDER = os.path.join(UPLOAD_FOLDER, "resoluciones_comites")
def guardar_archivo_subido(archivo, carpeta, extensiones_permitidas):
    nombre_original = secure_filename(archivo.filename or "")
    extension = os.path.splitext(nombre_original)[1].lower()
    if not nombre_original or extension not in extensiones_permitidas:
        raise ValueError("El tipo de archivo no está permitido.")
    os.makedirs(carpeta, exist_ok=True)
    nombre_guardado = f"{secrets.token_hex(16)}{extension}"
    ruta = os.path.join(carpeta, nombre_guardado)
    archivo.save(ruta)
    return ruta, archivo.filename

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(ACTAS_FOLDER, exist_ok=True)
os.makedirs(PLANTILLAS_FOLDER, exist_ok=True)
os.makedirs(SGD_FOLDER, exist_ok=True)
os.makedirs(DOCUMENTOS_FOLDER, exist_ok=True)
os.makedirs(CONTRATOS_FOLDER, exist_ok=True)
os.makedirs(BIBLIOTECA_FOLDER, exist_ok=True)

def hash_pass(p):
    """Genera hash seguro con PBKDF2 (werkzeug) en vez de SHA-256 plano."""
    return generate_password_hash(p)

def _legacy_sha256(p):
    """Hash SHA-256 antiguo para compatibilidad con contraseñas existentes."""
    return hashlib.sha256(p.encode()).hexdigest()

def generar_credencial_trabajador(nombres, apellido_paterno, apellido_materno):
    def limpio(valor):
        texto = unicodedata.normalize("NFKD", valor or "").encode("ascii", "ignore").decode("ascii")
        return re.sub(r"[^A-Z]", "", texto.upper())

    nombres_limpios = limpio(nombres)
    paterno_limpio = limpio(apellido_paterno)
    materno_limpio = limpio(apellido_materno)
    return f"{nombres_limpios[:1]}{paterno_limpio}{materno_limpio[:1]}"


def buscar_trabajador_con_celular(cursor, numero, trabajador_id_excluir=None):
    celular_normalizado = normalizar_numero_celular(numero)
    if not celular_normalizado:
        return None

    consulta = """
        SELECT id, dni, nombres, apellido_paterno, apellido_materno
        FROM trabajadores
        WHERE celular_institucional_normalizado = ? AND activo = 1
    """
    parametros = [celular_normalizado]
    if trabajador_id_excluir is not None:
        consulta += " AND id != ?"
        parametros.append(trabajador_id_excluir)
    return cursor.execute(consulta, parametros).fetchone()


def celular_ya_registrado_en_otro_equipo(cursor, numero, equipo_id_excluir=None):
    celular_normalizado = normalizar_numero_celular(numero)
    if not celular_normalizado:
        return False

    consulta = "SELECT celular_institucional FROM equipos WHERE categoria = 'MOVILES'"
    parametros = []
    if equipo_id_excluir is not None:
        consulta += " AND id != ?"
        parametros.append(equipo_id_excluir)
    return any(
        normalizar_numero_celular(fila["celular_institucional"]) == celular_normalizado
        for fila in cursor.execute(consulta, parametros).fetchall()
    )


def normalizar_identificador_equipo(identificador):
    return re.sub(r"[^A-Z0-9]", "", str(identificador or "").upper())


def buscar_movil_con_imei(cursor, imei, equipo_id_excluir=None, codigo=None):
    imei_normalizado = normalizar_identificador_equipo(imei)
    codigo_normalizado = normalizar_identificador_equipo(codigo)
    if not imei_normalizado and not codigo_normalizado:
        return None

    consulta = """
        SELECT id, categoria, codigo_margesi, codigo_interno, descripcion,
               serie_medidas, numero_serie
        FROM equipos
    """
    parametros = []
    if equipo_id_excluir is not None:
        consulta += " AND id != ?"
        parametros.append(equipo_id_excluir)

    for equipo in cursor.execute(consulta, parametros).fetchall():
        codigos_existentes = {
            normalizar_identificador_equipo(valor)
            for valor in (equipo["codigo_margesi"], equipo["codigo_interno"])
            if normalizar_identificador_equipo(valor)
        }
        identificadores_existentes = {
            normalizar_identificador_equipo(valor)
            for valor in (
                equipo["codigo_margesi"],
                equipo["codigo_interno"],
                equipo["serie_medidas"],
                equipo["numero_serie"],
            )
            if normalizar_identificador_equipo(valor)
        }
        if codigo_normalizado and codigo_normalizado in codigos_existentes:
            return equipo
        if equipo["categoria"] == "MOVILES" and (
            imei_normalizado in identificadores_existentes
            or codigo_normalizado in identificadores_existentes
        ):
            return equipo
    return None


def buscar_equipo_por_codigo(cursor, codigo, equipo_id_excluir=None):
    codigo_limpio = (codigo or "").strip()
    if not codigo_limpio:
        return None

    consulta = """
        SELECT id, codigo_margesi, codigo_interno, categoria, descripcion
        FROM equipos
        WHERE (
            TRIM(COALESCE(codigo_margesi, '')) = ? COLLATE NOCASE
            OR TRIM(COALESCE(codigo_interno, '')) = ? COLLATE NOCASE
        )
    """
    parametros = [codigo_limpio, codigo_limpio]
    if equipo_id_excluir is not None:
        consulta += " AND id != ?"
        parametros.append(equipo_id_excluir)
    return cursor.execute(consulta + " LIMIT 1", parametros).fetchone()


DIAS_ALERTA_CERTIFICADO = 30


def validar_dni(valor):
    dni = str(valor or "").strip()
    if not re.fullmatch(r"[0-9]{8}", dni):
        raise ValueError("El DNI debe contener exactamente 8 números.")
    return dni


def validar_id_formulario(valor, etiqueta):
    texto = str(valor or "").strip()
    if not re.fullmatch(r"[0-9]{1,10}", texto) or int(texto) <= 0:
        raise ValueError(f"El identificador de {etiqueta} no es válido.")
    return int(texto)


def validar_documento_numerico(valor):
    documento = str(valor or "").strip()
    if not re.fullmatch(r"[0-9]{1,30}", documento):
        raise ValueError("El DNI/documento debe contener solo números (máximo 30 dígitos).")
    return documento


def validar_numero_contacto(valor, etiqueta):
    numero = str(valor or "").strip()
    if numero and not re.fullmatch(r"[0-9]{1,15}", numero):
        raise ValueError(f"{etiqueta} debe contener solo números (máximo 15 dígitos).")
    return numero


def validar_correo(valor, etiqueta):
    correo = str(valor or "").strip()
    if correo and (
        len(correo) > 254
        or not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", correo)
    ):
        raise ValueError(f"{etiqueta} no tiene un formato válido.")
    return correo


def validar_fecha_formulario(valor, etiqueta, obligatoria=False):
    texto = str(valor or "").strip()
    if not texto:
        if obligatoria:
            raise ValueError(f"Debe ingresar {etiqueta}.")
        return ""
    if not re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", texto):
        raise ValueError(f"{etiqueta} no es válida. Seleccione una fecha del calendario.")
    try:
        return date.fromisoformat(texto).isoformat()
    except ValueError as error:
        raise ValueError(f"{etiqueta} no es una fecha real.") from error


def validar_hora_formulario(valor, etiqueta):
    texto = str(valor or "").strip()
    if texto and not re.fullmatch(r"(?:[01][0-9]|2[0-3]):[0-5][0-9]", texto):
        raise ValueError(f"{etiqueta} debe tener el formato HH:MM.")
    return texto


def validar_rango_fechas(desde, hasta, etiqueta="periodo"):
    desde_validada = validar_fecha_formulario(desde, f"la fecha inicial de {etiqueta}")
    hasta_validada = validar_fecha_formulario(hasta, f"la fecha final de {etiqueta}")
    if desde_validada and hasta_validada and hasta_validada < desde_validada:
        raise ValueError(f"La fecha final de {etiqueta} no puede ser anterior a la inicial.")
    return desde_validada, hasta_validada


def validar_campos_actividad(titulo, descripcion, categoria, area, prioridad, estado):
    categorias = {
        "HARDWARE", "SOFTWARE", "REDES", "TOKENS", "EQUIPOS MOVILES",
        "CAPACITACION", "GRABAR SESION", "TRAMITE UTI", "SOPORTE TECNICO",
    }
    if not titulo or len(titulo) > 300:
        raise ValueError("El título es obligatorio y no puede superar los 300 caracteres.")
    if len(descripcion) > 5000 or len(area) > 200:
        raise ValueError("La descripción o el área solicitante superan la longitud permitida.")
    if categoria not in categorias:
        raise ValueError("La categoría de actividad no es válida.")
    if prioridad not in {"ALTA", "MEDIA", "BAJA"}:
        raise ValueError("La prioridad seleccionada no es válida.")
    if estado not in {"PENDIENTE", "EN PROGRESO", "COMPLETADA"}:
        raise ValueError("El estado seleccionado no es válido.")


def es_solicitud_certificado_digital(categoria):
    return categoria == "TOKENS"


def normalizar_encabezado_certificado(valor):
    texto = unicodedata.normalize("NFKD", str(valor or ""))
    texto = "".join(caracter for caracter in texto if not unicodedata.combining(caracter))
    return re.sub(r"[^a-z0-9]+", "_", texto.lower()).strip("_")


def fecha_certificado_iso(valor):
    if valor is None or str(valor).strip() == "":
        raise ValueError("Falta una fecha obligatoria.")
    if isinstance(valor, datetime):
        return valor.date().isoformat()
    if isinstance(valor, date):
        return valor.isoformat()
    if isinstance(valor, (int, float)):
        try:
            return openpyxl.utils.datetime.from_excel(valor).date().isoformat()
        except (TypeError, ValueError, OverflowError) as error:
            raise ValueError("La fecha del certificado no es válida.") from error

    texto = str(valor).strip()
    for formato in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(texto, formato).date().isoformat()
        except ValueError:
            continue
    raise ValueError(f"Fecha inválida: {texto}. Use YYYY-MM-DD o DD/MM/YYYY.")


def datos_titular_tercero(formulario):
    datos = {
        "dni": validar_documento_numerico(formulario.get("titular_dni", formulario.get("dni"))),
        "apellido_paterno": str(
            formulario.get("titular_apellido_paterno", formulario.get("apellido_paterno", "")) or ""
        ).strip(),
        "apellido_materno": str(
            formulario.get("titular_apellido_materno", formulario.get("apellido_materno", "")) or ""
        ).strip(),
        "nombres": str(
            formulario.get("titular_nombres", formulario.get("nombres", "")) or ""
        ).strip(),
        "cargo": str(
            formulario.get("titular_cargo", formulario.get("cargo", "")) or ""
        ).strip(),
        "oficina": str(
            formulario.get("titular_oficina", formulario.get("oficina", "")) or ""
        ).strip(),
        "correo": str(
            formulario.get("titular_correo", formulario.get("correo", "")) or ""
        ).strip(),
    }
    if not all(datos[campo] for campo in (
        "dni", "apellido_paterno", "apellido_materno", "nombres"
    )):
        raise ValueError(
            "Para registrar a un tercero, complete su documento, nombres y ambos apellidos."
        )
    limites = {
        "apellido_paterno": 100,
        "apellido_materno": 100,
        "nombres": 120,
        "cargo": 150,
        "oficina": 150,
        "correo": 254,
    }
    if any(len(datos[campo]) > limite for campo, limite in limites.items()):
        raise ValueError("Los datos del tercero superan la longitud permitida.")
    datos["correo"] = validar_correo(datos["correo"], "El correo del titular")
    return datos


GESTORA_COMPRAS_CARGO_FILTROS = ("%SUPERVISOR%COMPRA%", "%GESTOR%COMPRA%")


def obtener_gestoras_compras(cursor):
    return cursor.execute("""
        SELECT id, nombres, apellido_paterno, apellido_materno, cargo
        FROM trabajadores
        WHERE activo = 1
          AND (
              UPPER(COALESCE(cargo, '')) LIKE ?
              OR UPPER(COALESCE(cargo, '')) LIKE ?
          )
        ORDER BY apellido_paterno COLLATE NOCASE, nombres COLLATE NOCASE
    """, GESTORA_COMPRAS_CARGO_FILTROS).fetchall()


def datos_certificado_desde_formulario(formulario, cursor=None, exigir_titular=False):
    titular_formulario = normalizar_encabezado_certificado(
        formulario.get("tipo_titular", "")
    )
    tipos_titular = {
        "personal": "PERSONAL",
        "trabajador": "PERSONAL",
        "tercero": "TERCERO",
        "externo": "TERCERO",
        "titular_tercero": "TERCERO",
        "comite": "COMITE",
        "miembro_del_comite": "COMITE",
        "comite_de_gestion_de_compras": "COMITE",
        "registro_previo": "",
    }
    tipo_titular = tipos_titular.get(titular_formulario, titular_formulario.upper())
    if exigir_titular and tipo_titular not in {"PERSONAL", "TERCERO", "COMITE"}:
        raise ValueError("Indique si el titular es personal, tercero o miembro del comité.")
    trabajador = None
    if tipo_titular == "PERSONAL":
        if cursor is None:
            raise ValueError("No se pudo consultar el padrón actualizado de personal.")
        personal_id = formulario.get("personal_id", "").strip()
        if personal_id:
            if not re.fullmatch(r"[0-9]+", personal_id):
                raise ValueError("Seleccione un trabajador válido del padrón.")
            trabajador = cursor.execute(
                "SELECT * FROM trabajadores WHERE id = ? AND activo = 1",
                (int(personal_id),),
            ).fetchone()
        else:
            dni = validar_documento_numerico(formulario.get("dni"))
            trabajador = cursor.execute(
                "SELECT * FROM trabajadores WHERE dni = ? AND activo = 1", (dni,)
            ).fetchone()
        if not trabajador:
            raise ValueError("Seleccione un trabajador activo del padrón actualizado.")
    elif tipo_titular == "TERCERO":
        tercero = datos_titular_tercero(formulario)
    elif tipo_titular not in ("", "COMITE"):
        raise ValueError("Seleccione personal del padrón, tercero o miembro del comité.")

    if trabajador:
        dni = trabajador["dni"]
        apellido_paterno = trabajador["apellido_paterno"]
        apellido_materno = trabajador["apellido_materno"]
        nombres = trabajador["nombres"]
        cargo = trabajador["cargo"] or ""
        correo = trabajador["correo_institucional"] or trabajador["correo_personal"] or ""
        trabajador_id = trabajador["id"]
    elif tipo_titular == "TERCERO":
        dni = tercero["dni"]
        apellido_paterno = tercero["apellido_paterno"]
        apellido_materno = tercero["apellido_materno"]
        nombres = tercero["nombres"]
        cargo = tercero["cargo"]
        correo = tercero["correo"]
        trabajador_id = None
    else:
        dni = validar_documento_numerico(formulario.get("dni"))
        apellido_paterno = formulario.get("apellido_paterno", "").strip()
        apellido_materno = formulario.get("apellido_materno", "").strip()
        nombres = formulario.get("nombres", "").strip()
        cargo = formulario.get("cargo", "").strip()
        correo = formulario.get("correo", "").strip()
        trabajador_id = None

    datos = {
        "dni": dni,
        "apellido_paterno": apellido_paterno,
        "apellido_materno": apellido_materno,
        "nombres": nombres,
        "cargo": cargo,
        "oficina": formulario.get("oficina", "").strip(),
        "correo": correo,
        "tipo_certificado": formulario.get("tipo_certificado", "").strip().upper(),
        "numero_serie": formulario.get("numero_serie", "").strip(),
        "nombre_host": formulario.get("nombre_host", "").strip(),
        "numero_acta_entrega": formulario.get("numero_acta_entrega", "").strip(),
        "gestora_compras_id": None,
        "titular_tipo": tipo_titular or "REGISTRO_PREVIO",
        "trabajador_id": trabajador_id,
        "numero_resolucion": formulario.get("numero_resolucion", "").strip(),
        "fecha_inicio": validar_fecha_formulario(
            formulario.get("fecha_inicio"), "la fecha de inicio", obligatoria=True
        ),
        "fecha_caducidad": validar_fecha_formulario(
            formulario.get("fecha_caducidad"), "la fecha de caducidad", obligatoria=True
        ),
    }
    obligatorios = (
        "dni", "apellido_paterno", "apellido_materno", "nombres", "tipo_certificado"
    )
    if any(not datos[campo] for campo in obligatorios):
        raise ValueError("Complete el DNI/documento, nombres, ambos apellidos y tipo de certificado.")
    tipo_certificado = normalizar_encabezado_certificado(datos["tipo_certificado"])
    tipos_certificado = {
        "token": "TOKEN",
        "certificado_digital_token": "TOKEN",
        "para_pc": "PARA PC",
        "pc": "PARA PC",
        "certificado_digital_para_pc": "PARA PC",
    }
    datos["tipo_certificado"] = tipos_certificado.get(tipo_certificado, "")
    if not datos["tipo_certificado"]:
        raise ValueError("El tipo de certificado debe ser TOKEN o PARA PC.")
    if tipo_titular == "COMITE" and not datos["numero_resolucion"]:
        raise ValueError("Ingrese el número de resolución del miembro del comité.")
    if tipo_titular == "COMITE" and not datos["cargo"]:
        raise ValueError("Ingrese el cargo del miembro del comité.")
    if datos["tipo_certificado"] == "TOKEN" and exigir_titular:
        if not re.fullmatch(r"[0-9]{3}-[0-9]{4}", datos["numero_acta_entrega"]):
            raise ValueError("Ingrese el número de acta con el formato 001-2026.")
        if not datos["numero_serie"]:
            raise ValueError("Ingrese el número de serie del token para generar el acta.")
        if not datos["cargo"]:
            raise ValueError("Ingrese el cargo del titular para generar el acta.")
        if tipo_titular in {"TERCERO", "COMITE"}:
            gestora_id = formulario.get("gestora_compras_id", "").strip()
            if not re.fullmatch(r"[0-9]+", gestora_id):
                raise ValueError("Seleccione la gestora de compras que autoriza la entrega.")
            if cursor is None or not cursor.execute("""
                SELECT id
                FROM trabajadores
                WHERE id = ? AND activo = 1
                  AND (
                      UPPER(COALESCE(cargo, '')) LIKE ?
                      OR UPPER(COALESCE(cargo, '')) LIKE ?
                  )
            """, (int(gestora_id), *GESTORA_COMPRAS_CARGO_FILTROS)).fetchone():
                raise ValueError("Seleccione una gestora de compras activa y válida.")
            datos["gestora_compras_id"] = int(gestora_id)
    limites = {
        "apellido_paterno": 100,
        "apellido_materno": 100,
        "nombres": 120,
        "cargo": 150,
        "oficina": 150,
        "correo": 254,
        "tipo_certificado": 100,
        "numero_serie": 150,
        "nombre_host": 255,
        "numero_resolucion": 100,
        "numero_acta_entrega": 8,
    }
    if any(len(datos[campo]) > limite for campo, limite in limites.items()):
        raise ValueError("Uno o más campos del certificado superan la longitud permitida.")
    datos["correo"] = validar_correo(datos["correo"], "El correo")
    if datos["fecha_caducidad"] < datos["fecha_inicio"]:
        raise ValueError("La fecha de caducidad no puede ser anterior a la fecha de inicio.")
    return datos


def buscar_certificado_duplicado(cursor, datos, certificado_id=None):
    consulta = """
        SELECT id FROM certificados_digitales
        WHERE dni = ? AND tipo_certificado = ?
          AND fecha_inicio = ? AND fecha_caducidad = ?
    """
    parametros = [
        datos["dni"], datos["tipo_certificado"],
        datos["fecha_inicio"], datos["fecha_caducidad"],
    ]
    if certificado_id is not None:
        consulta += " AND id != ?"
        parametros.append(certificado_id)
    return cursor.execute(consulta, parametros).fetchone()


def buscar_numero_acta_duplicado(cursor, numero_acta, certificado_id=None):
    consulta = """
        SELECT id FROM certificados_digitales
        WHERE numero_acta_entrega = ?
    """
    parametros = [numero_acta]
    if certificado_id is not None:
        consulta += " AND id != ?"
        parametros.append(certificado_id)
    return cursor.execute(consulta, parametros).fetchone()


def sanitizar_texto_excel(val):
    """Limpia caracteres no imprimibles, emojis o ilegales para hojas de cálculo Excel (openpyxl)."""
    if val is None:
        return ""
    return ILLEGAL_CHARACTERS_RE.sub("", str(val))

def check_pass(p, h):
    """Verifica contraseña con soporte para hashes PBKDF2 y SHA-256 legacy.
    Si el hash es legacy SHA-256, lo migra automáticamente a PBKDF2."""
    # Intentar primero con werkzeug (PBKDF2)
    if h.startswith("pbkdf2:") or h.startswith("scrypt:"):
        return check_password_hash(h, p)
    # Fallback: verificar contra SHA-256 legacy
    if _legacy_sha256(p) == h:
        return True
    return False

def obtener_token_csrf():
    if "csrf_token" not in session:
        session["csrf_token"] = secrets.token_urlsafe(32)
    return session["csrf_token"]

@app.before_request
def proteger_formularios():
    if request.method != "POST" or request.endpoint in {"static", "login", "sincronizar_grabacion_apowerrec"}:
        return None

    token_formulario = (
        request.form.get("csrf_token", "")
        or request.headers.get("X-CSRFToken", "")
        or request.headers.get("X-CSRF-Token", "")
    )
    token_sesion = session.get("csrf_token", "")
    if not token_sesion or not token_formulario or not hmac.compare_digest(token_formulario, token_sesion):
        if request.is_json or request.headers.get("X-Requested-With") == "XMLHttpRequest":
            return jsonify(error="Solicitud no válida o sesión expirada."), 400

        obtener_token_csrf()
        flash("La sesión o solicitud de formulario expiró. Por favor vuelva a enviar el formulario.", "warning")
        return redirect(request.referrer or url_for("inicio"))
    return None

@app.after_request
def agregar_cabeceras_seguridad(response):
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("X-Frame-Options", "DENY")
    response.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
    response.headers.setdefault("Permissions-Policy", "camera=(self), microphone=(), geolocation=()")
    if PRODUCTION_MODE:
        response.headers.setdefault("Strict-Transport-Security", "max-age=31536000; includeSubDomains")
    return response

def get_document_number_pattern_config():
    config = {
        "year": datetime.now().year,
        "sufijo": "VCEM-SI",
        "patron": "{tipo} N° {numero:03d}-{year}-{sufijo}"
    }

    conn = get_db()
    try:
        rows = conn.execute(
            "SELECT clave, valor FROM configuraciones_sistema WHERE clave IN (?, ?, ?)",
            ("document_number_pattern", "document_number_year", "document_number_suffix")
        ).fetchall()
        for row in rows:
            clave = row["clave"]
            valor = row["valor"]
            if clave == "document_number_pattern" and valor:
                try:
                    data = json.loads(valor)
                    if isinstance(data, dict):
                        config.update({k: v for k, v in data.items() if v not in (None, "")})
                except Exception:
                    config["patron"] = valor
            elif clave == "document_number_year" and valor:
                try:
                    config["year"] = int(valor)
                except ValueError:
                    pass
            elif clave == "document_number_suffix" and valor:
                config["sufijo"] = valor.strip() or config["sufijo"]
    finally:
        conn.close()

    return config


def guardar_document_number_pattern_config(config):
    conn = get_db()
    try:
        patron = (config.get("patron") or "{tipo} N° {numero:03d}-{year}-{sufijo}").strip()
        year = config.get("year") or datetime.now().year
        sufijo = (config.get("sufijo") or "VCEM-SI").strip()

        conn.execute(
            "INSERT INTO configuraciones_sistema (clave, valor) VALUES (?, ?) ON CONFLICT(clave) DO UPDATE SET valor = excluded.valor, actualizado_el = CURRENT_TIMESTAMP",
            ("document_number_pattern", json.dumps({"patron": patron}, ensure_ascii=False))
        )
        conn.execute(
            "INSERT INTO configuraciones_sistema (clave, valor) VALUES (?, ?) ON CONFLICT(clave) DO UPDATE SET valor = excluded.valor, actualizado_el = CURRENT_TIMESTAMP",
            ("document_number_year", str(int(year)))
        )
        conn.execute(
            "INSERT INTO configuraciones_sistema (clave, valor) VALUES (?, ?) ON CONFLICT(clave) DO UPDATE SET valor = excluded.valor, actualizado_el = CURRENT_TIMESTAMP",
            ("document_number_suffix", sufijo)
        )
        conn.commit()
    finally:
        conn.close()


def generar_numero_documento(tipo_documento, conn=None):
    tipo = (tipo_documento or "").upper().strip()
    if not tipo:
        return None

    config = get_document_number_pattern_config()
    year = int(config.get("year") or datetime.now().year)
    sufijo = str(config.get("sufijo") or "VCEM-SI")
    patron = (config.get("patron") or "{tipo} N° {numero:03d}-{year}-{sufijo}").strip()

    db_conn = conn or get_db()
    try:
        ultimo = db_conn.execute(
            "SELECT numero_ordinal FROM documentos_registrados WHERE tipo_documento = ? AND fecha_emision LIKE ? ORDER BY numero_ordinal DESC, id DESC LIMIT 1",
            (tipo, f"{year}%")
        ).fetchone()
    finally:
        if conn is None:
            db_conn.close()

    ultimo_numero = 0
    if ultimo and ultimo["numero_ordinal"]:
        ultimo_numero = int(ultimo["numero_ordinal"])

    siguiente = ultimo_numero + 1
    return patron.format(tipo=tipo, numero=siguiente, year=year, sufijo=sufijo)


def extraer_texto_archivo(ruta_archivo):
    nombre = (ruta_archivo or "").lower()
    if nombre.endswith((".txt", ".md", ".csv")):
        try:
            with open(ruta_archivo, "r", encoding="utf-8", errors="ignore") as f:
                return f.read()
        except Exception:
            return None
    return None

def limpiar_texto_documental(texto):
    """Elimina ruido repetitivo del SGD y normaliza espacios del documento."""
    if not texto:
        return ""

    patrones_ruido = (
        r"Esta es una representación impresa.*?validador\.xhtml",
        r"\"Decenio de la Igualdad de Oportunidades para Mujeres y Hombres\"",
        r"\"Año de la Esperanza y el Fortalecimiento.*?\"",
    )
    limpio = texto
    for patron in patrones_ruido:
        limpio = re.sub(patron, "", limpio, flags=re.DOTALL | re.IGNORECASE)

    limpio = re.sub(r"\n{3,}", "\n\n", limpio)
    return limpio.strip()

def analizar_con_gemini(texto_base=None, ruta_archivo=None):
    api_key = os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
    if not api_key:
        return {
            "estado": "sin_configuracion",
            "resumen": "No está configurada la clave API de Gemini. Se guardó el documento y se puede analizar cuando se configure la credencial.",
        }

    texto_final = (texto_base or "").strip()
    if ruta_archivo:
        texto_archivo = extraer_texto_archivo(ruta_archivo)
        if texto_archivo:
            texto_final = (texto_final + "\n\n" + texto_archivo).strip()

    texto_final = limpiar_texto_documental(texto_final)
    if not texto_final:
        return {
            "estado": "sin_texto",
            "resumen": "El documento no tiene texto extraíble (posiblemente es un PDF escaneado como imagen). Puedes ingresar el contenido manualmente o aplicar OCR.",
        }

    fecha_hoy = datetime.now().strftime("%d/%m/%Y")
    prompt = (
        f"Eres un analista experto en gestión documentaria de una oficina pública. Hoy es {fecha_hoy}.\n"
        "Analiza el siguiente documento administrativo (carta, oficio, memorando, informe, resolución u otro), "
        "ignorando sellos, pies de página legales y listas extensas de destinatarios en anexos.\n\n"
        "Responde en español, de forma directa y ejecutiva, usando exactamente estas 4 secciones:\n"
        "1. **De qué trata (Resumen):** 2 o 3 líneas claras con el tipo y número de documento, quién lo envía y el tema central.\n"
        "2. **Qué están tratando de hacer (Objetivo real):** Explica en lenguaje sencillo cuál es la intención práctica detrás del documento.\n"
        "3. **Qué se debe hacer (Acciones concretas):** Pasos a seguir, a quién involucra o a qué área derivar.\n"
        "4. **Datos clave y plazos:** Fechas límite, horarios, enlaces o montos. Si una fecha ya pasó respecto a hoy, indícalo claramente."
    )

    payload = {
        "contents": [{
            "parts": [
                {"text": prompt},
                {"text": f"--- CONTENIDO DEL DOCUMENTO ---\n{texto_final[:20000]}"}
            ]
        }],
        "generationConfig": {
            "temperature": 0.15,
            "maxOutputTokens": 900
        }
    }

    try:
        request_obj = urllib.request.Request(
            "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent",
            data=json.dumps(payload).encode("utf-8"),
            headers={
                "Content-Type": "application/json",
                "x-goog-api-key": api_key,
            },
            method="POST",
        )
        with urllib.request.urlopen(request_obj, timeout=20) as response:
            respuesta = json.loads(response.read().decode("utf-8"))

        candidatos = respuesta.get("candidates", [])
        if candidatos:
            partes = candidatos[0].get("content", {}).get("parts", [])
            texto_resumen = "".join(
                parte.get("text", "") for parte in partes if isinstance(parte, dict)
            ).strip()
            if texto_resumen:
                return {"estado": "ok", "resumen": texto_resumen}

        return {
            "estado": "sin_respuesta",
            "resumen": "Gemini respondió, pero no generó texto de resumen. El documento quedó registrado para revisión manual.",
        }
    except urllib.error.HTTPError as error:
        detalle = error.read().decode("utf-8", errors="ignore")
        return {
            "estado": "error_api",
            "resumen": f"Error HTTP {error.code} al consultar Gemini. El documento quedó registrado para revisión manual.",
            "detalle_tecnico": detalle[:300],
        }
    except (urllib.error.URLError, TimeoutError, json.JSONDecodeError, OSError) as error:
        return {
            "estado": "error_api",
            "resumen": "No se pudo conectar con la API de Gemini. El documento quedó registrado para revisión manual.",
            "detalle_tecnico": str(error)[:300],
        }


def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get("usuario_id"):
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated_function

def admin_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get("usuario_id") or session.get("rol") != "ADMIN":
            flash("Acceso restringido: Se requieren permisos de Administrador.", "danger")
            return redirect(request.referrer or url_for("inicio"))
        return f(*args, **kwargs)
    return decorated_function

PERMISSION_MODULES = {
    "personal": "Personal",
    "prestamos": "Préstamos",
    "bienes_patrimoniales": "Bienes Patrimoniales CAD",
    "tokens": "Gestión de certificados digitales",
    "actividades": "Actividades TI",
    "documentaria": "Gestión documentaria",
    "sgd": "Monitor SGD",
    "reportes": "Reportes",
    "biblioteca": "Biblioteca Virtual PAE",
    "cargos_asignaciones": "Cargos y sistemas asignados",
    "sistemas_operativos": "Sistemas Operativos y Office",
    "accesos_personal": "Accesos del Personal y Comités de Compra",
    "pausa_activa": "Pausa Activa",
}
PERMISSION_ACTIONS = {
    "ver": "Ver",
    "modificar": "Crear / modificar",
    "eliminar": "Eliminar",
    "reportar": "Exportar / reportar",
}

def permisos_completos():
    return {modulo: list(PERMISSION_ACTIONS) for modulo in PERMISSION_MODULES}

def permisos_desde_formulario(formulario):
    permisos = {modulo: [] for modulo in PERMISSION_MODULES}
    for valor in formulario.getlist("permiso"):
        try:
            modulo, accion = valor.split(":", 1)
        except ValueError:
            continue
        if modulo in PERMISSION_MODULES and accion in PERMISSION_ACTIONS:
            permisos[modulo].append(accion)
    return permisos

def cargar_permisos(valor):
    try:
        permisos = json.loads(valor or "{}")
        return permisos if isinstance(permisos, dict) else {}
    except (TypeError, ValueError):
        return {}

def usuario_tiene_permiso(modulo, accion):
    if session.get("rol") == "ADMIN":
        return True
    usuario_id = session.get("usuario_id")
    if not usuario_id:
        return False
    if "permisos" not in session:
        conn = get_db()
        usuario = conn.execute("SELECT permisos FROM usuarios_sistema WHERE id = ?", (usuario_id,)).fetchone()
        conn.close()
        session["permisos"] = cargar_permisos(usuario["permisos"] if usuario else "")
    permisos = session.get("permisos", {})
    return accion in permisos.get(modulo, [])

def filtro_propietario(columna="usuario_id"):
    if session.get("rol") == "ADMIN":
        return "1=1", []
    return f"{columna} = ?", [session.get("usuario_id")]

def permiso_requerido(modulo, accion):
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if not session.get("usuario_id"):
                return redirect(url_for("login"))
            if not usuario_tiene_permiso(modulo, accion):
                flash("No tiene permiso para realizar esta acción.", "danger")
                return redirect(request.referrer or url_for("inicio"))
            return f(*args, **kwargs)
        return decorated_function
    return decorator

def calcular_duracion(f_ini_str, f_fin_str=None):
    if not f_ini_str:
        return "-"
    try:
        fmt = "%Y-%m-%d %H:%M:%S" if " " in str(f_ini_str) else "%Y-%m-%d"
        dt_ini = datetime.strptime(str(f_ini_str).split(".")[0], fmt)
        
        if f_fin_str:
            fmt_fin = "%Y-%m-%d %H:%M:%S" if " " in str(f_fin_str) else "%Y-%m-%d"
            dt_fin = datetime.strptime(str(f_fin_str).split(".")[0], fmt_fin)
        else:
            dt_fin = datetime.now()
            
        diff = dt_fin - dt_ini
        dias = diff.days
        horas = diff.seconds // 3600
        minutos = (diff.seconds % 3600) // 60
        
        partes = []
        if dias > 0:
            partes.append(f"{dias} día{'s' if dias > 1 else ''}")
        if horas > 0:
            partes.append(f"{horas} h")
        if minutos > 0 or (dias == 0 and horas == 0):
            partes.append(f"{minutos} min")
            
        return ", ".join(partes)
    except Exception:
        return "-"

def codigo_control_actividad(actividad_id):
    return f"ACT-{int(actividad_id):06d}"

def _obtener_trabajadores_firmas_globales():
    """Devuelve lista ligera de trabajadores activos para el selector de firmantes."""
    if not session.get("usuario_id"):
        return []
    conn = get_db()
    try:
        rows = conn.execute("""
            SELECT id, dni, cargo,
                   TRIM(COALESCE(nombres, '') || ' ' || COALESCE(apellido_paterno, '') || ' ' || COALESCE(apellido_materno, '')) AS nombre_firma
            FROM trabajadores
            WHERE activo = 1
            ORDER BY apellido_paterno ASC, apellido_materno ASC, nombres ASC
        """).fetchall()
        return [dict(r) for r in rows]
    except Exception:
        return []
    finally:
        conn.close()


def _obtener_cpanel_actual():
    conn = get_db()
    try:
        return obtener_config_cpanel(conn, session.get("usuario_id"))
    except Exception:
        return {"apariencia": dict(APARIENCIA_DEFECTO), "modulos": list(MODULOS_DEFECTO), "scope_activo": "DEFAULT"}
    finally:
        conn.close()


def modulo_cpanel_permitido(modulo):
    if not isinstance(modulo, dict):
        return False
    if modulo.get("solo_admin"):
        return session.get("rol") == "ADMIN"
    perm_mod = modulo.get("permiso_modulo")
    if perm_mod:
        return usuario_tiene_permiso(perm_mod, modulo.get("permiso_accion") or "ver")
    return True


def _obtener_alerta_backup_actual():
    if not session.get("usuario_id"):
        return None
    conn = get_db()
    try:
        asegurar_tarea_mensual_backup_nas(conn, session.get("usuario_id"))
        return obtener_alerta_backup_nas(conn)
    except Exception:
        return None
    finally:
        conn.close()


@app.context_processor
def utility_processor():
    return dict(
        calcular_duracion=calcular_duracion,
        codigo_control_actividad=codigo_control_actividad,
        usuario_tiene_permiso=usuario_tiene_permiso,
        csrf_token=obtener_token_csrf,
        trabajadores_firmas_globales=_obtener_trabajadores_firmas_globales(),
        cpanel_config=_obtener_cpanel_actual(),
        modulo_cpanel_permitido=modulo_cpanel_permitido,
        alerta_backup_nas=_obtener_alerta_backup_actual(),
    )

NIVELES_ACCESO_UT = {
    "CUENTA": "Solo cuenta (sin acceso funcional)",
    "LECTURA": "Consulta",
    "REGISTRO": "Registro",
    "EDICION": "Edición",
    "ADMINISTRACION": "Administración",
}
NIVELES_SOLICITUD_UT = {
    "CONSULTA": "Consulta",
    "REGISTRO": "Registro",
    "MODIFICACION": "Modificación",
    "APROBACION": "Aprobación",
    "REPORTES": "Reportes",
}
ACCIONES_SOLICITUD_UT = {
    "MANTENER": "Mantener",
    "MODIFICAR": "Modificar",
    "NUEVO": "Nuevo",
    "RETIRAR": "Retirar",
}

def _obtener_conexion_matriz_ut():
    conn = get_db()
    ensure_access_matrix_schema(conn)
    return conn

ORDEN_SISTEMAS_UTI = {
    nombre: indice
    for indice, nombre in enumerate((
        "SIGO", "SIGDEL", "SGD", "SADE", "CORREO ELECTRONICO", "MESA DE AYUDA",
        "APK - APLICATIVOS MOVILES", "APK - APLICATIVOS MOBILES",
        "SIGA", "SIAF CONSULTA"
    ))
}

INFO_SISTEMAS_CATALOGO_UT = {
    "SIGO": {
        "icono": "bi-diagram-3-fill",
        "icono_bg": "ut-bg-sigo",
        "color": "#2563eb",
        "descripcion": "Sistema Integrado de Gestión Operativa",
        "categoria": "Operaciones y Gestión",
    },
    "SIGDEL": {
        "icono": "bi-truck",
        "icono_bg": "ut-bg-sigdel",
        "color": "#7c3aed",
        "descripcion": "Sistema de Gestión de Distribución",
        "categoria": "Distribución y Entregas",
    },
    "SGD": {
        "icono": "bi-file-earmark-text-fill",
        "icono_bg": "ut-bg-sgd",
        "color": "#059669",
        "descripcion": "Sistema de Gestión Documental",
        "categoria": "Trámite Documentario",
    },
    "SADE": {
        "icono": "bi-building-fill-gear",
        "icono_bg": "ut-bg-sade",
        "color": "#d97706",
        "descripcion": "Sistema de Administración",
        "categoria": "Administración",
    },
    "CORREO ELECTRONICO": {
        "icono": "bi-envelope-at-fill",
        "icono_bg": "ut-bg-correo",
        "color": "#dc2626",
        "descripcion": "Correo Institucional",
        "categoria": "Comunicación Oficial",
    },
    "MESA DE AYUDA": {
        "icono": "bi-headset",
        "icono_bg": "ut-bg-mesa",
        "color": "#0891b2",
        "descripcion": "Mesa de Ayuda y Soporte TI",
        "categoria": "Soporte Técnico UTI",
    },
    "APK - APLICATIVOS MOVILES": {
        "icono": "bi-phone-fill",
        "icono_bg": "ut-bg-apk",
        "color": "#16a34a",
        "descripcion": "Aplicativos móviles institucionales del PAE",
        "categoria": "Aplicativos Móviles (APK)",
    },
    "APK - APLICATIVOS MOBILES": {
        "icono": "bi-phone-fill",
        "icono_bg": "ut-bg-apk",
        "color": "#16a34a",
        "descripcion": "Aplicativos móviles institucionales del PAE",
        "categoria": "Aplicativos Móviles (APK)",
    },
    "APLICATIVO MOVIL: PAE IIEE": {
        "icono": "bi-phone-fill",
        "icono_bg": "ut-bg-apk",
        "color": "#16a34a",
        "descripcion": "Supervisión PAE en IIEE",
        "categoria": "Aplicativo Móvil APK",
    },
    "APLICATIVO MOVIL: PAE ESTABLECIMIENTO": {
        "icono": "bi-phone-fill",
        "icono_bg": "ut-bg-apk-est",
        "color": "#4f46e5",
        "descripcion": "Supervisión en Establecimiento",
        "categoria": "Aplicativo Móvil APK",
    },
    "APLICATIVO MOVIL: ALMACEN EN IE": {
        "icono": "bi-phone-fill",
        "icono_bg": "ut-bg-apk-alm",
        "color": "#ea580c",
        "descripcion": "Control de Almacén en IE",
        "categoria": "Aplicativo Móvil APK",
    },
    "APLICATIVO MOVIL: IIEE": {
        "icono": "bi-phone-fill",
        "icono_bg": "ut-bg-apk-iiee",
        "color": "#0d9488",
        "descripcion": "Aplicativo Móvil IIEE",
        "categoria": "Aplicativo Móvil APK",
    },
    "SIGA": {
        "icono": "bi-journal-check",
        "icono_bg": "ut-bg-siga",
        "color": "#9333ea",
        "descripcion": "Sistema Integrado de Gestión Administrativa",
        "categoria": "Gestión MEF",
    },
    "SIAF CONSULTA": {
        "icono": "bi-bank2",
        "icono_bg": "ut-bg-siaf",
        "color": "#0284c7",
        "descripcion": "Sistema de Administración Financiera (Consulta)",
        "categoria": "Finanzas MEF",
    },
}

def _decorar_sistema_ut(sistema):
    nombre_limpio = sistema["nombre"].upper().strip()
    info = INFO_SISTEMAS_CATALOGO_UT.get(nombre_limpio, {
        "icono": "bi-app-indicator",
        "icono_bg": "ut-bg-default",
        "color": "#475569",
        "descripcion": "Sistema / Aplicativo UTI",
        "categoria": sistema.get("tipo", "SISTEMA"),
    })
    sistema["icono"] = info["icono"]
    sistema["icono_bg"] = info["icono_bg"]
    sistema["color"] = info["color"]
    sistema["descripcion"] = info["descripcion"]
    sistema["categoria"] = info["categoria"]
    return sistema

def _construir_arbol_modulos_ut(modulos):
    nodos = {modulo["id"]: {**modulo, "hijos": []} for modulo in modulos}
    raices = []
    for modulo in modulos:
        nodo = nodos[modulo["id"]]
        padre = nodos.get(modulo["padre_id"])
        if padre:
            padre["hijos"].append(nodo)
        else:
            raices.append(nodo)

    orden_tipos = {"SISTEMA": 0, "SERVICIO": 1, "APK": 2, "MODULO": 3, "SUBMODULO": 4}

    def contar_descendientes(nodo):
        nodo["cantidad_descendientes"] = sum(
            1 + contar_descendientes(hijo) for hijo in nodo["hijos"]
        )
        return nodo["cantidad_descendientes"]

    for nodo in nodos.values():
        nodo["hijos"].sort(key=lambda hijo: hijo["id"])
        contar_descendientes(nodo)
    raices.sort(key=lambda nodo: (
        ORDEN_SISTEMAS_UTI.get(nodo["nombre"].upper(), 100 + orden_tipos.get(nodo["tipo"], 4)),
        nodo["nombre"].casefold(),
    ))
    return raices

def _catalogo_solicitud_acceso_ut(cursor):
    modulos = [
        dict(row) for row in cursor.execute("""
            SELECT id, nombre, tipo, padre_id, obligatorio_todos
            FROM sistemas_modulos_ut
            WHERE activo = 1
        """).fetchall()
    ]
    por_id = {modulo["id"]: modulo for modulo in modulos}
    for modulo in modulos:
        partes = [modulo["nombre"]]
        padre_id = modulo["padre_id"]
        visitados = {modulo["id"]}
        while padre_id in por_id and padre_id not in visitados:
            padre = por_id[padre_id]
            partes.append(padre["nombre"])
            visitados.add(padre_id)
            padre_id = padre["padre_id"]
        modulo["ruta"] = " / ".join(reversed(partes))
    return sorted(modulos, key=lambda modulo: modulo["ruta"].casefold())

def _etiqueta_nivel_acceso_ut(nivel):
    return NIVELES_ACCESO_UT.get(
        nivel,
        NIVELES_SOLICITUD_UT.get(nivel, nivel),
    )

def _obtener_niveles_perfil_cargo_ut(cursor, perfil_id):
    niveles = {
        row["id"]: "CUENTA"
        for row in cursor.execute("""
            SELECT id
            FROM sistemas_modulos_ut
            WHERE activo = 1 AND obligatorio_todos = 1
        """).fetchall()
    }
    niveles.update({
        row["sistema_modulo_id"]: row["nivel_acceso"]
        for row in cursor.execute("""
            SELECT a.sistema_modulo_id, a.nivel_acceso
            FROM accesos_perfil_cargo_ut a
            JOIN sistemas_modulos_ut m
              ON m.id = a.sistema_modulo_id AND m.activo = 1
            WHERE a.perfil_id = ?
        """, (perfil_id,)).fetchall()
    })
    return niveles

def _registrar_snapshot_accesos_trabajador_ut(cursor, trabajador_id, perfil, usuario_id):
    niveles = _obtener_niveles_perfil_cargo_ut(cursor, perfil["id"])
    if not niveles:
        raise ValueError(
            f"El perfil del cargo «{perfil['cargo']}» no tiene sistemas activos asignados."
        )
    cursor.execute("""
        INSERT INTO solicitudes_acceso_trabajador_ut
            (trabajador_id, funciones, nivel_acceso, reportes_requeridos,
             accion, autorizador, usuario_id)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (
        trabajador_id,
        perfil["funciones"],
        "CONSULTA",
        perfil["reportes_requeridos"],
        perfil["accion_acceso"],
        perfil["autorizador"],
        usuario_id,
    ))
    solicitud_id = cursor.lastrowid
    cursor.executemany("""
        INSERT INTO modulos_solicitud_acceso_trabajador_ut
            (solicitud_id, sistema_modulo_id, nivel_acceso)
        VALUES (?, ?, ?)
    """, [
        (solicitud_id, modulo_id, nivel)
        for modulo_id, nivel in sorted(niveles.items())
    ])
    return solicitud_id

def _obtener_perfiles_cargo_validados(cursor):
    modulos = _catalogo_solicitud_acceso_ut(cursor)
    modulos_activos = {modulo["id"]: modulo for modulo in modulos}
    accesos_por_perfil = {}
    for acceso in cursor.execute("""
        SELECT a.perfil_id, a.sistema_modulo_id, a.nivel_acceso
        FROM accesos_perfil_cargo_ut a
        JOIN sistemas_modulos_ut m
          ON m.id = a.sistema_modulo_id AND m.activo = 1
    """).fetchall():
        accesos_por_perfil.setdefault(acceso["perfil_id"], {})[
            acceso["sistema_modulo_id"]
        ] = acceso["nivel_acceso"]

    perfiles = []
    for fila in cursor.execute("""
        SELECT id, cargo, funciones, autorizador, reportes_requeridos, accion_acceso
        FROM perfiles_cargo_ut
        WHERE activo = 1 AND validado = 1
          AND TRIM(funciones) != '' AND TRIM(autorizador) != ''
          AND TRIM(reportes_requeridos) != ''
        ORDER BY cargo COLLATE NOCASE
    """).fetchall():
        niveles = {
            modulo["id"]: "CUENTA"
            for modulo in modulos
            if modulo["obligatorio_todos"]
        }
        niveles.update(accesos_por_perfil.get(fila["id"], {}))
        asignaciones = [
            {
                "id": modulo_id,
                "ruta": modulos_activos[modulo_id]["ruta"],
                "tipo": modulos_activos[modulo_id]["tipo"],
                "nivel": nivel,
                "nivel_nombre": _etiqueta_nivel_acceso_ut(nivel),
            }
            for modulo_id, nivel in niveles.items()
            if modulo_id in modulos_activos
        ]
        asignaciones.sort(key=lambda item: item["ruta"].casefold())
        perfiles.append({
            "id": fila["id"],
            "cargo": fila["cargo"],
            "funciones": fila["funciones"],
            "autorizador": fila["autorizador"],
            "reportes_requeridos": fila["reportes_requeridos"],
            "accion_acceso": fila["accion_acceso"],
            "asignaciones": asignaciones,
        })
    return perfiles

@app.route("/cargos-asignaciones")
@permiso_requerido("cargos_asignaciones", "ver")
@login_required
def cargos_asignaciones_ut():
    conn = _obtener_conexion_matriz_ut()
    cursor = conn.cursor()
    cursor.execute("""
        INSERT OR IGNORE INTO perfiles_cargo_ut (cargo)
        SELECT DISTINCT TRIM(cargo)
        FROM trabajadores
        WHERE cargo IS NOT NULL AND TRIM(cargo) != ''
    """)

    modulos_catalogo = [
        dict(row) for row in cursor.execute("""
            SELECT m.*, p.nombre AS padre_nombre
            FROM sistemas_modulos_ut m
            LEFT JOIN sistemas_modulos_ut p ON p.id = m.padre_id
            ORDER BY m.activo DESC, m.nombre COLLATE NOCASE
        """).fetchall()
    ]
    modulos = [item for item in modulos_catalogo if item["activo"]]
    modulos_por_id = {item["id"]: item for item in modulos_catalogo}
    for item in modulos_catalogo:
        camino = [item["nombre"]]
        padre_id = item["padre_id"]
        visitados = {item["id"]}
        while padre_id in modulos_por_id and padre_id not in visitados:
            padre = modulos_por_id[padre_id]
            camino.append(padre["nombre"])
            visitados.add(padre_id)
            padre_id = padre["padre_id"]
        item["ruta"] = " / ".join(reversed(camino))
    arbol_catalogo = _construir_arbol_modulos_ut(modulos_catalogo)
    arbol_modulos = _construir_arbol_modulos_ut(modulos)

    perfiles = [
        dict(row) for row in cursor.execute("""
            SELECT p.*,
                   COUNT(DISTINCT t.id) AS trabajadores_asignados,
                   COUNT(DISTINCT m.id) AS modulos_asignados
            FROM perfiles_cargo_ut p
            LEFT JOIN trabajadores t
                ON LOWER(TRIM(COALESCE(t.cargo, ''))) = LOWER(TRIM(p.cargo))
               AND t.activo = 1
            LEFT JOIN accesos_perfil_cargo_ut a ON a.perfil_id = p.id
            LEFT JOIN sistemas_modulos_ut m
                ON m.id = a.sistema_modulo_id AND m.activo = 1
            WHERE p.activo = 1
            GROUP BY p.id
            ORDER BY p.cargo COLLATE NOCASE
        """).fetchall()
    ]
    accesos_por_perfil = {}
    for acceso in cursor.execute("""
        SELECT perfil_id, sistema_modulo_id, nivel_acceso
        FROM accesos_perfil_cargo_ut
    """).fetchall():
        accesos_por_perfil.setdefault(acceso["perfil_id"], {})[
            acceso["sistema_modulo_id"]
        ] = acceso["nivel_acceso"]

    reporte_trabajadores = _obtener_reporte_accesos_ut(cursor)
    historial = cursor.execute("""
        SELECT h.*, u.nombre_completo AS usuario_nombre
        FROM historial_perfiles_cargo_ut h
        LEFT JOIN usuarios_sistema u ON u.id = h.usuario_id
        ORDER BY h.registrado_el DESC, h.id DESC
        LIMIT 30
    """).fetchall()

    sistemas_catalogo = []
    for item in arbol_catalogo:
        if item.get("padre_id") is None and item.get("activo") and item.get("tipo") in {"SISTEMA", "SERVICIO"}:
            if not item.get("nombre", "").upper().startswith("APLICATIVO MOVIL:"):
                sistemas_catalogo.append(_decorar_sistema_ut(dict(item)))

    sistemas_catalogo.sort(key=lambda s: (
        ORDEN_SISTEMAS_UTI.get(s["nombre"].upper(), 999),
        s["nombre"].casefold()
    ))

    conn.commit()
    conn.close()
    return render_template(
        "cargos_asignaciones.html",
        modulos=modulos,
        modulos_catalogo=modulos_catalogo,
        arbol_catalogo=arbol_catalogo,
        arbol_modulos=arbol_modulos,
        sistemas_catalogo=sistemas_catalogo,
        tab_activo=request.args.get("tab", "catalogo"),
        perfiles=perfiles,
        accesos_por_perfil=accesos_por_perfil,
        reporte_trabajadores=reporte_trabajadores,
        historial=historial,
        niveles_acceso=NIVELES_ACCESO_UT,
        total_trabajadores=len(reporte_trabajadores),
    )

@app.route("/cargos-asignaciones/catalogo")
@permiso_requerido("cargos_asignaciones", "ver")
@login_required
def catalogo_sistemas_ut():
    return redirect(url_for("cargos_asignaciones_ut", tab="catalogo"))

def _obtener_reporte_accesos_ut(cursor):
    modulos = {
        row["id"]: dict(row)
        for row in cursor.execute("""
            SELECT id, nombre, tipo, padre_id, obligatorio_todos
            FROM sistemas_modulos_ut
            WHERE activo = 1
        """).fetchall()
    }
    accesos_perfil = {}
    for row in cursor.execute("""
        SELECT a.perfil_id, a.sistema_modulo_id, a.nivel_acceso
        FROM accesos_perfil_cargo_ut a
        JOIN sistemas_modulos_ut m ON m.id = a.sistema_modulo_id AND m.activo = 1
    """).fetchall():
        accesos_perfil.setdefault(row["perfil_id"], {})[
            row["sistema_modulo_id"]
        ] = row["nivel_acceso"]

    todos_modulos = {
        row["id"]: dict(row)
        for row in cursor.execute("""
            SELECT id, nombre, tipo, padre_id, activo
            FROM sistemas_modulos_ut
        """).fetchall()
    }
    solicitudes = {
        row["trabajador_id"]: dict(row)
        for row in cursor.execute("""
            SELECT s.*
            FROM solicitudes_acceso_trabajador_ut s
            WHERE s.id = (
                SELECT MAX(s2.id)
                FROM solicitudes_acceso_trabajador_ut s2
                WHERE s2.trabajador_id = s.trabajador_id
            )
        """).fetchall()
    }
    if solicitudes:
        solicitudes_por_id = {
            solicitud["id"]: solicitud for solicitud in solicitudes.values()
        }
        for row in cursor.execute("""
            SELECT a.solicitud_id, m.id, m.nombre, m.tipo, m.padre_id, m.activo,
                   a.nivel_acceso
            FROM modulos_solicitud_acceso_trabajador_ut a
            JOIN sistemas_modulos_ut m ON m.id = a.sistema_modulo_id
            WHERE a.solicitud_id IN (
                SELECT MAX(s.id)
                FROM solicitudes_acceso_trabajador_ut s
                GROUP BY s.trabajador_id
            )
        """).fetchall():
            solicitud = solicitudes_por_id[row["solicitud_id"]]
            solicitud.setdefault("modulos", []).append(dict(row))

    trabajadores = cursor.execute("""
        SELECT t.id, t.nombres, t.apellido_paterno, t.apellido_materno, t.cargo,
               p.id AS perfil_id, p.funciones, p.autorizador, p.validado
        FROM trabajadores t
        LEFT JOIN perfiles_cargo_ut p
            ON LOWER(TRIM(COALESCE(t.cargo, ''))) = LOWER(TRIM(p.cargo))
           AND p.activo = 1
        WHERE t.activo = 1
        ORDER BY t.apellido_paterno COLLATE NOCASE,
                 t.apellido_materno COLLATE NOCASE, t.nombres COLLATE NOCASE
    """).fetchall()

    def ruta_modulo(modulo_id):
        partes = []
        visitados = set()
        actual_id = modulo_id
        while actual_id in todos_modulos and actual_id not in visitados:
            actual = todos_modulos[actual_id]
            partes.append(actual["nombre"])
            visitados.add(actual_id)
            actual_id = actual["padre_id"]
        return " / ".join(reversed(partes))

    resultado = []
    for trabajador in trabajadores:
        niveles = {
            item["id"]: "CUENTA"
            for item in modulos.values()
            if item["obligatorio_todos"]
        }
        perfil_id = trabajador["perfil_id"]
        if perfil_id:
            niveles.update(accesos_perfil.get(perfil_id, {}))
        accesos = [
            {
                "ruta": ruta_modulo(modulo_id),
                "nivel": nivel,
                "nivel_nombre": NIVELES_ACCESO_UT[nivel],
            }
            for modulo_id, nivel in niveles.items()
            if modulo_id in modulos
        ]
        accesos.sort(key=lambda acceso: acceso["ruta"].casefold())
        solicitud = solicitudes.get(trabajador["id"])
        if solicitud:
            solicitud["nivel_nombre"] = NIVELES_SOLICITUD_UT[solicitud["nivel_acceso"]]
            solicitud["accion_nombre"] = ACCIONES_SOLICITUD_UT[solicitud["accion"]]
            solicitud.setdefault("modulos", [])
            solicitud["modulos"].sort(
                key=lambda modulo: ruta_modulo(modulo["id"]).casefold()
            )
            for modulo in solicitud["modulos"]:
                modulo["ruta"] = ruta_modulo(modulo["id"])
                modulo["nivel_nombre"] = _etiqueta_nivel_acceso_ut(
                    modulo["nivel_acceso"]
                )
                modulo["estado_catalogo"] = (
                    "ACTIVO" if modulo["activo"] else "INACTIVO"
                )
        resultado.append({
            "id": trabajador["id"],
            "nombre": " ".join(
                valor for valor in (
                    trabajador["nombres"],
                    trabajador["apellido_paterno"],
                    trabajador["apellido_materno"],
                ) if valor
            ),
            "cargo": trabajador["cargo"] or "SIN CARGO REGISTRADO",
            "funciones": trabajador["funciones"] or "",
            "autorizador": trabajador["autorizador"] or "",
            "estado_perfil": (
                "SIN PERFIL DE CARGO" if not perfil_id else
                "CONFIGURADO" if trabajador["validado"] else
                "PENDIENTE DE VALIDACIÓN"
            ),
            "accesos": accesos,
            "solicitud": solicitud,
        })
    return resultado

def _redir_modulo_ut(form):
    redirigir_sistema = form.get("redirigir_sistema", "").strip()
    if re.fullmatch(r"[0-9]+", redirigir_sistema):
        return redirect(url_for("sistema_detalle_ut", sistema_id=int(redirigir_sistema)))
    if form.get("redirigir") == "catalogo":
        return redirect(url_for("cargos_asignaciones_ut", tab="catalogo"))
    return redirect(url_for("cargos_asignaciones_ut"))

@app.route("/cargos-asignaciones/sistemas/<int:sistema_id>")
@permiso_requerido("cargos_asignaciones", "ver")
@login_required
def sistema_detalle_ut(sistema_id):
    conn = _obtener_conexion_matriz_ut()
    cursor = conn.cursor()
    sistema_row = cursor.execute("SELECT * FROM sistemas_modulos_ut WHERE id = ?", (sistema_id,)).fetchone()
    if not sistema_row:
        conn.close()
        flash("El sistema solicitado no existe en el catálogo.", "warning")
        return redirect(url_for("cargos_asignaciones_ut"))

    sistema = _decorar_sistema_ut(dict(sistema_row))

    modulos_raw = [
        dict(row) for row in cursor.execute("""
            SELECT * FROM sistemas_modulos_ut ORDER BY activo DESC, nombre COLLATE NOCASE
        """).fetchall()
    ]
    modulos_por_id = {item["id"]: item for item in modulos_raw}
    for item in modulos_raw:
        camino = [item["nombre"]]
        p_id = item["padre_id"]
        visitados = {item["id"]}
        while p_id in modulos_por_id and p_id not in visitados:
            padre = modulos_por_id[p_id]
            camino.append(padre["nombre"])
            visitados.add(p_id)
            p_id = padre["padre_id"]
        item["ruta"] = " / ".join(reversed(camino))

    # Identificar todos los descendientes de este sistema
    def es_descendiente(item_id, root_id):
        curr_id = item_id
        visitados = set()
        while curr_id in modulos_por_id and curr_id not in visitados:
            visitados.add(curr_id)
            curr = modulos_por_id[curr_id]
            if curr["padre_id"] == root_id:
                return True
            curr_id = curr["padre_id"]
        return False

    descendientes = [_decorar_sistema_ut(dict(m)) for m in modulos_raw if es_descendiente(m["id"], sistema_id)]

    nodos = {m["id"]: {**m, "hijos": []} for m in descendientes}
    arbol_hijos = []
    for m in descendientes:
        nodo = nodos[m["id"]]
        if m["padre_id"] == sistema_id:
            arbol_hijos.append(nodo)
        elif m["padre_id"] in nodos:
            nodos[m["padre_id"]]["hijos"].append(nodo)

    def contar(n):
        n["cantidad_descendientes"] = sum(1 + contar(h) for h in n["hijos"])
        return n["cantidad_descendientes"]

    for n in nodos.values():
        n["hijos"].sort(key=lambda h: h["id"])
        contar(n)
    arbol_hijos.sort(key=lambda n: n["nombre"].casefold())

    modulos_del_sistema = [
        m for m in descendientes if m["activo"] and m["tipo"] in {"MODULO", "SUBMODULO", "APK"}
    ]
    modulos_del_sistema.sort(key=lambda m: m["ruta"].casefold())

    total_descendientes = len(descendientes)
    conn.close()

    return render_template(
        "sistema_detalle.html",
        sistema=sistema,
        arbol_hijos=arbol_hijos,
        modulos_del_sistema=modulos_del_sistema,
        total_descendientes=total_descendientes,
    )

@app.route("/cargos-asignaciones/modulos/nuevo", methods=["POST"])
@permiso_requerido("cargos_asignaciones", "modificar")
@login_required
def agregar_modulo_ut():
    nombre = request.form.get("nombre", "").strip()
    tipo = request.form.get("tipo", "").strip().upper()
    padre_raw = request.form.get("padre_id", "").strip()
    obligatorio_todos = 1 if request.form.get("obligatorio_todos") == "on" else 0
    if not nombre or len(nombre) > 120 or tipo not in {"SISTEMA", "MODULO", "SUBMODULO", "APK", "SERVICIO"}:
        flash("Ingrese un nombre válido y un tipo de sistema, módulo, submódulo, APK o servicio.", "warning")
        return _redir_modulo_ut(request.form)
    padre_id = None
    if padre_raw:
        try:
            padre_id = validar_id_formulario(padre_raw, "sistema padre")
        except ValueError:
            flash("El sistema padre seleccionado no es válido.", "warning")
            return _redir_modulo_ut(request.form)
        conn = _obtener_conexion_matriz_ut()
        existe_padre = conn.execute(
            "SELECT tipo FROM sistemas_modulos_ut WHERE id = ? AND activo = 1",
            (padre_id,),
        ).fetchone()
        if not existe_padre:
            conn.close()
            flash("El sistema padre seleccionado no existe o está inactivo.", "warning")
            return _redir_modulo_ut(request.form)
        if existe_padre["tipo"] not in {"SISTEMA", "MODULO", "SUBMODULO"} or tipo == "SISTEMA":
            conn.close()
            flash("Seleccione un sistema, módulo o submódulo como padre y un tipo de elemento válido.", "warning")
            return _redir_modulo_ut(request.form)
    else:
        conn = _obtener_conexion_matriz_ut()

    cursor = conn.cursor()
    duplicado = cursor.execute(
        "SELECT 1 FROM sistemas_modulos_ut WHERE nombre = ? COLLATE NOCASE",
        (nombre,),
    ).fetchone()
    if duplicado:
        conn.close()
        flash("Ya existe un sistema o módulo con ese nombre.", "warning")
        return _redir_modulo_ut(request.form)
    cursor.execute("""
        INSERT INTO sistemas_modulos_ut (nombre, tipo, padre_id, obligatorio_todos)
        VALUES (?, ?, ?, ?)
    """, (nombre, tipo, padre_id, obligatorio_todos))
    conn.commit()
    conn.close()
    flash("Elemento agregado al catálogo.", "success")
    return _redir_modulo_ut(request.form)

@app.route("/cargos-asignaciones/modulos/<int:modulo_id>/editar", methods=["POST"])
@permiso_requerido("cargos_asignaciones", "modificar")
@login_required
def editar_modulo_ut(modulo_id):
    nombre = request.form.get("nombre", "").strip()
    tipo = request.form.get("tipo", "").strip().upper()
    padre_raw = request.form.get("padre_id", "").strip()
    obligatorio_todos = 1 if request.form.get("obligatorio_todos") == "on" else 0
    if not nombre or len(nombre) > 120 or tipo not in {"SISTEMA", "MODULO", "SUBMODULO", "APK", "SERVICIO"}:
        flash("Ingrese un nombre válido y un tipo de sistema, módulo, submódulo, APK o servicio.", "warning")
        return _redir_modulo_ut(request.form)

    conn = _obtener_conexion_matriz_ut()
    cursor = conn.cursor()
    modulo = cursor.execute(
        "SELECT id, tipo FROM sistemas_modulos_ut WHERE id = ?",
        (modulo_id,),
    ).fetchone()
    if not modulo:
        conn.close()
        flash("El elemento que intenta modificar ya no existe.", "warning")
        return _redir_modulo_ut(request.form)
    if cursor.execute(
        "SELECT 1 FROM sistemas_modulos_ut WHERE nombre = ? COLLATE NOCASE AND id != ?",
        (nombre, modulo_id),
    ).fetchone():
        conn.close()
        flash("Ya existe otro elemento del catálogo con ese nombre.", "warning")
        return _redir_modulo_ut(request.form)
    if obligatorio_todos and not modulo["tipo"] == "SERVICIO" and tipo not in {"SISTEMA", "SERVICIO"}:
        conn.close()
        flash("Solo un sistema o servicio puede marcarse como requerido para todo el personal.", "warning")
        return _redir_modulo_ut(request.form)

    padre_id = None
    if padre_raw:
        try:
            padre_id = validar_id_formulario(padre_raw, "sistema o módulo padre")
        except ValueError:
            conn.close()
            flash("El sistema o módulo padre seleccionado no es válido.", "warning")
            return _redir_modulo_ut(request.form)
        padre = cursor.execute(
            "SELECT tipo, activo FROM sistemas_modulos_ut WHERE id = ?",
            (padre_id,),
        ).fetchone()
        if not padre or not padre["activo"] or padre["tipo"] not in {"SISTEMA", "MODULO", "SUBMODULO"}:
            conn.close()
            flash("El elemento padre debe ser un sistema, módulo o submódulo activo.", "warning")
            return _redir_modulo_ut(request.form)
        if padre_id == modulo_id or tipo == "SISTEMA":
            conn.close()
            flash("La jerarquía seleccionada no es válida.", "warning")
            return _redir_modulo_ut(request.form)

        ascendientes = {modulo_id}
        actual_id = padre_id
        while actual_id:
            if actual_id in ascendientes:
                conn.close()
                flash("No se puede mover el elemento dentro de su propia jerarquía.", "warning")
                return _redir_modulo_ut(request.form)
            ascendientes.add(actual_id)
            actual = cursor.execute(
                "SELECT padre_id FROM sistemas_modulos_ut WHERE id = ?",
                (actual_id,),
            ).fetchone()
            actual_id = actual["padre_id"] if actual else None

    tiene_hijos = cursor.execute(
        "SELECT 1 FROM sistemas_modulos_ut WHERE padre_id = ? LIMIT 1",
        (modulo_id,),
    ).fetchone()
    if tiene_hijos and tipo not in {"SISTEMA", "MODULO", "SUBMODULO"}:
        conn.close()
        flash("Un elemento con módulos dependientes debe conservar el tipo Sistema, Módulo o Submódulo.", "warning")
        return _redir_modulo_ut(request.form)

    cursor.execute("""
        UPDATE sistemas_modulos_ut
        SET nombre = ?, tipo = ?, padre_id = ?, obligatorio_todos = ?
        WHERE id = ?
    """, (nombre, tipo, padre_id, obligatorio_todos, modulo_id))
    conn.commit()
    conn.close()
    flash("Elemento del catálogo actualizado.", "success")
    return _redir_modulo_ut(request.form)

@app.route("/cargos-asignaciones/modulos/<int:modulo_id>/eliminar", methods=["POST"])
@permiso_requerido("cargos_asignaciones", "modificar")
@login_required
def eliminar_modulo_ut(modulo_id):
    conn = _obtener_conexion_matriz_ut()
    cursor = conn.cursor()
    modulo = cursor.execute(
        "SELECT id, nombre, obligatorio_todos FROM sistemas_modulos_ut WHERE id = ?",
        (modulo_id,),
    ).fetchone()
    if not modulo:
        conn.close()
        flash("El elemento que intenta eliminar ya no existe.", "warning")
        return _redir_modulo_ut(request.form)
    if modulo["obligatorio_todos"]:
        conn.close()
        flash("No se puede eliminar un elemento obligatorio para todo el personal. Primero edítelo para quitar la obligatoriedad si desea retirarlo.", "warning")
        return _redir_modulo_ut(request.form)

    # Obtener el elemento y todos sus descendientes recursivamente
    ids_a_eliminar = [modulo_id]
    por_revisar = [modulo_id]
    while por_revisar:
        actual_id = por_revisar.pop(0)
        hijos = [r["id"] for r in cursor.execute("SELECT id FROM sistemas_modulos_ut WHERE padre_id = ?", (actual_id,)).fetchall()]
        ids_a_eliminar.extend(hijos)
        por_revisar.extend(hijos)

    placeholders = ",".join("?" * len(ids_a_eliminar))
    tiene_asignaciones = cursor.execute(f"""
        SELECT 1 FROM accesos_perfil_cargo_ut WHERE sistema_modulo_id IN ({placeholders}) LIMIT 1
    """, ids_a_eliminar).fetchone() or cursor.execute(f"""
        SELECT 1 FROM modulos_solicitud_acceso_trabajador_ut WHERE sistema_modulo_id IN ({placeholders}) LIMIT 1
    """, ids_a_eliminar).fetchone()

    if tiene_asignaciones:
        conn.close()
        flash("Este elemento (o sus submódulos) tiene asignaciones en perfiles de cargo o historial asociado. Desactívelo para conservar los registros históricos.", "warning")
        return _redir_modulo_ut(request.form)

    # Eliminar en orden inverso (hojas primero, luego padre) para respetar integridad referencial
    for item_id in reversed(ids_a_eliminar):
        cursor.execute("DELETE FROM sistemas_modulos_ut WHERE id = ?", (item_id,))
    conn.commit()
    conn.close()
    flash(f"Se eliminó «{modulo['nombre']}» del catálogo.", "success")
    return _redir_modulo_ut(request.form)

@app.route("/cargos-asignaciones/modulos/<int:modulo_id>/estado", methods=["POST"])
@permiso_requerido("cargos_asignaciones", "modificar")
@login_required
def cambiar_estado_modulo_ut(modulo_id):
    conn = _obtener_conexion_matriz_ut()
    cursor = conn.cursor()
    modulo = cursor.execute(
        "SELECT activo, obligatorio_todos FROM sistemas_modulos_ut WHERE id = ?",
        (modulo_id,),
    ).fetchone()
    if not modulo:
        conn.close()
        flash("El sistema o módulo solicitado no existe.", "warning")
        return _redir_modulo_ut(request.form)
    if modulo["activo"] and modulo["obligatorio_todos"]:
        conn.close()
        flash("No se pueden desactivar los accesos requeridos para todo el personal.", "warning")
        return _redir_modulo_ut(request.form)
    if modulo["activo"] and cursor.execute(
        "SELECT 1 FROM sistemas_modulos_ut WHERE padre_id = ? AND activo = 1 LIMIT 1",
        (modulo_id,),
    ).fetchone():
        conn.close()
        flash("Desactive primero los módulos y aplicativos dependientes.", "warning")
        return _redir_modulo_ut(request.form)
    nuevo_estado = 0 if modulo["activo"] else 1
    cursor.execute(
        "UPDATE sistemas_modulos_ut SET activo = ? WHERE id = ?",
        (nuevo_estado, modulo_id),
    )
    conn.commit()
    conn.close()
    flash(
        "Elemento del catálogo activado." if nuevo_estado else
        "Elemento del catálogo desactivado; se conserva el historial y las asignaciones.",
        "success",
    )
    return _redir_modulo_ut(request.form)

@app.route("/cargos-asignaciones/perfiles/nuevo", methods=["POST"])
@permiso_requerido("cargos_asignaciones", "modificar")
@login_required
def agregar_perfil_cargo_ut():
    cargo = request.form.get("cargo", "").strip()
    funciones = request.form.get("funciones", "").strip()
    autorizador = request.form.get("autorizador", "").strip()
    justificacion = request.form.get("justificacion", "").strip()
    if not cargo or len(cargo) > 160 or not funciones or not autorizador or not justificacion:
        flash("Complete el cargo, sus funciones, el responsable que autoriza y la justificación.", "warning")
        return redirect(url_for("cargos_asignaciones_ut"))

    conn = _obtener_conexion_matriz_ut()
    cursor = conn.cursor()
    duplicado = cursor.execute(
        "SELECT 1 FROM perfiles_cargo_ut WHERE cargo = ? COLLATE NOCASE",
        (cargo,),
    ).fetchone()
    if duplicado:
        conn.close()
        flash("Ya existe un perfil para ese cargo.", "warning")
        return redirect(url_for("cargos_asignaciones_ut"))
    cursor.execute("""
        INSERT INTO perfiles_cargo_ut (cargo, funciones, autorizador)
        VALUES (?, ?, ?)
    """, (cargo, funciones, autorizador))
    perfil_id = cursor.lastrowid
    cursor.execute("""
        INSERT INTO historial_perfiles_cargo_ut
            (perfil_id, cargo, cambios, justificacion, autorizado_por, usuario_id)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (
        perfil_id,
        cargo,
        json.dumps({"perfil": "creado", "funciones": funciones}, ensure_ascii=False),
        justificacion,
        autorizador,
        session.get("usuario_id"),
    ))
    conn.commit()
    conn.close()
    flash("Perfil de cargo creado. Configure y valide sus accesos requeridos.", "success")
    return redirect(url_for("cargos_asignaciones_ut"))

@app.route("/cargos-asignaciones/perfiles/<int:perfil_id>/guardar", methods=["POST"])
@permiso_requerido("cargos_asignaciones", "modificar")
@login_required
def guardar_perfil_cargo_ut(perfil_id):
    funciones = request.form.get("funciones", "").strip()
    autorizador = request.form.get("autorizador", "").strip()
    reportes_requeridos = request.form.get("reportes_requeridos", "").strip()
    accion_acceso = request.form.get("accion_acceso", "").strip().upper()
    justificacion = request.form.get("justificacion", "").strip()
    modulo_ids = request.form.getlist("modulo_id")
    if (
        not funciones or len(funciones) > 2000
        or not autorizador or len(autorizador) > 200
        or not reportes_requeridos or len(reportes_requeridos) > 2000
        or accion_acceso not in ACCIONES_SOLICITUD_UT
        or not justificacion or len(justificacion) > 2000
    ):
        flash(
            "Complete las funciones, reportes requeridos, acción del acceso, "
            "responsable que autoriza y justificación.",
            "warning",
        )
        return redirect(url_for("cargos_asignaciones_ut"))
    if any(not re.fullmatch(r"[0-9]+", valor) for valor in modulo_ids):
        flash("La selección de sistemas o módulos contiene un identificador inválido.", "warning")
        return redirect(url_for("cargos_asignaciones_ut"))

    conn = _obtener_conexion_matriz_ut()
    cursor = conn.cursor()
    perfil = cursor.execute(
        "SELECT * FROM perfiles_cargo_ut WHERE id = ? AND activo = 1",
        (perfil_id,),
    ).fetchone()
    if not perfil:
        conn.close()
        flash("El perfil seleccionado no existe o está inactivo.", "warning")
        return redirect(url_for("cargos_asignaciones_ut"))

    modulos_seleccionados = {int(valor) for valor in modulo_ids}
    modulos_activos = {
        row["id"]: row for row in cursor.execute("""
            SELECT id, nombre, obligatorio_todos
            FROM sistemas_modulos_ut
            WHERE activo = 1
        """).fetchall()
    }
    if not modulos_seleccionados.issubset(modulos_activos):
        conn.close()
        flash("La selección incluye un sistema o módulo inexistente o inactivo.", "warning")
        return redirect(url_for("cargos_asignaciones_ut"))

    modulos_seleccionados.update(
        modulo_id
        for modulo_id, modulo in modulos_activos.items()
        if modulo["obligatorio_todos"]
    )
    niveles_nuevos = {}
    for modulo_id in modulos_seleccionados:
        predeterminado = (
            "CUENTA" if modulos_activos[modulo_id]["obligatorio_todos"] else "LECTURA"
        )
        nivel = request.form.get(f"nivel_{modulo_id}", predeterminado).strip().upper()
        if nivel not in NIVELES_ACCESO_UT:
            conn.close()
            flash("Uno de los niveles de acceso seleccionados no es válido.", "warning")
            return redirect(url_for("cargos_asignaciones_ut"))
        niveles_nuevos[modulo_id] = nivel

    niveles_anteriores = {
        row["sistema_modulo_id"]: row["nivel_acceso"]
        for row in cursor.execute("""
            SELECT sistema_modulo_id, nivel_acceso
            FROM accesos_perfil_cargo_ut
            WHERE perfil_id = ?
        """, (perfil_id,)).fetchall()
    }
    cambios = []
    for modulo_id in sorted(set(niveles_anteriores) | set(niveles_nuevos)):
        nivel_anterior = niveles_anteriores.get(modulo_id)
        nivel_nuevo = niveles_nuevos.get(modulo_id)
        if nivel_anterior != nivel_nuevo:
            modulo = modulos_activos.get(modulo_id)
            cambios.append({
                "modulo": modulo["nombre"] if modulo else f"ID {modulo_id}",
                "antes": nivel_anterior,
                "despues": nivel_nuevo,
            })
    if perfil["funciones"] != funciones:
        cambios.append({"campo": "funciones", "antes": perfil["funciones"], "despues": funciones})
    if perfil["autorizador"] != autorizador:
        cambios.append({"campo": "autorizador", "antes": perfil["autorizador"], "despues": autorizador})
    if perfil["reportes_requeridos"] != reportes_requeridos:
        cambios.append({
            "campo": "reportes_requeridos",
            "antes": perfil["reportes_requeridos"],
            "despues": reportes_requeridos,
        })
    if perfil["accion_acceso"] != accion_acceso:
        cambios.append({
            "campo": "accion_acceso",
            "antes": perfil["accion_acceso"],
            "despues": accion_acceso,
        })
    if not perfil["validado"]:
        cambios.append({"campo": "perfil", "antes": "PENDIENTE", "despues": "VALIDADO"})
    if not cambios:
        conn.close()
        flash("No hubo cambios en la matriz del cargo.", "info")
        return redirect(url_for("cargos_asignaciones_ut"))

    cursor.execute("""
        UPDATE perfiles_cargo_ut
        SET funciones = ?, autorizador = ?, reportes_requeridos = ?,
            accion_acceso = ?, validado = 1, actualizado_el = CURRENT_TIMESTAMP
        WHERE id = ?
    """, (funciones, autorizador, reportes_requeridos, accion_acceso, perfil_id))
    cursor.execute("DELETE FROM accesos_perfil_cargo_ut WHERE perfil_id = ?", (perfil_id,))
    cursor.executemany("""
        INSERT INTO accesos_perfil_cargo_ut (perfil_id, sistema_modulo_id, nivel_acceso)
        VALUES (?, ?, ?)
    """, [
        (perfil_id, modulo_id, nivel)
        for modulo_id, nivel in sorted(niveles_nuevos.items())
    ])
    cursor.execute("""
        INSERT INTO historial_perfiles_cargo_ut
            (perfil_id, cargo, cambios, justificacion, autorizado_por, usuario_id)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (
        perfil_id,
        perfil["cargo"],
        json.dumps(cambios, ensure_ascii=False),
        justificacion,
        autorizador,
        session.get("usuario_id"),
    ))
    conn.commit()
    conn.close()
    flash(f"Matriz de accesos del cargo «{perfil['cargo']}» guardada y validada.", "success")
    return redirect(url_for("cargos_asignaciones_ut"))

@app.route("/cargos-asignaciones/exportar-excel")
@permiso_requerido("cargos_asignaciones", "reportar")
@login_required
def exportar_cargos_asignaciones_ut():
    conn = _obtener_conexion_matriz_ut()
    reporte = _obtener_reporte_accesos_ut(conn.cursor())
    conn.close()

    libro = openpyxl.Workbook()
    hoja = libro.active
    hoja.title = "Accesos requeridos UT"
    encabezados = [
        "NOMBRE DEL TRABAJADOR", "CARGO", "SISTEMA / MÓDULO / APK",
        "NIVEL DE ACCESO", "ORIGEN DEL REQUERIMIENTO", "ESTADO DEL PERFIL",
        "FUNCIONES DEL CARGO", "RESPONSABLE DEL CARGO", "ACCIÓN SOLICITADA",
        "ESTADO DE SOLICITUD", "REPORTES REQUERIDOS", "FUNCIONES PRINCIPALES",
        "RESPONSABLE QUE VALIDA",
    ]
    hoja.append(encabezados)
    for celda in hoja[1]:
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor="17365D")
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for trabajador in reporte:
        if trabajador["accesos"]:
            for acceso in trabajador["accesos"]:
                hoja.append([
                    trabajador["nombre"], trabajador["cargo"], acceso["ruta"],
                    acceso["nivel_nombre"], "General o perfil del cargo",
                    trabajador["estado_perfil"], trabajador["funciones"],
                    trabajador["autorizador"], "", "", "", "", "",
                ])
        solicitud = trabajador["solicitud"]
        if solicitud:
            for modulo in solicitud["modulos"]:
                hoja.append([
                    trabajador["nombre"], trabajador["cargo"], modulo["ruta"],
                    modulo["nivel_nombre"], "Matriz validada por cargo",
                    trabajador["estado_perfil"], trabajador["funciones"],
                    trabajador["autorizador"], solicitud["accion_nombre"],
                    solicitud["estado"], solicitud["reportes_requeridos"],
                    solicitud["funciones"], solicitud["autorizador"],
                ])
        elif not trabajador["accesos"]:
            hoja.append([
                trabajador["nombre"], trabajador["cargo"], "Sin sistemas asociados",
                "", "", trabajador["estado_perfil"], trabajador["funciones"],
                trabajador["autorizador"], "", "", "", "", "",
            ])
    for fila in hoja.iter_rows(min_row=2):
        for celda in fila:
            celda.data_type = "s"
            celda.alignment = Alignment(vertical="top", wrap_text=True)
    hoja.freeze_panes = "A2"
    hoja.auto_filter.ref = hoja.dimensions
    for columna, ancho in {
        "A": 34, "B": 28, "C": 48, "D": 22, "E": 26, "F": 26,
        "G": 55, "H": 32, "I": 20, "J": 24, "K": 48, "L": 55, "M": 32,
    }.items():
        hoja.column_dimensions[columna].width = ancho

    buffer = BytesIO()
    libro.save(buffer)
    buffer.seek(0)
    nombre = f"Accesos_Requeridos_UT_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(
        buffer,
        as_attachment=True,
        download_name=nombre,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

@app.route("/favicon.ico")
def favicon():
    return redirect(url_for("static", filename="logo-pae.svg", v="2"))

# ================= LOGIN Y AUTENTICACIÓN =================
@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("usuario_id"):
        return redirect(url_for("inicio"))

    if request.method == "POST":
        user_input = (request.form.get("usuario") or "").strip()
        pass_input = (request.form.get("password") or "").strip()

        if not user_input or not pass_input:
            flash("Debe ingresar usuario y contraseña.", "warning")
            return render_template("login.html")

        conn = get_db()
        cursor = conn.cursor()
        try:
            usuario_db = cursor.execute("SELECT * FROM usuarios_sistema WHERE usuario = ?", (user_input,)).fetchone()
        finally:
            conn.close()

        if usuario_db and check_pass(pass_input, usuario_db["password"]):
            if not usuario_db["password"].startswith("pbkdf2:"):
                conn2 = get_db()
                conn2.execute(
                    "UPDATE usuarios_sistema SET password = ? WHERE id = ?",
                    (generate_password_hash(pass_input), usuario_db["id"]),
                )
                conn2.commit()
                conn2.close()
            session["usuario_id"] = usuario_db["id"]
            session["usuario"] = usuario_db["usuario"]
            session["nombre"] = usuario_db["nombre_completo"]
            session["rol"] = usuario_db["rol"]
            session["permisos"] = cargar_permisos(usuario_db["permisos"])
            flash(f"¡Bienvenido(a), {usuario_db['nombre_completo']}!", "success")
            return redirect(url_for("inicio"))

        flash("Usuario o contraseña incorrectos.", "danger")

    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    flash("Ha cerrado sesión correctamente.", "info")
    return redirect(url_for("login"))

@app.route("/cambiar-clave", methods=["POST"])
@login_required
def cambiar_clave():
    clave_actual = request.form.get("clave_actual", "").strip()
    clave_nueva = request.form.get("clave_nueva", "").strip()
    clave_confirmar = request.form.get("clave_confirmar", "").strip()

    if not clave_actual or not clave_nueva:
        flash("Debe completar todos los campos.", "warning")
        return redirect(request.referrer or url_for("inicio"))

    if clave_nueva != clave_confirmar:
        flash("La nueva contraseña y la confirmación no coinciden.", "danger")
        return redirect(request.referrer or url_for("inicio"))

    if len(clave_nueva) < 12:
        flash("La nueva contraseña debe tener al menos 12 caracteres.", "warning")
        return redirect(request.referrer or url_for("inicio"))

    conn = get_db()
    usuario = conn.execute("SELECT password FROM usuarios_sistema WHERE id = ?",
                           (session["usuario_id"],)).fetchone()
    if not usuario or not check_pass(clave_actual, usuario["password"]):
        conn.close()
        flash("La contraseña actual es incorrecta.", "danger")
        return redirect(request.referrer or url_for("inicio"))

    conn.execute("UPDATE usuarios_sistema SET password = ? WHERE id = ?",
                 (generate_password_hash(clave_nueva), session["usuario_id"]))
    conn.commit()
    conn.close()
    flash("Contraseña actualizada exitosamente.", "success")
    return redirect(request.referrer or url_for("inicio"))

@app.errorhandler(404)
def pagina_no_encontrada(e):
    return render_template("error.html", codigo=404, mensaje="Página no encontrada",
                           detalle="La página que busca no existe o ha sido movida."), 404

@app.errorhandler(500)
def error_interno(e):
    return render_template("error.html", codigo=500, mensaje="Error interno del servidor",
                           detalle="Ocurrió un error inesperado. Intente nuevamente o contacte al administrador."), 500

# ================= GESTIÓN DE USUARIOS (SOLO ADMINISTRADOR) =================
@app.route("/usuarios")
@admin_required
def ver_usuarios():
    conn = get_db()
    usuarios_db = conn.cursor().execute("SELECT id, usuario, nombre_completo, rol, permisos, creado_el FROM usuarios_sistema ORDER BY id ASC").fetchall()
    trabajadores_activos = conn.cursor().execute("""
        SELECT id, nombres, apellido_paterno, apellido_materno
        FROM trabajadores WHERE activo = 1
        ORDER BY apellido_paterno, apellido_materno, nombres
    """).fetchall()
    conn.close()
    usuarios = []
    for usuario in usuarios_db:
        item = dict(usuario)
        item["permisos"] = cargar_permisos(item["permisos"])
        usuarios.append(item)
    return render_template("usuarios.html", usuarios=usuarios,
                           trabajadores_activos=trabajadores_activos,
                           permission_modules=PERMISSION_MODULES,
                           permission_actions=PERMISSION_ACTIONS)

@app.route("/usuarios/nuevo", methods=["POST"])
@admin_required
def nuevo_usuario():
    try:
        trabajador_id = validar_id_formulario(
            request.form.get("trabajador_id"), "trabajador"
        )
    except ValueError:
        trabajador_id = None
    rol_input = request.form.get("rol", "USUARIO").strip().upper()
    permisos = permisos_desde_formulario(request.form)
    if not any(valor.startswith("actividades:") for valor in request.form.getlist("permiso")):
        permisos["actividades"] = ["ver", "modificar"]
    if not any(valor.startswith("documentaria:") for valor in request.form.getlist("permiso")):
        permisos["documentaria"] = ["ver", "modificar"]

    conn = get_db()
    cursor = conn.cursor()
    trabajador = cursor.execute("""
        SELECT nombres, apellido_paterno, apellido_materno
        FROM trabajadores WHERE id = ? AND activo = 1
    """, (trabajador_id,)).fetchone()
    if not trabajador:
        conn.close()
        flash("Seleccione un trabajador activo.", "warning")
        return redirect(url_for("ver_usuarios"))

    nombre_input = f"{trabajador['nombres']} {trabajador['apellido_paterno']} {trabajador['apellido_materno']}".strip()
    user_input = generar_credencial_trabajador(trabajador["nombres"], trabajador["apellido_paterno"], trabajador["apellido_materno"])
    pass_input = secrets.token_urlsafe(12)

    try:
        cursor.execute("""
            INSERT INTO usuarios_sistema (usuario, password, nombre_completo, rol, permisos)
            VALUES (?, ?, ?, ?, ?)
        """, (user_input, hash_pass(pass_input), nombre_input, rol_input, json.dumps(permisos)))
        conn.commit()
        flash(f"Usuario '{user_input}' creado. Contraseña temporal: {pass_input}. Debe cambiarla al ingresar.", "success")
    except Exception:
        flash(f"Error: El usuario '{user_input}' ya existe.", "danger")
    finally:
        conn.close()

    return redirect(url_for("ver_usuarios"))

@app.route("/usuarios/editar", methods=["POST"])
@admin_required
def editar_usuario():
    try:
        user_id = validar_id_formulario(request.form.get("usuario_id"), "usuario")
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_usuarios"))
    nombre_input = request.form["nombre_completo"].strip()
    pass_input = request.form.get("password", "").strip()
    rol_input = request.form.get("rol", "USUARIO").strip().upper()
    permisos = permisos_desde_formulario(request.form)

    if pass_input and len(pass_input) < 12:
        flash("La nueva contraseña debe tener al menos 12 caracteres.", "warning")
        return redirect(url_for("ver_usuarios"))

    conn = get_db()
    cursor = conn.cursor()

    if pass_input:
        cursor.execute("""
            UPDATE usuarios_sistema 
            SET nombre_completo = ?, password = ?, rol = ?, permisos = ?
            WHERE id = ?
        """, (nombre_input, hash_pass(pass_input), rol_input, json.dumps(permisos), user_id))
    else:
        cursor.execute("""
            UPDATE usuarios_sistema 
            SET nombre_completo = ?, rol = ?, permisos = ?
            WHERE id = ?
        """, (nombre_input, rol_input, json.dumps(permisos), user_id))

    conn.commit()
    conn.close()
    flash("Usuario actualizado correctamente.", "success")
    return redirect(url_for("ver_usuarios"))

@app.route("/usuarios/eliminar/<int:user_id>", methods=["POST"])
@admin_required
def eliminar_usuario(user_id):
    if user_id == session.get("usuario_id"):
        flash("No puede eliminar su propia cuenta activa.", "warning")
        return redirect(url_for("ver_usuarios"))

    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("DELETE FROM usuarios_sistema WHERE id = ?", (user_id,))
    conn.commit()
    conn.close()
    flash("Usuario eliminado correctamente.", "success")
    return redirect(url_for("ver_usuarios"))

# ================= PORTAL PRINCIPAL =================
@app.route("/")
@login_required
def inicio():
    conn = get_db()
    cursor = conn.cursor()

    total_moviles = cursor.execute("SELECT COUNT(*) FROM equipos WHERE categoria = 'MOVILES'").fetchone()[0]
    total_tokens = cursor.execute("SELECT COUNT(*) FROM equipos WHERE categoria = 'TOKENS'").fetchone()[0]
    total_informaticos = cursor.execute("SELECT COUNT(*) FROM equipos WHERE categoria = 'INFORMATICOS'").fetchone()[0]
    total_mobiliario = cursor.execute("SELECT COUNT(*) FROM equipos WHERE categoria = 'MOBILIARIO'").fetchone()[0]
    total_equipos = total_moviles + total_tokens + total_informaticos + total_mobiliario
    equipos_prestamo = cursor.execute("SELECT COUNT(*) FROM equipos WHERE estado = 'EN PRESTAMO'").fetchone()[0]
    total_personal = cursor.execute("SELECT COUNT(*) FROM trabajadores WHERE activo = 1").fetchone()[0]
    propietario_sql, propietario_params = filtro_propietario()
    total_documentos = cursor.execute(f"SELECT COUNT(*) FROM documentos_registrados WHERE {propietario_sql}", propietario_params).fetchone()[0]
    tareas_pendientes = cursor.execute(f"SELECT COUNT(*) FROM actividades_soporte WHERE estado != 'COMPLETADA' AND {propietario_sql}", propietario_params).fetchone()[0]
    tareas_hoy = cursor.execute(f"SELECT COUNT(*) FROM actividades_soporte WHERE fecha_programada = CURRENT_DATE AND {propietario_sql}", propietario_params).fetchone()[0]
    hoy_iso = date.today().isoformat()
    tokens_vigentes = cursor.execute("""
        SELECT COUNT(*) FROM certificados_digitales
        WHERE estado = 'VIGENTE' AND fecha_inicio <= ? AND fecha_caducidad >= ?
    """, (hoy_iso, hoy_iso)).fetchone()[0]
    fecha_limite_tokens = (date.today() + timedelta(days=DIAS_ALERTA_CERTIFICADO)).isoformat()
    tokens_por_vencer = cursor.execute("""
        SELECT COUNT(*) FROM certificados_digitales
        WHERE estado = 'VIGENTE' AND fecha_caducidad <= ?
    """, (fecha_limite_tokens,)).fetchone()[0]
    conn.close()

    return render_template("inicio.html", 
                           total_equipos=total_equipos,
                           total_moviles=total_moviles,
                           total_tokens=total_tokens,
                           total_informaticos=total_informaticos,
                           total_mobiliario=total_mobiliario,
                           equipos_prestamo=equipos_prestamo,
                           total_personal=total_personal,
                           tareas_pendientes=tareas_pendientes,
                           tareas_hoy=tareas_hoy,
                           tokens_vigentes=tokens_vigentes,
                           tokens_por_vencer=tokens_por_vencer,
                           total_documentos=total_documentos)


@app.route("/pausa-activa")
@permiso_requerido("pausa_activa", "ver")
@login_required
def pausa_activa():
    return render_template("pausa_activa.html")


def validar_estado_bienes_patrimoniales(payload):
    if not isinstance(payload, dict):
        raise ValueError("El formato del inventario patrimonial no es válido.")

    assets = payload.get("assets")
    rooms = payload.get("rooms")
    if not isinstance(assets, list) or len(assets) > 10000:
        raise ValueError("La lista de bienes no es válida o supera el máximo permitido.")
    if not isinstance(rooms, dict):
        raise ValueError("La lista de ambientes no es válida.")

    floor_labels = {
        1: "Piso 1 - Recepción, Mesa de Partes y Coordinación",
        2: "Piso 2 - Asesoría Legal, Administración y Supervisión",
        3: "Piso 3 - Dirección / JUT y Coordinación Técnica",
        6: "Piso 6 - Auditorio Institucional y Archivo Central",
    }
    configured_floors = payload.get("floors")
    if configured_floors is None:
        discovered_floors = {1, 2, 3, 6}
        for bien in assets:
            if isinstance(bien, dict):
                try:
                    discovered_floors.add(int(bien.get("floor")))
                except (TypeError, ValueError, OverflowError):
                    pass
        for floor_key in rooms:
            try:
                discovered_floors.add(int(floor_key))
            except (TypeError, ValueError, OverflowError):
                pass
        configured_floors = [
            {"number": number, "label": floor_labels.get(number, f"Piso {number}")}
            for number in sorted(discovered_floors)
        ]
    if not isinstance(configured_floors, list) or not 1 <= len(configured_floors) <= 50:
        raise ValueError("Debe configurar entre 1 y 50 pisos.")

    pisos_validados = []
    pisos_habilitados = set()
    for piso_config in configured_floors:
        if not isinstance(piso_config, dict):
            raise ValueError("La configuración de uno de los pisos no es válida.")
        numero_piso = piso_config.get("number")
        if (
            type(numero_piso) is not int
            or not 1 <= numero_piso <= 100
            or numero_piso in pisos_habilitados
        ):
            raise ValueError("Cada piso debe tener un número único entre 1 y 100.")
        etiqueta_piso = str(piso_config.get("label", "")).strip()
        if not etiqueta_piso or len(etiqueta_piso) > 120:
            raise ValueError("La etiqueta de cada piso es obligatoria y admite hasta 120 caracteres.")
        pisos_habilitados.add(numero_piso)
        pisos_validados.append({"number": numero_piso, "label": etiqueta_piso})
    pisos_validados.sort(key=lambda piso: piso["number"])

    building = payload.get("building") or {}
    if not isinstance(building, dict):
        raise ValueError("La configuración del perímetro estructural no es válida.")
    nombre_edificio = str(building.get("name", "Edificio UT Apurímac")).strip()
    etiqueta_norte = str(building.get("northLabel", "NORTE")).strip()
    if not nombre_edificio or len(nombre_edificio) > 120:
        raise ValueError("El nombre del edificio es obligatorio y admite hasta 120 caracteres.")
    if not etiqueta_norte or len(etiqueta_norte) > 40:
        raise ValueError("La etiqueta de orientación es obligatoria y admite hasta 40 caracteres.")
    try:
        ancho_plano = float(building.get("width", 1150))
        alto_plano = float(building.get("height", 750))
        ancho_metros = float(building.get("widthMeters", 115))
        alto_metros = float(building.get("heightMeters", 75))
    except (TypeError, ValueError, OverflowError) as error:
        raise ValueError("Las dimensiones del edificio deben ser numéricas.") from error
    if (
        not all(math.isfinite(value) for value in (ancho_plano, alto_plano, ancho_metros, alto_metros))
        or not 400 <= ancho_plano <= 50000
        or not 300 <= alto_plano <= 50000
        or not ancho_plano.is_integer()
        or not alto_plano.is_integer()
        or not 1 <= ancho_metros <= 10000
        or not 1 <= alto_metros <= 10000
    ):
        raise ValueError("El perímetro debe medir 400–50000 px por 300–50000 px y 1–10000 m por lado.")
    edificio_validado = {
        "name": nombre_edificio,
        "width": int(ancho_plano),
        "height": int(alto_plano),
        "widthMeters": ancho_metros,
        "heightMeters": alto_metros,
        "northLabel": etiqueta_norte,
    }

    campos_bien = {
        "id": 100,
        "code": 100,
        "title": 250,
        "type": 50,
        "brand": 120,
        "model": 120,
        "serial": 150,
        "user": 180,
        "condition": 30,
        "room": 150,
        "notes": 1000,
    }
    ids_bienes = set()
    bienes_validados = []
    for bien in assets:
        if not isinstance(bien, dict):
            raise ValueError("Uno de los bienes tiene un formato no válido.")
        bien_id = str(bien.get("id", "")).strip()
        if not bien_id or len(bien_id) > campos_bien["id"] or bien_id in ids_bienes:
            raise ValueError("Cada bien debe tener un identificador único.")
        ids_bienes.add(bien_id)
        floor_value = bien.get("floor")
        placed = bien.get("placed")
        try:
            if isinstance(floor_value, bool):
                raise ValueError
            piso = int(floor_value)
            x = float(bien.get("x", 0))
            y = float(bien.get("y", 0))
            rotation = float(bien.get("rotation", 0))
        except (TypeError, ValueError, OverflowError) as error:
            raise ValueError("La ubicación de uno de los bienes no es válida.") from error
        if (
            piso not in pisos_habilitados
            or (isinstance(floor_value, float) and not floor_value.is_integer())
            or not isinstance(placed, bool)
            or not all(math.isfinite(value) for value in (x, y, rotation))
        ):
            raise ValueError("El piso o la ubicación de uno de los bienes no es válida.")
        if abs(x) > 50000 or abs(y) > 50000 or abs(rotation) > 3600:
            raise ValueError("La ubicación de uno de los bienes supera el rango permitido.")

        bien_validado = {
            "id": bien_id,
            "floor": piso,
            "x": x,
            "y": y,
            "rotation": rotation,
            "placed": placed,
        }
        for campo, limite in campos_bien.items():
            if campo == "id":
                continue
            valor = str(bien.get(campo, "") or "").strip()
            if len(valor) > limite:
                raise ValueError(f"El campo {campo} de uno de los bienes supera el límite permitido.")
            bien_validado[campo] = valor
        equipo_id = bien.get("equipo_id")
        if equipo_id is not None and (
            type(equipo_id) is not int or equipo_id <= 0
        ):
            raise ValueError("El identificador del equipo vinculado no es válido.")
        catalog_dirty = bien.get("catalog_dirty", False)
        if not isinstance(catalog_dirty, bool):
            raise ValueError("El indicador de cambios del catálogo no es válido.")
        bien_validado["equipo_id"] = equipo_id
        bien_validado["catalog_dirty"] = catalog_dirty
        bienes_validados.append(bien_validado)

    ambientes_validados = {}
    for piso_key, ambientes in rooms.items():
        try:
            piso = int(piso_key)
        except (TypeError, ValueError, OverflowError) as error:
            raise ValueError("Se recibió un piso no válido para los ambientes.") from error
        if piso not in pisos_habilitados or not isinstance(ambientes, list) or len(ambientes) > 100:
            raise ValueError("La lista de ambientes de un piso no es válida.")
        lista_ambientes = []
        ids_ambientes = set()
        for ambiente in ambientes:
            if not isinstance(ambiente, dict):
                raise ValueError("Uno de los ambientes tiene un formato no válido.")
            ambiente_id = str(ambiente.get("id", "")).strip()
            nombre = str(ambiente.get("name", "")).strip()
            color = str(ambiente.get("color", "")).strip()
            if not ambiente_id or len(ambiente_id) > 100 or ambiente_id in ids_ambientes:
                raise ValueError("Cada ambiente debe tener un identificador único.")
            ids_ambientes.add(ambiente_id)
            if not nombre or len(nombre) > 150:
                raise ValueError("El nombre de un ambiente está vacío o supera el límite permitido.")
            if not re.fullmatch(r"border-[a-z]+-\d+(?:/\d+)? bg-[a-z]+-\d+(?:/\d+)?", color):
                raise ValueError("El color de uno de los ambientes no es válido.")
            try:
                x = float(ambiente.get("x"))
                y = float(ambiente.get("y"))
                width = float(ambiente.get("width"))
                height = float(ambiente.get("height"))
            except (TypeError, ValueError, OverflowError) as error:
                raise ValueError("La ubicación de uno de los ambientes no es válida.") from error
            if (
                not all(math.isfinite(value) for value in (x, y, width, height))
                or abs(x) > 50000
                or abs(y) > 50000
                or width <= 0
                or height <= 0
                or width > 50000
                or height > 50000
            ):
                raise ValueError("La ubicación de uno de los ambientes supera el rango permitido.")
            lista_ambientes.append({
                "id": ambiente_id,
                "name": nombre,
                "x": x,
                "y": y,
                "width": width,
                "height": height,
                "color": color,
            })
        ambientes_validados[str(piso)] = lista_ambientes

    for piso in pisos_habilitados:
        ambientes_validados.setdefault(str(piso), [])
    return {
        "assets": bienes_validados,
        "rooms": ambientes_validados,
        "floors": pisos_validados,
        "building": edificio_validado,
    }

def _leer_estado_bienes_patrimoniales(conn):
    fila = conn.execute(
        "SELECT estado_json, version FROM bienes_patrimoniales_estado WHERE id = 1"
    ).fetchone()
    if not fila:
        return None
    try:
        return {
            "state": json.loads(fila["estado_json"]),
            "version": fila["version"],
        }
    except (TypeError, ValueError) as error:
        app.logger.exception("No se pudo interpretar el estado de bienes patrimoniales.")
        raise RuntimeError("El estado guardado del inventario patrimonial está dañado.") from error


def _tipo_equipo_para_cad(descripcion):
    """Clasifica la descripción del bien en un tipo visual específico para el plano CAD."""
    texto = unicodedata.normalize("NFD", str(descripcion or "").lower())
    texto = "".join(caracter for caracter in texto if unicodedata.category(caracter) != "Mn")
    tipos = (
        (("laptop", "portatil", "notebook"), "laptop"),
        (("unidad central", "cpu", "computadora", "pc "), "pc"),
        (("televisor", "smart tv"), "televisor"),
        (("monitor", "pantalla"), "monitor"),
        (("teclado", "keyboard"), "teclado"),
        (("capturador de imagen", "scanner", "escaner"), "scanner"),
        (("impresora", "multifuncional", "copiadora"), "impresora"),
        (("videocamara", "videoconferencia", "camara", "webcam"), "camara"),
        (("telefono", "voz ip", "voip"), "telefono"),
        (("proyector", "proyeccion multimedia"), "proyector"),
        (("disco duro", "almacenamiento"), "disco"),
        (("lectora", "tarjeta inteligente"), "lectora"),
        (("switch", "router", "servidor"), "switch"),
        (("escritorio", "mesa"), "escritorio"),
        (("silla", "sillon"), "silla"),
        (("archivador", "estante", "armario", "credensa"), "archivador"),
    )
    return next(
        (tipo for palabras, tipo in tipos if any(palabra in texto for palabra in palabras)),
        "otro",
    )


def _bienes_cad_desde_catalogo(conn, estado_legacy=None):
    ubicaciones = {
        fila["equipo_id"]: fila
        for fila in conn.execute(
            "SELECT equipo_id, piso, x, y, rotacion, ambiente, en_plano "
            "FROM bienes_patrimoniales_ubicaciones"
        ).fetchall()
    }
    legado_por_codigo = {}
    if isinstance(estado_legacy, dict):
        for bien in estado_legacy.get("assets", []):
            if isinstance(bien, dict):
                codigo = normalizar_identificador_equipo(bien.get("code"))
                if codigo:
                    legado_por_codigo.setdefault(codigo, bien)

    filas = conn.execute("""
        SELECT e.id, e.codigo_margesi, e.codigo_interno, e.descripcion,
               e.tipo_equipo, e.marca, e.modelo, e.serie_medidas, e.numero_serie,
               e.estado_conservacion, e.observaciones, e.estado,
               p.id AS prestamo_id,
               TRIM(COALESCE(t.nombres, '') || ' ' ||
                    COALESCE(t.apellido_paterno, '') || ' ' ||
                    COALESCE(t.apellido_materno, '')) AS custodio
        FROM equipos e
        LEFT JOIN prestamos p ON p.equipo_id = e.id AND p.estado = 'ACTIVO'
        LEFT JOIN trabajadores t ON t.id = p.trabajador_id
        WHERE e.categoria IN ('MOBILIARIO', 'INFORMATICOS')
        ORDER BY e.id
    """).fetchall()

    resultado = []
    for fila in filas:
        equipo_id = fila["id"]
        codigo = fila["codigo_margesi"] or fila["codigo_interno"] or ""
        legacy = legado_por_codigo.get(normalizar_identificador_equipo(codigo), {})
        ubicacion = ubicaciones.get(equipo_id)
        custodio = fila["custodio"] or ""
        responsable = custodio or (
            "EN ALMACÉN" if fila["estado"] == "EN ALMACEN"
            else fila["estado"] or "SIN ASIGNAR"
        )
        piso = (
            ubicacion["piso"] if ubicacion
            else legacy.get("floor", 1)
        )
        try:
            piso = int(piso)
        except (TypeError, ValueError, OverflowError):
            piso = 1
        resultado.append({
            "id": f"equipo_{equipo_id}",
            "equipo_id": equipo_id,
            "code": codigo,
            "title": fila["descripcion"] or fila["tipo_equipo"] or "Bien patrimonial",
            "type": _tipo_equipo_para_cad(fila["descripcion"] or fila["tipo_equipo"]),
            "brand": fila["marca"] or "",
            "model": fila["modelo"] or "",
            "serial": fila["serie_medidas"] or fila["numero_serie"] or "",
            "user": responsable,
            "loan_status": fila["estado"] or "EN ALMACEN",
            "prestamo_id": fila["prestamo_id"],
            "condition": fila["estado_conservacion"] or "BUENO",
            "room": ubicacion["ambiente"] if ubicacion else legacy.get("room", ""),
            "placed": bool(ubicacion["en_plano"]) if ubicacion else bool(legacy.get("placed", False)),
            "x": ubicacion["x"] if ubicacion else legacy.get("x", 0),
            "y": ubicacion["y"] if ubicacion else legacy.get("y", 0),
            "rotation": ubicacion["rotacion"] if ubicacion else legacy.get("rotation", 0),
            "floor": piso,
            "notes": fila["observaciones"] or "",
        })
    return resultado


def _guardar_bienes_cad(conn, estado, usuario_id):
    for bien in estado["assets"]:
        equipo_id = bien["equipo_id"]
        if bien["catalog_dirty"]:
            codigo = bien["code"].strip()
            descripcion = bien["title"].strip()
            if not codigo or not descripcion:
                raise ValueError("El código y la descripción son obligatorios para guardar un bien en MOBILIARIO.")
            if len(codigo) > 100 or len(descripcion) > 250:
                raise ValueError("El código o la descripción superan el límite permitido.")
            if buscar_equipo_por_codigo(conn.cursor(), codigo, equipo_id):
                raise ValueError(f"El código {codigo} ya existe en el inventario compartido.")

            if equipo_id is None:
                cursor = conn.execute("""
                    INSERT INTO equipos (
                        codigo_margesi, codigo_interno, categoria, tipo_equipo, descripcion,
                        marca, modelo, serie_medidas, numero_serie, estado_conservacion,
                        observaciones, estado
                    )
                    VALUES (?, ?, 'MOBILIARIO', ?, ?, ?, ?, ?, ?, ?, ?, 'EN ALMACEN')
                """, (
                    codigo, codigo, descripcion, descripcion,
                    bien["brand"], bien["model"], bien["serial"], bien["serial"],
                    bien["condition"] or "BUENO", bien["notes"],
                ))
                equipo_id = cursor.lastrowid
                bien["equipo_id"] = equipo_id
            else:
                equipo = conn.execute(
                    "SELECT categoria FROM equipos WHERE id = ?",
                    (equipo_id,),
                ).fetchone()
                if not equipo or equipo["categoria"] not in ("MOBILIARIO", "INFORMATICOS"):
                    raise ValueError("El bien vinculado ya no pertenece al inventario de MOBILIARIO / INFORMATICOS.")
                conn.execute("""
                    UPDATE equipos
                    SET codigo_margesi = ?, codigo_interno = ?, tipo_equipo = ?,
                        descripcion = ?, marca = ?, modelo = ?, serie_medidas = ?,
                        numero_serie = ?, estado_conservacion = ?, observaciones = ?
                    WHERE id = ?
                """, (
                    codigo, codigo, descripcion, descripcion, bien["brand"], bien["model"],
                    bien["serial"], bien["serial"], bien["condition"] or "BUENO",
                    bien["notes"], equipo_id,
                ))

        if equipo_id is not None:
            equipo = conn.execute(
                "SELECT categoria FROM equipos WHERE id = ?",
                (equipo_id,),
            ).fetchone()
            if not equipo or equipo["categoria"] not in ("MOBILIARIO", "INFORMATICOS"):
                raise ValueError("El bien vinculado ya no pertenece al inventario de MOBILIARIO / INFORMATICOS.")
            conn.execute("""
                INSERT INTO bienes_patrimoniales_ubicaciones (
                    equipo_id, piso, x, y, rotacion, ambiente, en_plano
                )
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(equipo_id) DO UPDATE SET
                    piso = excluded.piso,
                    x = excluded.x,
                    y = excluded.y,
                    rotacion = excluded.rotacion,
                    ambiente = excluded.ambiente,
                    en_plano = excluded.en_plano
            """, (
                equipo_id, bien["floor"], bien["x"], bien["y"], bien["rotation"],
                bien["room"], int(bien["placed"]),
            ))

    estado_persistido = dict(estado)
    estado_persistido["assets"] = []
    estado_previo = _leer_estado_bienes_patrimoniales(conn)
    if estado_previo:
        legacy_assets = estado_previo["state"].get("legacy_assets")
        if not isinstance(legacy_assets, list):
            legacy_assets = estado_previo["state"].get("assets", [])
        if legacy_assets:
            estado_persistido["legacy_assets"] = legacy_assets
    estado_json = json.dumps(estado_persistido, ensure_ascii=False, separators=(",", ":"))
    conn.execute("""
        INSERT INTO bienes_patrimoniales_estado (
            id, estado_json, version, actualizado_por, actualizado_el
        )
        VALUES (1, ?, 1, ?, CURRENT_TIMESTAMP)
        ON CONFLICT(id) DO UPDATE SET
            estado_json = excluded.estado_json,
            version = bienes_patrimoniales_estado.version + 1,
            actualizado_por = excluded.actualizado_por,
            actualizado_el = CURRENT_TIMESTAMP
    """, (estado_json, usuario_id))


@app.route("/bienes-patrimoniales")
@permiso_requerido("bienes_patrimoniales", "ver")
@login_required
def bienes_patrimoniales():
    return render_template(
        "bienes_patrimoniales.html",
        puede_modificar=usuario_tiene_permiso("bienes_patrimoniales", "modificar"),
        puede_modificar_inventario=usuario_tiene_permiso("prestamos", "modificar"),
    )

@app.route("/api/bienes-patrimoniales/estado", methods=["GET", "POST"])
@login_required
def api_bienes_patrimoniales_estado():
    if request.method == "GET":
        if not usuario_tiene_permiso("bienes_patrimoniales", "ver"):
            return jsonify(error="No tiene permiso para consultar el inventario patrimonial."), 403
        conn = get_db()
        try:
            estado_guardado = _leer_estado_bienes_patrimoniales(conn)
            if not estado_guardado:
                return jsonify(
                    state=None,
                    assets=_bienes_cad_desde_catalogo(conn),
                    version=0,
                )
            estado_guardado["state"]["assets"] = _bienes_cad_desde_catalogo(
                conn, estado_guardado["state"]
            )
            return jsonify(**estado_guardado)
        finally:
            conn.close()

    if not usuario_tiene_permiso("bienes_patrimoniales", "modificar"):
        return jsonify(error="No tiene permiso para modificar el inventario patrimonial."), 403
    payload = request.get_json(silent=True)
    try:
        estado = validar_estado_bienes_patrimoniales(payload)
    except ValueError as error:
        return jsonify(error=str(error)), 400
    if any(bien["catalog_dirty"] for bien in estado["assets"]) and not usuario_tiene_permiso(
        "prestamos", "modificar"
    ):
        return jsonify(
            error="Se requiere permiso para modificar Préstamos / Mobiliario al editar los datos del inventario."
        ), 403
    version = payload.get("version") if isinstance(payload, dict) else None
    if type(version) is not int or version < 1:
        return jsonify(error="La versión del inventario no es válida. Recargue la página."), 400

    conn = get_db()
    try:
        conn.execute("BEGIN IMMEDIATE")
        estado_actual = _leer_estado_bienes_patrimoniales(conn)
        if not estado_actual or estado_actual["version"] != version:
            conn.rollback()
            return jsonify(
                error="Otro usuario actualizó el inventario. Recargue la página para evitar sobrescribir sus cambios."
            ), 409
        _guardar_bienes_cad(conn, estado, session.get("usuario_id"))
        conn.commit()
        estado_guardado = _leer_estado_bienes_patrimoniales(conn)
        estado_guardado["state"]["assets"] = _bienes_cad_desde_catalogo(
            conn, estado_guardado["state"]
        )
        return jsonify(
            **estado_guardado,
            asset_ids={
                bien["id"]: bien["equipo_id"]
                for bien in estado["assets"]
                if bien["equipo_id"] is not None
            },
        )
    except ValueError as error:
        conn.rollback()
        return jsonify(error=str(error)), 400
    finally:
        conn.close()


@app.route("/api/bienes-patrimoniales/pisos", methods=["POST"])
@login_required
def api_bienes_patrimoniales_pisos():
    """Guarda directamente la configuración de pisos en Bienes Patrimoniales CAD."""
    if not usuario_tiene_permiso("bienes_patrimoniales", "modificar"):
        return jsonify(error="No tiene permiso para modificar los pisos."), 403

    payload = request.get_json(silent=True) or {}
    floors = payload.get("floors")
    if not isinstance(floors, list) or not 1 <= len(floors) <= 50:
        return jsonify(error="Debe configurar entre 1 y 50 pisos."), 400

    pisos_validados = []
    vistos = set()
    for p in floors:
        if not isinstance(p, dict):
            return jsonify(error="Formato de piso no válido."), 400
        num = p.get("number")
        if type(num) is not int or not 1 <= num <= 100 or num in vistos:
            return jsonify(error="Número de piso inválido o duplicado."), 400
        lbl = str(p.get("label") or "").strip()
        if not lbl or len(lbl) > 120:
            return jsonify(error="La etiqueta del piso es obligatoria (máx. 120 caracteres)."), 400
        vistos.add(num)
        pisos_validados.append({"number": num, "label": lbl})
    pisos_validados.sort(key=lambda x: x["number"])

    conn = get_db()
    try:
        conn.execute("BEGIN IMMEDIATE")
        actual = _leer_estado_bienes_patrimoniales(conn)
        if not actual:
            conn.rollback()
            return jsonify(error="El plano CAD aún no ha sido inicializado."), 400
        state = actual["state"]
        state["floors"] = pisos_validados
        rooms = state.get("rooms") or {}
        for p in pisos_validados:
            rooms.setdefault(str(p["number"]), [])
        state["rooms"] = rooms
        conn.execute("""
            INSERT INTO bienes_patrimoniales_estado (
                id, estado_json, version, actualizado_por, actualizado_el
            )
            VALUES (1, ?, 1, ?, CURRENT_TIMESTAMP)
            ON CONFLICT(id) DO UPDATE SET
                estado_json = excluded.estado_json,
                version = bienes_patrimoniales_estado.version + 1,
                actualizado_por = excluded.actualizado_por,
                actualizado_el = CURRENT_TIMESTAMP
        """, (json.dumps(state, ensure_ascii=False), session.get("usuario_id")))
        conn.commit()
        nuevo = _leer_estado_bienes_patrimoniales(conn)
        return jsonify(ok=True, floors=pisos_validados, version=nuevo["version"])
    finally:
        conn.close()


@app.route("/api/bienes-patrimoniales/ambientes", methods=["POST"])
@login_required
def api_bienes_patrimoniales_ambientes():
    """Guarda directamente los ambientes (oficinas) por piso en Bienes Patrimoniales CAD."""
    if not usuario_tiene_permiso("bienes_patrimoniales", "modificar"):
        return jsonify(error="No tiene permiso para modificar los ambientes."), 403

    payload = request.get_json(silent=True) or {}
    rooms = payload.get("rooms")
    if not isinstance(rooms, dict):
        return jsonify(error="La lista de ambientes no es válida."), 400

    conn = get_db()
    try:
        conn.execute("BEGIN IMMEDIATE")
        actual = _leer_estado_bienes_patrimoniales(conn)
        if not actual:
            conn.rollback()
            return jsonify(error="El plano CAD aún no ha sido inicializado."), 400
        state = actual["state"]
        pisos_habilitados = {int(f["number"]) for f in (state.get("floors") or []) if isinstance(f, dict) and "number" in f}

        ambientes_validados = {}
        for piso_key, ambientes in rooms.items():
            try:
                piso = int(piso_key)
            except (TypeError, ValueError, OverflowError) as error:
                conn.rollback()
                return jsonify(error="Se recibió un piso no válido para los ambientes."), 400
            if piso not in pisos_habilitados or not isinstance(ambientes, list) or len(ambientes) > 100:
                conn.rollback()
                return jsonify(error="La lista de ambientes de un piso no es válida."), 400
            lista_ambientes = []
            ids_ambientes = set()
            for ambiente in ambientes:
                if not isinstance(ambiente, dict):
                    conn.rollback()
                    return jsonify(error="Uno de los ambientes tiene formato no válido."), 400
                ambiente_id = str(ambiente.get("id", "")).strip()
                nombre = str(ambiente.get("name", "")).strip()
                color = str(ambiente.get("color", "border-blue-500 bg-blue-500/10")).strip()
                if not ambiente_id or len(ambiente_id) > 100 or ambiente_id in ids_ambientes:
                    conn.rollback()
                    return jsonify(error="Cada ambiente debe tener un identificador único."), 400
                ids_ambientes.add(ambiente_id)
                if not nombre or len(nombre) > 150:
                    conn.rollback()
                    return jsonify(error="El nombre del ambiente es obligatorio (máx. 150 caracteres)."), 400
                try:
                    x = float(ambiente.get("x") or 0)
                    y = float(ambiente.get("y") or 0)
                    width = float(ambiente.get("width") or 340)
                    height = float(ambiente.get("height") or 260)
                except (TypeError, ValueError, OverflowError):
                    conn.rollback()
                    return jsonify(error="Las dimensiones o coordenadas del ambiente no son válidas."), 400
                lista_ambientes.append({
                    "id": ambiente_id,
                    "name": nombre,
                    "x": x,
                    "y": y,
                    "width": width,
                    "height": height,
                    "color": color,
                })
            ambientes_validados[str(piso)] = lista_ambientes

        for piso in pisos_habilitados:
            ambientes_validados.setdefault(str(piso), [])
        state["rooms"] = ambientes_validados

        conn.execute("""
            INSERT INTO bienes_patrimoniales_estado (
                id, estado_json, version, actualizado_por, actualizado_el
            )
            VALUES (1, ?, 1, ?, CURRENT_TIMESTAMP)
            ON CONFLICT(id) DO UPDATE SET
                estado_json = excluded.estado_json,
                version = bienes_patrimoniales_estado.version + 1,
                actualizado_por = excluded.actualizado_por,
                actualizado_el = CURRENT_TIMESTAMP
        """, (json.dumps(state, ensure_ascii=False), session.get("usuario_id")))
        conn.commit()
        nuevo = _leer_estado_bienes_patrimoniales(conn)
        return jsonify(ok=True, rooms=ambientes_validados, version=nuevo["version"])
    finally:
        conn.close()


@app.route("/api/bienes-patrimoniales/inicializar", methods=["POST"])
@login_required
def api_inicializar_bienes_patrimoniales():
    if not usuario_tiene_permiso("bienes_patrimoniales", "modificar"):
        return jsonify(error="No tiene permiso para inicializar el inventario patrimonial."), 403
    try:
        estado = validar_estado_bienes_patrimoniales(request.get_json(silent=True))
    except ValueError as error:
        return jsonify(error=str(error)), 400
    if any(bien["catalog_dirty"] for bien in estado["assets"]) and not usuario_tiene_permiso(
        "prestamos", "modificar"
    ):
        return jsonify(
            error="Se requiere permiso para modificar Préstamos / Mobiliario al editar los datos del inventario."
        ), 403

    conn = get_db()
    try:
        conn.execute("BEGIN IMMEDIATE")
        existente = _leer_estado_bienes_patrimoniales(conn)
        if existente:
            conn.rollback()
            existente["state"]["assets"] = _bienes_cad_desde_catalogo(
                conn, existente["state"]
            )
            return jsonify(**existente)
        _guardar_bienes_cad(conn, estado, session.get("usuario_id"))
        conn.commit()
        estado_guardado = _leer_estado_bienes_patrimoniales(conn)
        estado_guardado["state"]["assets"] = _bienes_cad_desde_catalogo(
            conn, estado_guardado["state"]
        )
        return jsonify(**estado_guardado)
    except ValueError as error:
        conn.rollback()
        return jsonify(error=str(error)), 400
    finally:
        conn.close()

# ================= BIBLIOTECA VIRTUAL PAE UT APURIMAC =================
def normalizar_nombre_evento_biblioteca(valor):
    return str(valor or "").strip().upper()


@app.route("/biblioteca")
@permiso_requerido("biblioteca", "ver")
@login_required
def ver_biblioteca():
    busqueda = request.args.get("q", "").strip()
    conn = get_biblioteca_db()
    if busqueda:
        patron = f"%{normalizar_texto_busqueda(busqueda)}%"
        registros = conn.execute("""
            SELECT * FROM biblioteca_pae
            WHERE NORMALIZAR_BUSQUEDA(fecha_publicacion) LIKE ?
               OR NORMALIZAR_BUSQUEDA(nombre_evento) LIKE ?
               OR NORMALIZAR_BUSQUEDA(link) LIKE ?
               OR NORMALIZAR_BUSQUEDA(observaciones) LIKE ?
            ORDER BY id DESC
        """, (patron, patron, patron, patron)).fetchall()
    else:
        registros = conn.execute("SELECT * FROM biblioteca_pae ORDER BY id DESC").fetchall()
    total = conn.execute("SELECT COUNT(*) FROM biblioteca_pae").fetchone()[0]
    conn.close()
    return render_template("biblioteca.html", registros=registros, busqueda=busqueda,
                           total_biblioteca=total)

@app.route("/biblioteca/nuevo", methods=["POST"])
@permiso_requerido("biblioteca", "modificar")
@login_required
def nuevo_registro_biblioteca():
    evento = normalizar_nombre_evento_biblioteca(request.form.get("nombre_evento"))
    link = request.form.get("link", "").strip()
    if not evento or not link:
        flash("El nombre del evento y el link son obligatorios.", "warning")
        return redirect(url_for("ver_biblioteca"))
    try:
        fecha_publicacion = validar_fecha_formulario(
            request.form.get("fecha_publicacion"), "la fecha de publicación"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_biblioteca"))
    conn = get_biblioteca_db()
    conn.execute("""
        INSERT INTO biblioteca_pae (fecha_publicacion, nombre_evento, link, observaciones)
        VALUES (?, ?, ?, ?)
    """, (fecha_publicacion, evento, link,
          request.form.get("observaciones", "").strip()))
    conn.commit()
    conn.close()
    flash("Registro agregado a la Biblioteca Virtual.", "success")
    return redirect(url_for("ver_biblioteca"))

@app.route("/biblioteca/editar/<int:registro_id>", methods=["POST"])
@permiso_requerido("biblioteca", "modificar")
@login_required
def editar_registro_biblioteca(registro_id):
    evento = normalizar_nombre_evento_biblioteca(request.form.get("nombre_evento"))
    link = request.form.get("link", "").strip()
    if not evento or not link:
        flash("El nombre del evento y el link son obligatorios.", "warning")
        return redirect(url_for("ver_biblioteca"))
    try:
        fecha_publicacion = validar_fecha_formulario(
            request.form.get("fecha_publicacion"), "la fecha de publicación"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_biblioteca"))

    conn = get_biblioteca_db()
    existente = conn.execute(
        "SELECT id FROM biblioteca_pae WHERE id = ?", (registro_id,)
    ).fetchone()
    if not existente:
        conn.close()
        flash("No se encontró el registro seleccionado.", "danger")
        return redirect(url_for("ver_biblioteca"))

    conn.execute("""
        UPDATE biblioteca_pae
        SET fecha_publicacion = ?, nombre_evento = ?, link = ?, observaciones = ?
        WHERE id = ?
    """, (
        fecha_publicacion,
        evento,
        link,
        request.form.get("observaciones", "").strip(),
        registro_id,
    ))
    conn.commit()
    conn.close()
    flash("Registro actualizado en la Biblioteca Virtual.", "success")
    return redirect(url_for("ver_biblioteca"))

@app.route("/biblioteca/importar", methods=["POST"])
@permiso_requerido("biblioteca", "modificar")
@login_required
def importar_biblioteca_excel():
    archivo = request.files.get("archivo_biblioteca")
    if not archivo or not archivo.filename.lower().endswith(".xlsx"):
        flash("Seleccione un archivo Excel .xlsx válido.", "danger")
        return redirect(url_for("ver_biblioteca"))
    try:
        ruta_archivo, _ = guardar_archivo_subido(archivo, BIBLIOTECA_FOLDER, {".xlsx"})
        cantidad, omitidos = importar_registros_biblioteca(ruta_archivo)
        flash(f"Se importaron {cantidad} registros. Filas omitidas: {omitidos}.", "success")
    except ValueError as error:
        flash(str(error), "danger")
    except Exception as error:
        flash(f"No se pudo importar el archivo: {error}", "danger")
    return redirect(url_for("ver_biblioteca"))

def normalizar_encabezado(valor):
    texto = unicodedata.normalize("NFKD", str(valor or ""))
    texto = "".join(caracter for caracter in texto if not unicodedata.combining(caracter))
    return re.sub(r"[^a-z0-9]", "", texto.lower())

def convertir_fecha_biblioteca(valor):
    if valor in (None, ""):
        return ""
    if isinstance(valor, (datetime, date)):
        return valor.strftime("%Y-%m-%d")
    if isinstance(valor, (int, float)):
        try:
            return openpyxl.utils.datetime.from_excel(valor).date().isoformat()
        except (TypeError, ValueError, OverflowError) as error:
            raise ValueError("La fecha de publicación del Excel no es válida.") from error
    texto = str(valor).strip()
    for formato in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(texto, formato).date().isoformat()
        except ValueError:
            continue
    raise ValueError("La fecha de publicación del Excel no es válida.")

def importar_registros_biblioteca(ruta_archivo):
    libro = openpyxl.load_workbook(ruta_archivo, read_only=True, data_only=True)
    hoja = libro.active
    filas = hoja.iter_rows(values_only=True)
    encabezados = None
    fila_encabezados = None
    for numero, fila in enumerate(filas):
        normalizados = [normalizar_encabezado(valor) for valor in fila]
        tiene_evento = any(valor in (
            "nombredelaponencia", "nombredeponencia", "nombredeevento",
            "nombreevento", "evento", "titulo", "ponencia"
        ) for valor in normalizados)
        tiene_link = any(valor in ("link", "enlace", "url", "direccion") for valor in normalizados)
        if tiene_evento and tiene_link:
            encabezados = normalizados
            fila_encabezados = numero
            break
    if encabezados is None:
        raise ValueError("No se encontraron encabezados reconocibles. Use nombre del evento o ponencia y link; la fecha y las observaciones son opcionales.")

    def buscar_indice(opciones):
        for opcion in opciones:
            if opcion in encabezados:
                return encabezados.index(opcion)
        return None

    indice_fecha = buscar_indice((
        "fechadegrabacionpublicacion", "fechadegrabacion", "fechapublicacion", "fecha"
    ))
    indice_evento = buscar_indice((
        "nombredelaponencia", "nombredeponencia", "nombredeevento",
        "nombreevento", "evento", "titulo", "ponencia"
    ))
    indice_link = buscar_indice(("link", "enlace", "url", "direccion"))
    indice_observaciones = buscar_indice(("observacion", "observaciones", "comentario", "notas"))
    if indice_evento is None or indice_link is None:
        raise ValueError("Faltan las columnas obligatorias de nombre de evento/ponencia y link.")

    conn = get_biblioteca_db()
    cantidad = 0
    omitidos = 0
    for fila in filas:
        valores = list(fila)
        evento = normalizar_nombre_evento_biblioteca(
            valores[indice_evento] if indice_evento < len(valores) else ""
        )
        link = str(valores[indice_link] or "").strip() if indice_link < len(valores) else ""
        if not evento and not link:
            continue
        if not evento or not link:
            omitidos += 1
            continue
        try:
            fecha = convertir_fecha_biblioteca(
                valores[indice_fecha] if indice_fecha is not None and indice_fecha < len(valores) else ""
            )
        except ValueError:
            omitidos += 1
            continue
        observaciones = str(valores[indice_observaciones] or "").strip() if indice_observaciones is not None and indice_observaciones < len(valores) else ""
        existente = conn.execute(
            "SELECT id FROM biblioteca_pae WHERE link = ?", (link,)
        ).fetchone()
        if existente:
            conn.execute("""
                UPDATE biblioteca_pae
                SET fecha_publicacion = ?, nombre_evento = ?, observaciones = ?
                WHERE id = ?
            """, (fecha, evento, observaciones, existente["id"]))
        else:
            conn.execute("INSERT INTO biblioteca_pae (fecha_publicacion, nombre_evento, link, observaciones) VALUES (?, ?, ?, ?)", (fecha, evento, link, observaciones))
        cantidad += 1
    conn.commit()
    conn.close()
    libro.close()
    return cantidad, omitidos

@app.route("/biblioteca/eliminar/<int:registro_id>", methods=["POST"])
@permiso_requerido("biblioteca", "eliminar")
@login_required
def eliminar_registro_biblioteca(registro_id):
    conn = get_biblioteca_db()
    conn.execute("DELETE FROM biblioteca_pae WHERE id = ?", (registro_id,))
    conn.commit()
    conn.close()
    flash("Registro eliminado.", "success")
    return redirect(url_for("ver_biblioteca"))

@app.route("/biblioteca/exportar-excel")
@permiso_requerido("biblioteca", "reportar")
@login_required
def exportar_biblioteca_excel():
    busqueda = request.args.get("q", "").strip()
    conn = get_biblioteca_db()
    if busqueda:
        patron = f"%{normalizar_texto_busqueda(busqueda)}%"
        filas = conn.execute("""
            SELECT fecha_publicacion, nombre_evento, link, observaciones
            FROM biblioteca_pae
            WHERE NORMALIZAR_BUSQUEDA(fecha_publicacion) LIKE ?
               OR NORMALIZAR_BUSQUEDA(nombre_evento) LIKE ?
               OR NORMALIZAR_BUSQUEDA(link) LIKE ?
               OR NORMALIZAR_BUSQUEDA(observaciones) LIKE ?
            ORDER BY id DESC
        """, (patron, patron, patron, patron)).fetchall()
    else:
        filas = conn.execute("SELECT fecha_publicacion, nombre_evento, link, observaciones FROM biblioteca_pae ORDER BY id DESC").fetchall()
    conn.close()
    libro = openpyxl.Workbook()
    hoja = libro.active
    hoja.title = "Biblioteca Virtual PAE"
    encabezados = ["FECHA DE GRABACIÓN/PUBLICACIÓN", "NOMBRE DEL EVENTO", "LINK", "OBSERVACIONES"]
    row_offset = agregar_encabezado_pae_excel(hoja, len(encabezados))
    fila_titulo = row_offset + 1
    fila_subtitulo = row_offset + 2
    fila_encabezados = row_offset + 3
    ultima_columna = openpyxl.utils.get_column_letter(len(encabezados))

    hoja.merge_cells(start_row=fila_titulo, start_column=1, end_row=fila_titulo, end_column=len(encabezados))
    titulo = hoja.cell(row=fila_titulo, column=1, value="BIBLIOTECA VIRTUAL PAE UT APURÍMAC")
    titulo.font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    titulo.fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    titulo.alignment = Alignment(horizontal="center", vertical="center")
    hoja.row_dimensions[fila_titulo].height = 28

    hoja.merge_cells(start_row=fila_subtitulo, start_column=1, end_row=fila_subtitulo, end_column=len(encabezados))
    subtitulo = hoja.cell(
        row=fila_subtitulo,
        column=1,
        value=f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  Total registros: {len(filas)}",
    )
    subtitulo.font = Font(name="Calibri", size=10, italic=True, color="1F4E79")
    subtitulo.alignment = Alignment(horizontal="center", vertical="center")

    for numero, encabezado in enumerate(encabezados, start=1):
        celda = hoja.cell(row=fila_encabezados, column=numero, value=encabezado)
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill(start_color="075985", end_color="075985", fill_type="solid")
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for numero_fila, fila in enumerate(filas, start=fila_encabezados + 1):
        datos = [
            fila["fecha_publicacion"] or "",
            fila["nombre_evento"] or "",
            fila["link"] or "",
            fila["observaciones"] or "",
        ]
        for numero_columna, valor in enumerate(datos, start=1):
            hoja.cell(row=numero_fila, column=numero_columna, value=valor)

    hoja.freeze_panes = hoja.cell(row=fila_encabezados + 1, column=1)
    hoja.auto_filter.ref = f"A{fila_encabezados}:{ultima_columna}{fila_encabezados + len(filas)}"
    for columna in hoja.columns:
        letra = openpyxl.utils.get_column_letter(columna[0].column)
        hoja.column_dimensions[letra].width = min(max(max(len(str(c.value or "")) for c in columna) + 3, 16), 70)
    buffer = BytesIO()
    libro.save(buffer)
    buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name=f"Biblioteca_Virtual_PAE_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ================= MÓDULO: MONITOR DE SGD (HISTORIAL POR FECHAS DE CORTE EN BD) =================
def inicio_periodo_sgd(fecha, frecuencia):
    if frecuencia == "ANUAL":
        return date(fecha.year, 1, 1)
    if frecuencia == "MENSUAL":
        return date(fecha.year, fecha.month, 1)
    return date(fecha.year, fecha.month, 1 if fecha.day <= 15 else 16)


def siguiente_periodo_sgd(inicio, frecuencia):
    if frecuencia == "ANUAL":
        return date(inicio.year + 1, 1, 1)
    if frecuencia == "MENSUAL":
        return date(inicio.year + (inicio.month == 12), inicio.month % 12 + 1, 1)
    if inicio.day == 1:
        return date(inicio.year, inicio.month, 16)
    return siguiente_periodo_sgd(date(inicio.year, inicio.month, 1), "MENSUAL")


def etiqueta_periodo_sgd(inicio, frecuencia):
    if frecuencia == "ANUAL":
        return str(inicio.year)
    if frecuencia == "MENSUAL":
        return inicio.strftime("%m/%Y")
    fin_quincena = (
        15 if inicio.day == 1
        else (siguiente_periodo_sgd(inicio, frecuencia) - timedelta(days=1)).day
    )
    return f"{inicio.day:02d}-{fin_quincena:02d}/{inicio.month:02d}/{inicio.year}"


def construir_dashboard_sgd(cortes, fecha_inicio, fecha_fin, frecuencia):
    cortes_por_periodo = {}
    cortes_detalle = []
    cortes_validos = 0
    for corte in cortes:
        try:
            fecha_corte = datetime.strptime(corte["fecha_corte"], "%d/%m/%Y %H:%M")
        except (TypeError, ValueError):
            app.logger.warning("Se omitió el corte SGD %s por fecha inválida.", corte["id"])
            continue
        if not fecha_inicio <= fecha_corte.date() <= fecha_fin:
            continue

        cortes_validos += 1
        periodo = inicio_periodo_sgd(fecha_corte.date(), frecuencia)
        detalle = {
            "id": corte["id"],
            "tipo": corte["tipo_estado"],
            "fecha": fecha_corte,
            "fecha_iso": fecha_corte.isoformat(timespec="minutes"),
            "fecha_texto": fecha_corte.strftime("%d/%m/%Y %H:%M"),
            "total": corte["gran_total"],
            "trabajadores": corte["total_trabajadores"],
            "archivo": corte["archivo_origen"] or "",
            "periodo": etiqueta_periodo_sgd(periodo, frecuencia),
            "variacion": None,
            "variacion_porcentaje": None,
        }
        cortes_detalle.append(detalle)
        por_tipo = cortes_por_periodo.setdefault(periodo, {})
        candidato = {
            "id": corte["id"],
            "fecha": fecha_corte,
            "total": corte["gran_total"],
        }
        existente = por_tipo.get(corte["tipo_estado"])
        if not existente or (fecha_corte, corte["id"]) > (existente["fecha"], existente["id"]):
            por_tipo[corte["tipo_estado"]] = candidato

    cortes_detalle.sort(key=lambda corte: (corte["fecha"], corte["id"]))
    historial_tipo = {"NO_LEIDOS": [], "RECIBIDOS": []}
    for corte in cortes_detalle:
        previos = historial_tipo[corte["tipo"]]
        if previos:
            anterior = previos[-1]["total"]
            corte["variacion"] = corte["total"] - anterior
            corte["variacion_porcentaje"] = (
                round(corte["variacion"] / anterior * 100, 1)
                if anterior else None
            )
        previos.append(corte)

    filas = []
    periodo = inicio_periodo_sgd(fecha_inicio, frecuencia)
    periodo_fin = inicio_periodo_sgd(fecha_fin, frecuencia)
    while periodo <= periodo_fin:
        cortes_periodo = cortes_por_periodo.get(periodo, {})
        filas.append({
            "inicio": periodo,
            "etiqueta": etiqueta_periodo_sgd(periodo, frecuencia),
            "no_leidos": cortes_periodo.get("NO_LEIDOS", {}).get("total"),
            "recibidos": cortes_periodo.get("RECIBIDOS", {}).get("total"),
            "fecha_no_leidos": cortes_periodo.get("NO_LEIDOS", {}).get("fecha"),
            "fecha_recibidos": cortes_periodo.get("RECIBIDOS", {}).get("fecha"),
        })
        periodo = siguiente_periodo_sgd(periodo, frecuencia)

    variaciones = {"NO_LEIDOS": [], "RECIBIDOS": []}
    for fila in filas:
        for tipo, clave in (("NO_LEIDOS", "no_leidos"), ("RECIBIDOS", "recibidos")):
            total = fila[clave]
            variacion = None
            anteriores = variaciones[tipo]
            if total is not None and anteriores:
                anterior = anteriores[-1]
                variacion = {
                    "cantidad": total - anterior,
                    "porcentaje": round((total - anterior) / anterior * 100, 1) if anterior else None,
                }
            fila[f"variacion_{clave}"] = variacion
            if total is not None:
                anteriores.append(total)

    resumen = {}
    for tipo, clave in (("NO_LEIDOS", "no_leidos"), ("RECIBIDOS", "recibidos")):
        valores = historial_tipo[tipo]
        totales = [corte["total"] for corte in valores]
        aumentos = sum(1 for corte in valores if corte["variacion"] is not None and corte["variacion"] > 0)
        disminuciones = sum(1 for corte in valores if corte["variacion"] is not None and corte["variacion"] < 0)
        resumen[tipo] = {
            "actual": valores[-1]["total"] if valores else None,
            "anterior": valores[-2]["total"] if len(valores) > 1 else None,
            "primero": valores[0]["total"] if valores else None,
            "maximo": max(totales, default=None),
            "minimo": min(totales, default=None),
            "promedio": round(sum(totales) / len(totales), 1) if totales else None,
            "periodo_actual": valores[-1]["fecha_texto"] if valores else None,
            "cortes": len(valores),
            "aumentos": aumentos,
            "disminuciones": disminuciones,
        }
        actual = resumen[tipo]["actual"]
        primero = resumen[tipo]["primero"]
        resumen[tipo]["variacion"] = (
            actual - primero if actual is not None and primero is not None else None
        )
        resumen[tipo]["variacion_porcentaje"] = (
            round((actual - primero) / primero * 100, 1)
            if actual is not None and primero else None
        )

    return {
        "filas": filas,
        "cortes": cortes_detalle,
        "resumen": resumen,
        "cortes_validos": cortes_validos,
        "frecuencia": frecuencia,
    }


@app.route("/sgd")
@permiso_requerido("sgd", "ver")
@login_required
def ver_sgd():
    tipo = request.args.get("tipo", "NO_LEIDOS").upper()
    if tipo not in ["NO_LEIDOS", "RECIBIDOS"]:
        tipo = "NO_LEIDOS"
    
    corte_id = request.args.get("corte_id", type=int)

    conn = get_db()
    cursor = conn.cursor()

    cortes_historial = cursor.execute("""
        SELECT id, tipo_estado, fecha_corte, gran_total, total_trabajadores, archivo_origen, creado_el
        FROM reportes_sgd_cortes
        WHERE tipo_estado = ?
        ORDER BY id DESC
    """, (tipo,)).fetchall()

    configuracion_umbral = cursor.execute(
        "SELECT valor FROM configuraciones_sistema WHERE clave = ?",
        ("sgd_umbral_antiguedad_dias",)
    ).fetchone()
    umbral_dias = int(configuracion_umbral["valor"]) if configuracion_umbral else 100

    resultado = None
    corte_activo = None
    ahora = datetime.now()
    fecha_corte_defecto = ahora.strftime("%d/%m/%Y %H:%M")
    fecha_corte_input = ahora.strftime("%Y-%m-%dT%H:%M")

    if cortes_historial:
        if corte_id:
            corte_db = cursor.execute("SELECT * FROM reportes_sgd_cortes WHERE id = ? AND tipo_estado = ?", (corte_id, tipo)).fetchone()
        else:
            corte_db = cursor.execute("SELECT * FROM reportes_sgd_cortes WHERE id = ?", (cortes_historial[0]["id"],)).fetchone()

        if corte_db:
            corte_activo = corte_db
            try:
                resultado_original = json.loads(corte_db["datos_json"])
                ocultos = json.loads(corte_db["destinatarios_ocultos"] or "[]")
                resultado = aplicar_destinatarios_ocultos(resultado_original, ocultos)
                resultado = aplicar_umbral_antiguedad(
                    resultado, corte_db["fecha_corte"], umbral_dias
                )
                resultado["destinatarios_ocultos"] = ocultos
                fecha_corte_defecto = corte_db["fecha_corte"]
            except (json.JSONDecodeError, KeyError, TypeError, ValueError):
                app.logger.exception("No se pudo analizar el corte SGD %s.", corte_db["id"])
                flash("No se pudo analizar este corte del Monitor SGD. Revise el archivo del corte o contacte al administrador.", "danger")
                resultado = None

    conn.close()

    return render_template("sgd.html", 
                           tipo_activo=tipo,
                           cortes_historial=cortes_historial,
                           corte_activo=corte_activo,
                           resultado=resultado,
                           umbral_dias=umbral_dias,
                           puede_modificar_sgd=usuario_tiene_permiso("sgd", "modificar"),
                           fecha_corte=fecha_corte_defecto,
                           fecha_corte_input=fecha_corte_input)


@app.route("/sgd/analisis")
@permiso_requerido("sgd", "ver")
@login_required
def dashboard_sgd():
    frecuencia = request.args.get("frecuencia", "MENSUAL").upper()
    if frecuencia not in {"QUINCENAL", "MENSUAL", "ANUAL"}:
        frecuencia = "MENSUAL"

    conn = get_db()
    cortes = conn.execute("""
        SELECT id, tipo_estado, fecha_corte, gran_total, total_trabajadores, archivo_origen
        FROM reportes_sgd_cortes
        WHERE tipo_estado IN ('NO_LEIDOS', 'RECIBIDOS')
        ORDER BY id
    """).fetchall()
    conn.close()

    fechas_disponibles = []
    for corte in cortes:
        try:
            fechas_disponibles.append(
                datetime.strptime(corte["fecha_corte"], "%d/%m/%Y %H:%M").date()
            )
        except (TypeError, ValueError):
            app.logger.warning("Se omitió la fecha inválida del corte SGD %s.", corte["id"])

    hoy = date.today()
    fecha_inicio_default = min(fechas_disponibles, default=hoy)
    fecha_fin_default = max(fechas_disponibles, default=hoy)
    try:
        fecha_inicio = date.fromisoformat(request.args.get("desde", ""))
    except ValueError:
        fecha_inicio = fecha_inicio_default
    try:
        fecha_fin = date.fromisoformat(request.args.get("hasta", ""))
    except ValueError:
        fecha_fin = fecha_fin_default

    if fecha_inicio > fecha_fin:
        fecha_inicio, fecha_fin = fecha_fin, fecha_inicio

    analisis = construir_dashboard_sgd(cortes, fecha_inicio, fecha_fin, frecuencia)
    return render_template(
        "sgd_dashboard.html",
        analisis=analisis,
        frecuencia=frecuencia,
        fecha_inicio=fecha_inicio.isoformat(),
        fecha_fin=fecha_fin.isoformat(),
        fecha_inicio_default=fecha_inicio_default.isoformat(),
        fecha_fin_default=fecha_fin_default.isoformat(),
    )


@app.route("/sgd/configurar-antiguedad", methods=["POST"])
@permiso_requerido("sgd", "modificar")
@login_required
def configurar_umbral_antiguedad_sgd():
    umbral_dias = request.form.get("umbral_dias", type=int)
    tipo = request.form.get("tipo", "NO_LEIDOS").upper()
    if tipo not in ["NO_LEIDOS", "RECIBIDOS"]:
        tipo = "NO_LEIDOS"
    corte_id = request.form.get("corte_id", type=int)

    if umbral_dias is None or not 1 <= umbral_dias <= 3650:
        flash("El rango debe ser un número entero entre 1 y 3650 días.", "warning")
        return redirect(f"/sgd?tipo={tipo}" + (f"&corte_id={corte_id}" if corte_id else ""))

    conn = get_db()
    conn.execute("""
        INSERT INTO configuraciones_sistema (clave, valor)
        VALUES (?, ?)
        ON CONFLICT(clave) DO UPDATE
        SET valor = excluded.valor, actualizado_el = CURRENT_TIMESTAMP
    """, ("sgd_umbral_antiguedad_dias", str(umbral_dias)))
    conn.commit()
    conn.close()

    flash(f"El rango de antigüedad del Monitor SGD se actualizó a {umbral_dias} días.", "success")
    return redirect(f"/sgd?tipo={tipo}" + (f"&corte_id={corte_id}" if corte_id else ""))

@app.route("/sgd/procesar/<tipo>", methods=["POST"])
@permiso_requerido("sgd", "modificar")
@login_required
def procesar_sgd(tipo):
    tipo_key = tipo.upper()
    if tipo_key not in ["NO_LEIDOS", "RECIBIDOS"]:
        tipo_key = "NO_LEIDOS"

    archivo = request.files.get("archivo_sgd")
    fecha_corte = datetime.now().strftime("%d/%m/%Y %H:%M")
    nombre_estado = "NO LEIDOS" if tipo_key == "NO_LEIDOS" else "RECIBIDOS"

    if not archivo or not archivo.filename:
        flash(f"Debe seleccionar el archivo Excel (.xlsx o .xls) de Documentos {nombre_estado}.", "warning")
        return redirect(f"/sgd?tipo={tipo_key}")

    ruta_guardado, _ = guardar_archivo_subido(archivo, SGD_FOLDER, {".xlsx"})

    resultado = procesar_sgd_excel(ruta_guardado, nombre_estado, fecha_corte)
    if not resultado or resultado["gran_total"] == 0:
        flash(f"No se encontraron registros válidos en el archivo de {nombre_estado}.", "warning")
        return redirect(f"/sgd?tipo={tipo_key}")

    # Guardar permanentemente en la base de datos
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("""
        INSERT INTO reportes_sgd_cortes (tipo_estado, fecha_corte, archivo_origen, gran_total, total_trabajadores, datos_json)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (tipo_key, fecha_corte, archivo.filename, resultado["gran_total"], resultado["total_trabajadores"], json.dumps(resultado)))
    nuevo_corte_id = cursor.lastrowid
    conn.commit()
    conn.close()

    flash(f"¡Corte del {fecha_corte} guardado permanentemente en el historial! ({resultado['gran_total']} documentos en {resultado['total_trabajadores']} trabajadores).", "success")
    return redirect(f"/sgd?tipo={tipo_key}&corte_id={nuevo_corte_id}")

@app.route("/sgd/ocultar-destinatario/<int:corte_id>", methods=["POST"])
@permiso_requerido("sgd", "modificar")
@login_required
def ocultar_destinatario_sgd(corte_id):
    destinatario = " ".join(request.form.get("destinatario", "").strip().upper().split())
    conn = get_db()
    corte = conn.execute("SELECT tipo_estado, destinatarios_ocultos FROM reportes_sgd_cortes WHERE id = ?", (corte_id,)).fetchone()
    if corte and destinatario:
        ocultos = json.loads(corte["destinatarios_ocultos"] or "[]")
        if request.form.get("accion") == "mostrar":
            ocultos = [nombre for nombre in ocultos if nombre != destinatario]
        elif destinatario not in ocultos:
            ocultos.append(destinatario)
        conn.execute("UPDATE reportes_sgd_cortes SET destinatarios_ocultos = ? WHERE id = ?", (json.dumps(sorted(ocultos)), corte_id))
        conn.commit()
    conn.close()
    tipo = corte["tipo_estado"] if corte else "NO_LEIDOS"
    return redirect(f"/sgd?tipo={tipo}&corte_id={corte_id}")

@app.route("/sgd/exportar-excel/<tipo>")
@permiso_requerido("sgd", "reportar")
@login_required
def exportar_sgd_excel(tipo):
    tipo_key = tipo.upper()
    if tipo_key not in ["NO_LEIDOS", "RECIBIDOS"]:
        tipo_key = "NO_LEIDOS"

    corte_id = request.args.get("corte_id", type=int)

    conn = get_db()
    cursor = conn.cursor()
    if corte_id:
        corte_db = cursor.execute("SELECT * FROM reportes_sgd_cortes WHERE id = ?", (corte_id,)).fetchone()
    else:
        corte_db = cursor.execute("SELECT * FROM reportes_sgd_cortes WHERE tipo_estado = ? ORDER BY id DESC LIMIT 1", (tipo_key,)).fetchone()
    conn.close()

    if not corte_db:
        flash(f"No hay reporte guardado de {tipo_key} para exportar.", "warning")
        return redirect(f"/sgd?tipo={tipo_key}")

    nombre_estado = "NO LEIDOS" if tipo_key == "NO_LEIDOS" else "RECIBIDOS"
    resultado = json.loads(corte_db["datos_json"])
    ocultos = json.loads(corte_db["destinatarios_ocultos"] or "[]")
    resultado = aplicar_destinatarios_ocultos(resultado, ocultos)
    fecha_corte_str = corte_db["fecha_corte"]
    buffer = generar_excel_sgd(resultado, nombre_estado, fecha_corte_str)
    nombre_descarga = f"Reporte_SGD_{tipo_key}_{corte_db['id']}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(buffer, as_attachment=True, download_name=nombre_descarga, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/sgd/eliminar-corte/<int:corte_id>", methods=["POST"])
@permiso_requerido("sgd", "eliminar")
@login_required
def eliminar_corte_sgd(corte_id):
    conn = get_db()
    cursor = conn.cursor()
    corte = cursor.execute("SELECT tipo_estado, fecha_corte FROM reportes_sgd_cortes WHERE id = ?", (corte_id,)).fetchone()
    if corte:
        cursor.execute("DELETE FROM reportes_sgd_cortes WHERE id = ?", (corte_id,))
        conn.commit()
        flash(f"Corte del {corte['fecha_corte']} eliminado del historial.", "info")
    conn.close()
    tipo_ret = corte["tipo_estado"] if corte else "NO_LEIDOS"
    return redirect(f"/sgd?tipo={tipo_ret}")

# ================= MÓDULO: GESTIÓN DOCUMENTARIA =================
@app.route("/gestion-documentaria")
@permiso_requerido("documentaria", "ver")
@login_required
def gestion_documentaria():
    conn = get_db()
    cursor = conn.cursor()
    propietario_sql, propietario_params = filtro_propietario()
    documentos = cursor.execute(f"""
        SELECT * FROM documentos_registrados
        WHERE {propietario_sql}
        ORDER BY fecha_emision DESC, id DESC
    """, propietario_params).fetchall()
    # Siguiente numeración correlativa dinámica (si se elimina un registro, regresa automáticamente al anterior)
    siguiente_carta = cursor.execute("""
        SELECT COALESCE(MAX(numero_ordinal), 8) + 1 FROM documentos_registrados WHERE tipo_documento = 'CARTA'
    """).fetchone()[0]
    siguiente_informe = cursor.execute("""
        SELECT COALESCE(MAX(numero_ordinal), 8) + 1 FROM documentos_registrados WHERE tipo_documento = 'INFORME'
    """).fetchone()[0]

    conn.close()

    pattern_config = get_document_number_pattern_config()
    drive_configured = bool(os.getenv("GOOGLE_DRIVE_CLIENT_ID") and os.getenv("GOOGLE_DRIVE_CLIENT_SECRET"))

    return render_template(
        "gestion_documentaria.html",
        documentos=documentos,
        gemini_configurada=bool(os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")),
        drive_oauth_configurada=drive_configured,
        document_number_config=pattern_config,
        siguiente_carta=siguiente_carta,
        siguiente_informe=siguiente_informe,
        fecha_hoy=date.today().strftime("%Y-%m-%d")
    )


@app.route("/gestion-documentaria/eliminar/<int:doc_id>", methods=["POST"])
@permiso_requerido("documentaria", "eliminar")
@login_required
def eliminar_documento(doc_id):
    conn = get_db()
    cursor = conn.cursor()
    propietario_sql, propietario_params = filtro_propietario()
    doc = cursor.execute(f"SELECT * FROM documentos_registrados WHERE id = ? AND {propietario_sql}", (doc_id, *propietario_params)).fetchone()
    if doc:
        # Intentar eliminar archivo físico si existe en actas_generadas
        if doc["archivo_ruta"] and os.path.exists(doc["archivo_ruta"]) and "actas_generadas" in doc["archivo_ruta"]:
            try:
                os.remove(doc["archivo_ruta"])
            except Exception:
                pass
        cursor.execute("DELETE FROM documentos_registrados WHERE id = ?", (doc_id,))
        conn.commit()
        flash(f"Documento '{doc['numero'] or doc['titulo']}' eliminado correctamente.", "info")
    conn.close()
    return redirect(url_for("gestion_documentaria"))


@app.route("/gestion-documentaria/generar-informe-docx", methods=["POST"])
@permiso_requerido("documentaria", "modificar")
@login_required
def generar_informe_tdr_docx():
    num_carta_raw = request.form.get("numero_carta", "").strip()
    num_informe_raw = request.form.get("numero_informe", "").strip()
    num_os = request.form.get("numero_os", "0005612").strip()
    periodo_desde = request.form.get("periodo_desde", "")
    periodo_hasta = request.form.get("periodo_hasta", "")
    guardar_en_bd = request.form.get("guardar_en_bd") == "1"

    try:
        fecha_emision = validar_fecha_formulario(
            request.form.get("fecha_emision", date.today().isoformat()),
            "la fecha de emisión",
            obligatoria=True,
        )
        periodo_desde, periodo_hasta = validar_rango_fechas(
            periodo_desde, periodo_hasta, "periodo"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("gestion_documentaria"))
    if num_os and not re.fullmatch(r"[0-9]{1,20}", num_os):
        flash("El número de orden de servicio debe contener solo números.", "warning")
        return redirect(url_for("gestion_documentaria"))
    if any(
        valor and not re.fullmatch(r"[0-9]{1,9}", valor)
        for valor in (num_carta_raw, num_informe_raw)
    ):
        flash("Los números de carta e informe deben ser enteros positivos.", "warning")
        return redirect(url_for("gestion_documentaria"))
    num_carta = int(num_carta_raw) if num_carta_raw else 9
    num_informe = int(num_informe_raw) if num_informe_raw else 9

    if num_carta <= 0 or num_informe <= 0:
        flash("Los números de carta e informe deben ser enteros positivos.", "warning")
        return redirect(url_for("gestion_documentaria"))
    anio = date.fromisoformat(fecha_emision).year

    ruta_plantilla = os.path.join("plantillas", "modelo.docx")
    if not os.path.exists(ruta_plantilla):
        ruta_plantilla = os.path.join("plantillas", "ejemplo_final.docx")

    nombre_archivo = f"CARTA_{num_carta:03d}_E_INFORME_{num_informe:03d}_{anio}_VCEM_SI.docx"
    ruta_salida = os.path.join(ACTAS_FOLDER, nombre_archivo)

    conn = get_db()
    cursor = conn.cursor()
    propietario_sql, propietario_params = filtro_propietario()

    # Extraer actividades TI del periodo
    query_act = f"SELECT * FROM actividades_soporte WHERE {propietario_sql}"
    params_act = list(propietario_params)
    if periodo_desde:
        query_act += " AND fecha_programada >= ?"
        params_act.append(periodo_desde)
    if periodo_hasta:
        query_act += " AND fecha_programada <= ?"
        params_act.append(periodo_hasta)
    query_act += " ORDER BY categoria ASC, fecha_programada ASC"

    actividades_db = cursor.execute(query_act, params_act).fetchall()
    actividades_lista = [dict(a) for a in actividades_db]

    try:
        generar_informe_mensual_docx(
            ruta_plantilla=ruta_plantilla,
            num_carta=num_carta,
            num_informe=num_informe,
            fecha_doc_str=fecha_emision,
            num_os=num_os,
            anio=anio,
            actividades_lista=actividades_lista,
            ruta_salida=ruta_salida
        )

        if guardar_en_bd:
            conn = get_db()
            cursor = conn.cursor()
            user_id = session.get("usuario_id")
            
            # Registrar Carta
            num_carta_str = f"CARTA N° {num_carta:03d}-{anio}-VCEM-SI"
            cursor.execute("""
                INSERT INTO documentos_registrados (
                    tipo_documento, numero, numero_ordinal, titulo, descripcion,
                    destinatario, remitente, fecha_emision, requerimiento, uso_documento,
                    archivo_nombre, archivo_ruta, fuente, usuario_id
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'GENERADO_AUTO', ?)
            """, (
                "CARTA", num_carta_str, num_carta,
                f"Remite Informe de Actividades N° {num_informe:03d}-{anio}-VCEM-SI",
                f"Carta de elevación de informe mensual de actividades TDR correspondiente a la OS N° {num_os}.",
                "LIC. MIGUEL ANGEL CHAMBI CCALLA - JEFE UT APURIMAC",
                "ING. VLADIMIR CLAUDIO ESCOBEDO MIRANDA",
                fecha_emision,
                f"Conformidad de servicio OS N° {num_os}",
                "Trámite de pago de orden de servicio mensual",
                nombre_archivo, ruta_salida, user_id
            ))

            # Registrar Informe
            num_informe_str = f"INFORME N° {num_informe:03d}-{anio}-VCEM-SI"
            cursor.execute("""
                INSERT INTO documentos_registrados (
                    tipo_documento, numero, numero_ordinal, titulo, descripcion,
                    destinatario, remitente, fecha_emision, requerimiento, uso_documento,
                    archivo_nombre, archivo_ruta, fuente, usuario_id
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'GENERADO_AUTO', ?)
            """, (
                "INFORME", num_informe_str, num_informe,
                f"Informe de Actividades Realizadas como Soporte Informático UTI - Periodo {periodo_desde} al {periodo_hasta}",
                f"Informe mensual de soporte técnico, mantenimiento, inventario y gestión documentaria de la UT Apurímac.",
                "LIC. MIGUEL ANGEL CHAMBI CCALLA - JEFE UT APURIMAC",
                "ING. VLADIMIR CLAUDIO ESCOBEDO MIRANDA",
                fecha_emision,
                f"Cumplimiento de Términos de Referencia OS N° {num_os}",
                "Sustento de actividades realizadas para pago mensual",
                nombre_archivo, ruta_salida, user_id
            ))

            conn.commit()

        conn.close()

        return send_file(
            ruta_salida,
            as_attachment=True,
            download_name=nombre_archivo,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
    except Exception as e:
        conn.close()
        flash(f"Error al generar el documento Word: {e}", "danger")
        return redirect(url_for("gestion_documentaria"))


@app.route("/gestion-documentaria/configuracion", methods=["POST"])
@permiso_requerido("documentaria", "modificar")
@login_required
def guardar_configuracion_documentaria():
    patron = request.form.get("patron", "{tipo} N° {numero:03d}-{year}-{sufijo}").strip()
    year = request.form.get("year", datetime.now().year)
    sufijo = request.form.get("sufijo", "VCEM-SI").strip()

    if not patron:
        patron = "{tipo} N° {numero:03d}-{year}-{sufijo}"
    if not sufijo:
        sufijo = "VCEM-SI"

    try:
        year_int = int(year)
    except ValueError:
        year_int = datetime.now().year

    guardar_document_number_pattern_config({
        "patron": patron,
        "year": year_int,
        "sufijo": sufijo
    })

    flash("Se actualizó el patrón de numeración documental correctamente.", "success")
    return redirect(url_for("gestion_documentaria"))


@app.route("/gestion-documentaria/drive/oauth")
@login_required
def iniciar_drive_oauth():
    client_id = os.getenv("GOOGLE_DRIVE_CLIENT_ID")
    client_secret = os.getenv("GOOGLE_DRIVE_CLIENT_SECRET")
    redirect_uri = os.getenv("GOOGLE_DRIVE_REDIRECT_URI", "http://127.0.0.1:5000/gestion-documentaria/drive/oauth/callback")

    if not client_id or not client_secret:
        flash("Falta configurar GOOGLE_DRIVE_CLIENT_ID y GOOGLE_DRIVE_CLIENT_SECRET para habilitar OAuth con Google Drive.", "warning")
        return redirect(url_for("gestion_documentaria"))

    client_config = {
        "web": {
            "client_id": client_id,
            "client_secret": client_secret,
            "auth_uri": "https://accounts.google.com/o/oauth2/auth",
            "token_uri": "https://oauth2.googleapis.com/token",
            "auth_provider_x509_cert_url": "https://www.googleapis.com/oauth2/v1/certs",
            "redirect_uris": [redirect_uri]
        }
    }

    flow = Flow.from_client_config(client_config, scopes=["https://www.googleapis.com/auth/drive.file"])
    flow.redirect_uri = redirect_uri
    authorization_url, state = flow.authorization_url(
        access_type="offline",
        include_granted_scopes="true",
        prompt="consent"
    )
    session["drive_oauth_state"] = state
    return redirect(authorization_url)


@app.route("/gestion-documentaria/drive/oauth/callback")
@login_required
def callback_drive_oauth():
    client_id = os.getenv("GOOGLE_DRIVE_CLIENT_ID")
    client_secret = os.getenv("GOOGLE_DRIVE_CLIENT_SECRET")
    redirect_uri = os.getenv("GOOGLE_DRIVE_REDIRECT_URI", "http://127.0.0.1:5000/gestion-documentaria/drive/oauth/callback")

    if not client_id or not client_secret:
        flash("La configuración de Google Drive no está disponible.", "warning")
        return redirect(url_for("gestion_documentaria"))

    client_config = {
        "web": {
            "client_id": client_id,
            "client_secret": client_secret,
            "auth_uri": "https://accounts.google.com/o/oauth2/auth",
            "token_uri": "https://oauth2.googleapis.com/token",
            "auth_provider_x509_cert_url": "https://www.googleapis.com/oauth2/v1/certs",
            "redirect_uris": [redirect_uri]
        }
    }

    state = request.args.get("state")
    if not state or session.get("drive_oauth_state") != state:
        flash("No se pudo validar la sesión de autenticación de Google Drive.", "danger")
        return redirect(url_for("gestion_documentaria"))

    flow = Flow.from_client_config(client_config, scopes=["https://www.googleapis.com/auth/drive.file"], state=state)
    flow.redirect_uri = redirect_uri
    flow.fetch_token(authorization_response=request.url)

    credentials = flow.credentials
    session["google_drive_credentials"] = {
        "token": credentials.token,
        "refresh_token": credentials.refresh_token,
        "token_uri": credentials.token_uri,
        "client_id": credentials.client_id,
        "client_secret": credentials.client_secret,
        "scopes": credentials.scopes
    }
    session.pop("drive_oauth_state", None)
    flash("Conexión con Google Drive autenticada correctamente.", "success")
    return redirect(url_for("gestion_documentaria"))

@app.route("/api/apowerrec/status", methods=["GET"])
def estado_sincronizacion_apowerrec():
    token_configurado = os.getenv("APOWERREC_SYNC_TOKEN", "")
    token_recibido = request.headers.get("Authorization", "")
    if not token_configurado:
        return jsonify(error="La sincronización ApowerREC no está configurada en el servidor."), 503
    if not hmac.compare_digest(token_recibido, f"Bearer {token_configurado}"):
        return jsonify(error="No autorizado."), 401

    conn = get_db()
    try:
        ensure_apowerrec_schema(conn)
        tareas = conn.execute("""
            SELECT id, titulo, estado_iniciado_el
            FROM actividades_soporte
            WHERE categoria = 'GRABAR SESION' AND estado = 'EN PROGRESO'
            ORDER BY id
        """).fetchall()
        if len(tareas) != 1:
            return jsonify(ready=False, tareas_en_progreso=len(tareas))
        if tareas[0]["estado_iniciado_el"] is None:
            return jsonify(
                ready=False,
                tareas_en_progreso=1,
                motivo="Vuelva a marcar la actividad GRABAR SESION como EN PROGRESO."
            )
        return jsonify(
            ready=True,
            actividad_id=tareas[0]["id"],
            titulo=tareas[0]["titulo"],
            iniciada_el=tareas[0]["estado_iniciado_el"]
        )
    finally:
        conn.close()

@app.route("/api/apowerrec/recordings", methods=["POST"])
def sincronizar_grabacion_apowerrec():
    token_configurado = os.getenv("APOWERREC_SYNC_TOKEN", "")
    token_recibido = request.headers.get("Authorization", "")
    if not token_configurado:
        return jsonify(error="La sincronización ApowerREC no está configurada en el servidor."), 503
    if not hmac.compare_digest(token_recibido, f"Bearer {token_configurado}"):
        return jsonify(error="No autorizado."), 401

    datos = request.get_json(silent=True)
    if not isinstance(datos, dict):
        return jsonify(error="El cuerpo JSON de la grabación no es válido."), 400

    nombre_archivo = secure_filename(str(datos.get("filename", "")))
    if not nombre_archivo or os.path.splitext(nombre_archivo)[1].lower() != ".mp4":
        return jsonify(error="Solo se aceptan grabaciones MP4 con nombre válido."), 400

    hash_declarado = str(datos.get("sha256", "")).lower()
    if not re.fullmatch(r"[a-f0-9]{64}", hash_declarado):
        return jsonify(error="Falta una huella SHA-256 válida del video."), 400
    valor_actividad_id = datos.get("actividad_id")
    if isinstance(valor_actividad_id, bool) or not isinstance(valor_actividad_id, (int, str)):
        return jsonify(error="El identificador de actividad no es válido."), 400
    try:
        actividad_id_esperada = int(valor_actividad_id)
    except (TypeError, ValueError):
        return jsonify(error="El identificador de actividad no es válido."), 400
    if actividad_id_esperada <= 0:
        return jsonify(error="El identificador de actividad no es válido."), 400

    drive_file_id = str(datos.get("drive_file_id", "")).strip()
    drive_url = str(datos.get("drive_url", "")).strip()
    parsed_drive_url = urllib.parse.urlsplit(drive_url)
    if (
        not re.fullmatch(r"[A-Za-z0-9_-]{10,200}", drive_file_id)
        or parsed_drive_url.scheme != "https"
        or parsed_drive_url.hostname not in {"drive.google.com", "docs.google.com"}
        or (
            drive_file_id not in parsed_drive_url.path
            and drive_file_id not in urllib.parse.parse_qs(parsed_drive_url.query).get("id", [])
        )
    ):
        return jsonify(error="El identificador o enlace de Google Drive no es válido."), 400

    try:
        fecha_grabacion = date.fromisoformat(str(datos.get("fecha_grabacion", ""))).isoformat()
        mtime_archivo = float(datos.get("mtime", ""))
    except (TypeError, ValueError):
        return jsonify(error="La fecha o marca de tiempo de la grabación no es válida."), 400
    if not (mtime_archivo > 0 and math.isfinite(mtime_archivo)):
        return jsonify(error="La marca de tiempo de la grabación no es válida."), 400

    conn = get_db()
    biblioteca_conn = None
    try:
        ensure_apowerrec_schema(conn)
        sincronizacion = conn.execute("""
            SELECT g.*, a.titulo AS nombre_evento, a.estado AS estado_actividad
            FROM grabaciones_apowerrec g
            LEFT JOIN actividades_soporte a ON a.id = g.actividad_id
            WHERE g.sha256 = ?
        """, (hash_declarado,)).fetchone()
        if sincronizacion and sincronizacion["estado"] == "SINCRONIZADA":
            return jsonify(
                estado="SINCRONIZADA",
                repetida=True,
                drive_url=sincronizacion["drive_url"],
                nombre_evento=sincronizacion["nombre_evento"] or sincronizacion["archivo_nombre"],
                actividad_completada=sincronizacion["estado_actividad"] == "COMPLETADA"
            ), 200
        ahora = time.time()
        if sincronizacion and sincronizacion["estado"] == "PROCESANDO" and ahora - sincronizacion["actualizado_el"] < 1800:
            return jsonify(error="Este video ya está siendo procesado; se reintentará automáticamente."), 409

        tareas_en_progreso = conn.execute("""
            SELECT id, titulo, solucion_aplicada, estado_iniciado_el
            FROM actividades_soporte
            WHERE categoria = 'GRABAR SESION' AND estado = 'EN PROGRESO'
            ORDER BY id
        """).fetchall()
        if len(tareas_en_progreso) != 1:
            return jsonify(error="Debe existir exactamente una actividad GRABAR SESION en progreso para vincular el video."), 409

        tarea = tareas_en_progreso[0]
        if tarea["id"] != actividad_id_esperada:
            return jsonify(error="La actividad en progreso cambió durante la transferencia; el video no se asociará a otra tarea."), 409
        if tarea["estado_iniciado_el"] is None or mtime_archivo < float(tarea["estado_iniciado_el"]) - 2:
            return jsonify(error="El video debe haberse grabado después de iniciar la actividad GRABAR SESION."), 409

        if sincronizacion:
            conn.execute("""
                UPDATE grabaciones_apowerrec
                SET archivo_nombre = ?, actividad_id = ?, fecha_grabacion = ?,
                    estado = 'PROCESANDO', error = NULL, actualizado_el = ?
                WHERE sha256 = ?
            """, (nombre_archivo, tarea["id"], fecha_grabacion, ahora, hash_declarado))
        else:
            conn.execute("""
                INSERT INTO grabaciones_apowerrec
                    (sha256, archivo_nombre, actividad_id, fecha_grabacion, estado, actualizado_el)
                VALUES (?, ?, ?, ?, 'PROCESANDO', ?)
            """, (hash_declarado, nombre_archivo, tarea["id"], fecha_grabacion, ahora))
        conn.commit()

        observaciones = f"Grabación ApowerREC sincronizada automáticamente desde la actividad TI #{tarea['id']}."
        biblioteca_conn = get_biblioteca_db()
        registro = biblioteca_conn.execute(
            "SELECT id FROM biblioteca_pae WHERE link = ?", (drive_url,)
        ).fetchone()
        if registro:
            biblioteca_id = registro["id"]
        else:
            cursor_biblioteca = biblioteca_conn.execute("""
                INSERT INTO biblioteca_pae (fecha_publicacion, nombre_evento, link, observaciones)
                VALUES (?, ?, ?, ?)
            """, (
                fecha_grabacion,
                normalizar_nombre_evento_biblioteca(tarea["titulo"]),
                drive_url,
                observaciones,
            ))
            biblioteca_id = cursor_biblioteca.lastrowid
        biblioteca_conn.commit()

        solucion_actualizada = (
            f"{tarea['solucion_aplicada'].strip()}\n{observaciones} {drive_url}"
            if (tarea["solucion_aplicada"] or "").strip()
            else f"{observaciones} {drive_url}"
        )
        cursor_actividad = conn.execute("""
            UPDATE actividades_soporte
            SET estado = 'COMPLETADA', estado_iniciado_el = NULL, solucion_aplicada = ?
            WHERE id = ? AND estado = 'EN PROGRESO' AND estado_iniciado_el = ?
        """, (solucion_actualizada, tarea["id"], tarea["estado_iniciado_el"]))
        actividad_completada = cursor_actividad.rowcount == 1
        conn.execute("""
            UPDATE grabaciones_apowerrec
            SET estado = 'SINCRONIZADA', drive_file_id = ?, drive_url = ?,
                biblioteca_id = ?, error = NULL, actualizado_el = ?
            WHERE sha256 = ?
        """, (drive_file_id, drive_url, biblioteca_id, time.time(), hash_declarado))
        conn.commit()
        return jsonify(
            estado="SINCRONIZADA",
            repetida=False,
            drive_url=drive_url,
            nombre_evento=tarea["titulo"],
            actividad_completada=actividad_completada,
            advertencia=None if actividad_completada else "El video quedó en Drive y en Biblioteca PAE, pero la actividad cambió de estado durante la carga."
        ), 200
    except Exception:
        app.logger.exception("Falló la sincronización de una grabación ApowerREC.")
        try:
            conn.execute("""
                UPDATE grabaciones_apowerrec
                SET estado = 'ERROR', error = 'Revise el registro del servidor.', actualizado_el = ?
                WHERE sha256 = ?
            """, (time.time(), hash_declarado))
            conn.commit()
        except Exception:
            app.logger.exception("No se pudo guardar el estado de error de la grabación ApowerREC.")
        return jsonify(error="No se pudo completar la sincronización. Revise el registro del servidor; el archivo se podrá reintentar."), 502
    finally:
        if biblioteca_conn:
            biblioteca_conn.close()
        conn.close()


@app.route("/gestion-documentaria/exportar-pdf")
@permiso_requerido("documentaria", "reportar")
@login_required
def exportar_documentos_pdf():
    conn = get_db()
    propietario_sql, propietario_params = filtro_propietario()
    documentos = conn.cursor().execute(f"SELECT * FROM documentos_registrados WHERE {propietario_sql} ORDER BY fecha_emision DESC, id DESC", propietario_params).fetchall()
    conn.close()

    buffer = BytesIO()
    styles = getSampleStyleSheet()
    doc = SimpleDocTemplate(buffer, pagesize=A4, title="Historial de documentos")
    story = [
        Paragraph("Historial de documentos", styles['Title']),
        Spacer(1, 18),
        Paragraph("Sistema de gestión documental", styles['Normal'])
    ]

    data = [["Tipo", "Número", "Título", "Fecha", "Uso", "Requerimiento"]]
    for d in documentos:
        data.append([
            d["tipo_documento"],
            d["numero"] or "SIN NUM.",
            d["titulo"] or "-",
            d["fecha_emision"] or "-",
            d["uso_documento"] or "-",
            d["requerimiento"] or "-",
        ])

    table = Table(data, colWidths=[42, 120, 160, 60, 120, 150])
    table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1F4E78')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('GRID', (0, 0), (-1, -1), 0.8, colors.grey),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.whitesmoke, colors.Color(1, 1, 1)]),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('FONTSIZE', (0, 0), (-1, -1), 7),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
    ]))
    story.append(table)
    doc.build(story)

    buffer.seek(0)
    nombre_descarga = f"Documentos_Gestion_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
    return send_file(buffer, as_attachment=True, download_name=nombre_descarga, mimetype="application/pdf")


@app.route("/gestion-documentaria/guardar", methods=["POST"])
@permiso_requerido("documentaria", "modificar")
@login_required
def guardar_documento():
    tipo_documento = request.form.get("tipo_documento", "CARTA").strip().upper()
    titulo = request.form.get("titulo", "").strip()
    descripcion = request.form.get("descripcion", "").strip()
    remitente = request.form.get("remitente", "").strip()
    destinatario = request.form.get("destinatario", "").strip()
    try:
        fecha_emision = validar_fecha_formulario(
            request.form.get("fecha_emision") or date.today().isoformat(),
            "la fecha de emisión",
            obligatoria=True,
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("gestion_documentaria"))
    requerimiento = request.form.get("requerimiento", "").strip()
    uso_documento = request.form.get("uso_documento", "").strip()
    texto_manual = request.form.get("contenido_texto", "").strip()

    if not titulo:
        flash("Debe ingresar el título del documento.", "warning")
        return redirect(url_for("gestion_documentaria"))

    conn = get_db()
    cursor = conn.cursor()
    numero = request.form.get("numero", "").strip()
    if not numero:
        numero = generar_numero_documento(tipo_documento, conn)
    numero_ordinal = 0
    if numero:
        match = re.search(r"(\d+)", numero)
        if match:
            numero_ordinal = int(match.group(1))

    archivo = request.files.get("archivo_documento")
    archivo_nombre = None
    archivo_ruta = None
    if archivo and archivo.filename:
        archivo_ruta, archivo_nombre = guardar_archivo_subido(
            archivo, DOCUMENTOS_FOLDER, {".pdf", ".doc", ".docx", ".txt", ".md", ".csv", ".xlsx"}
        )

    resumen = ""
    if texto_manual or archivo_ruta:
        analisis = analizar_con_gemini(texto_manual, archivo_ruta)
        resumen = analisis.get("resumen", "")

    cursor.execute("""
        INSERT INTO documentos_registrados (
            tipo_documento, numero, numero_ordinal, titulo, descripcion, remitente, destinatario,
            fecha_emision, requerimiento, uso_documento, resumen_gemini, archivo_nombre, archivo_ruta,
            fuente, usuario_id
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        tipo_documento,
        numero,
        numero_ordinal,
        titulo,
        descripcion,
        remitente,
        destinatario,
        fecha_emision,
        requerimiento,
        uso_documento,
        resumen,
        archivo_nombre,
        archivo_ruta,
        "MANUAL",
        session.get("usuario_id")
    ))
    conn.commit()
    conn.close()

    flash(f"Documento registrado correctamente con numeración: {numero or titulo}.", "success")
    return redirect(url_for("gestion_documentaria"))

@app.route("/gestion-documentaria/drive", methods=["POST"])
@permiso_requerido("documentaria", "modificar")
@login_required
def guardar_documento_drive():
    tipo_documento = request.form.get("tipo_documento", "MEMORANDO").strip().upper()
    titulo = request.form.get("titulo", "").strip()
    requisito = request.form.get("requerimiento", "").strip()
    uso_documento = request.form.get("uso_documento", "").strip()
    contenido_texto = request.form.get("contenido_texto", "").strip()
    archivo = request.files.get("archivo_drive")

    if not titulo:
        flash("Debe indicar el título del memorando o indicación.", "warning")
        return redirect(url_for("gestion_documentaria"))

    conn = get_db()
    cursor = conn.cursor()
    numero = generar_numero_documento(tipo_documento, conn)
    numero_ordinal = 0
    if numero:
        match = re.search(r"(\d+)", numero)
        if match:
            numero_ordinal = int(match.group(1))
    archivo_nombre = None
    archivo_ruta = None
    drive_url = ""
    drive_file_id = None

    if archivo and archivo.filename:
        archivo_ruta, archivo_nombre = guardar_archivo_subido(
            archivo, DOCUMENTOS_FOLDER, {".pdf", ".doc", ".docx", ".txt", ".md", ".csv", ".xlsx"}
        )

        if session.get("google_drive_credentials") and os.getenv("GOOGLE_DRIVE_CLIENT_ID") and os.getenv("GOOGLE_DRIVE_CLIENT_SECRET"):
            try:
                cred_data = session.get("google_drive_credentials", {})
                credentials = Credentials(
                    token=cred_data.get("token"),
                    refresh_token=cred_data.get("refresh_token"),
                    token_uri=cred_data.get("token_uri"),
                    client_id=cred_data.get("client_id"),
                    client_secret=cred_data.get("client_secret"),
                    scopes=cred_data.get("scopes")
                )
                service = build("drive", "v3", credentials=credentials, cache_discovery=False)
                file_metadata = {"name": archivo_nombre, "description": f"Documento cargado desde SISGEMOSI: {titulo}"}
                with open(archivo_ruta, "rb") as contenido:
                    media = MediaIoBaseUpload(contenido, mimetype=archivo.mimetype or "application/octet-stream", resumable=True)
                    uploaded = service.files().create(body=file_metadata, media_body=media, fields="id,webViewLink,webContentLink").execute()
                drive_url = uploaded.get("webViewLink") or uploaded.get("webContentLink") or ""
                drive_file_id = uploaded.get("id")
            except Exception as exc:
                flash(f"El archivo se guardó localmente, pero no pudo subirse a Google Drive: {exc}", "warning")

    resumen = ""
    if contenido_texto or archivo_ruta:
        analisis = analizar_con_gemini(contenido_texto, archivo_ruta)
        resumen = analisis.get("resumen", "")

    cursor.execute("""
        INSERT INTO documentos_registrados (
            tipo_documento, numero, numero_ordinal, titulo, descripcion, remitente, destinatario,
            fecha_emision, requerimiento, uso_documento, resumen_gemini, archivo_nombre, archivo_ruta,
            drive_url, drive_file_id, fuente, usuario_id
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        tipo_documento,
        numero,
        numero_ordinal,
        titulo,
        contenido_texto or requisito,
        "",
        "",
        datetime.now().strftime("%Y-%m-%d"),
        requisito,
        uso_documento,
        resumen,
        archivo_nombre,
        archivo_ruta,
        drive_url,
        drive_file_id,
        "DRIVE",
        session.get("usuario_id")
    ))
    conn.commit()
    conn.close()

    if not (os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")):
        flash("El archivo quedó registrado localmente. Para activar el análisis con Gemini, añade la variable GEMINI_API_KEY al entorno del proyecto.", "info")
    else:
        flash("Documento cargado, analizado con Gemini y sincronizado con Drive cuando fue posible.", "success")
    return redirect(url_for("gestion_documentaria"))

@app.route("/gestion-documentaria/exportar-excel")
@permiso_requerido("documentaria", "reportar")
@login_required
def exportar_documentos_excel():
    conn = get_db()
    propietario_sql, propietario_params = filtro_propietario()
    documentos = conn.cursor().execute(f"SELECT * FROM documentos_registrados WHERE {propietario_sql} ORDER BY fecha_emision DESC, id DESC", propietario_params).fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Documentos"
    headers = ["ID", "Tipo", "Número", "Título", "Remitente", "Destinatario", "Fecha", "Requerimiento", "Uso", "Resumen Gemini", "Archivo", "Fuente"]
    ws.append(headers)

    for d in documentos:
        ws.append([
            d["id"],
            d["tipo_documento"],
            d["numero"],
            d["titulo"],
            d["remitente"],
            d["destinatario"],
            d["fecha_emision"],
            d["requerimiento"],
            d["uso_documento"],
            d["resumen_gemini"],
            d["archivo_nombre"],
            d["fuente"]
        ])

    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for column_cells in ws.columns:
        max_length = 0
        for cell in column_cells:
            try:
                if cell.value is not None:
                    max_length = max(max_length, len(str(cell.value)))
            except Exception:
                pass
        ws.column_dimensions[column_cells[0].column_letter].width = min(max_length + 3, 35)

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    nombre_descarga = f"Documentos_Gestion_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(buffer, as_attachment=True, download_name=nombre_descarga, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ================= MÓDULO: ANALISTA DE CONEXIONES DOCUMENTALES =================
def render_analista_documental(answer=None, question="", page_error=None):
    """Renderiza el módulo de Analista Documental usando SQLite y Gemini."""
    conn = get_db()
    cfg = obtener_configuracion_analista(conn)
    documentos, relaciones = listar_mapa_documental(conn)
    conn.close()

    carpeta = cfg["temp_dir"]
    carpeta_existe = os.path.isdir(carpeta)
    pdfs_en_temp = 0
    if carpeta_existe:
        try:
            pdfs_en_temp = sum(1 for f in os.listdir(carpeta) if f.lower().endswith(".pdf"))
        except OSError:
            pdfs_en_temp = 0

    return render_template(
        "analista_documental.html",
        config_analista=cfg,
        carpeta_existe=carpeta_existe,
        pdfs_en_temp=pdfs_en_temp,
        documentos=documentos,
        relaciones=relaciones,
        answer=answer,
        question=question,
        page_error=page_error,
        graph_stats={
            "documents": len(documentos),
            "connections": len(relaciones),
            "isolated": sum(1 for d in documentos if d.get("isolated")),
            "archivados": sum(1 for d in documentos if d.get("estado_archivo") == "ARCHIVO_BORRADO_TEMP"),
        },
    )


@app.route("/analista-documental")
@permiso_requerido("documentaria", "ver")
def analista_documental():
    return render_analista_documental()


@app.route("/analista-documental/configurar", methods=["POST"])
@permiso_requerido("documentaria", "modificar")
def configurar_analista_documental():
    if session.get("rol") != "ADMIN":
        flash("Solo los administradores pueden cambiar la configuración del Analista Documental.", "danger")
        return redirect(url_for("analista_documental"))

    temp_dir = request.form.get("temp_dir", "").strip()
    gemini_key = request.form.get("gemini_api_key", "").strip()
    conn = get_db()
    guardar_configuracion_analista(conn, temp_dir=temp_dir, gemini_api_key=gemini_key or None)
    conn.close()
    flash("Configuración del Analista Documental actualizada.", "success")
    return redirect(url_for("analista_documental"))


@app.route("/analista-documental/documento/<int:document_id>/contenido", methods=["GET"])
@permiso_requerido("documentaria", "ver")
def contenido_documento_graph_rag(document_id):
    conn = get_db()
    row = conn.execute("SELECT * FROM analista_documentos WHERE id = ?", (document_id,)).fetchone()
    conn.close()
    if row is None:
        return jsonify(error="No se encontró el documento."), 404
    doc = dict(row)
    return jsonify(doc)


@app.route("/analista-documental/documento/<int:document_id>/eliminar", methods=["POST"])
@permiso_requerido("documentaria", "eliminar")
def eliminar_documento_analista(document_id):
    conn = get_db()
    conn.execute("DELETE FROM analista_documentos WHERE id = ?", (document_id,))
    conn.commit()
    conn.close()
    flash("Registro documental eliminado del historial.", "success")
    return redirect(url_for("analista_documental"))


@app.route("/analista-documental/procesar", methods=["POST"])
@permiso_requerido("documentaria", "modificar")
def procesar_documentos_graph_rag():
    conn = get_db()
    try:
        resultado = sincronizar_y_analizar_carpeta(conn, session.get("usuario_id"))
    except AnalistaDocumentalError as error:
        conn.close()
        return render_analista_documental(page_error=str(error)), 400
    conn.close()

    procesados = len(resultado["procesados"])
    omitidos = resultado["omitidos"]
    errores = len(resultado["errores"])
    flash(
        f"Análisis completado: {procesados} PDF(s) nuevo(s)/actualizado(s), "
        f"{omitidos} ya estaban guardados en BD y {errores} con error. "
        f"(PDFs en TEMP: {resultado['total_en_temp']}).",
        "success" if not errores else "warning",
    )
    if resultado.get("pendientes"):
        flash(
            f"Quedan {resultado['pendientes']} PDF(s) pendientes; vuelve a pulsar 'Analizar PDFs de carpeta TEMP' para continuar.",
            "info",
        )
    for warn in resultado.get("advertencias", [])[:5]:
        flash(warn, "warning")
    for err in resultado.get("errores", [])[:5]:
        flash(f"{err['nombre']}: {err['error']}", "danger")
    return redirect(url_for("analista_documental"))


@app.route("/analista-documental/consultar", methods=["POST"])
@permiso_requerido("documentaria", "ver")
def consultar_graph_rag():
    question = request.form.get("pregunta", "")
    conn = get_db()
    try:
        answer = responder_pregunta_documentos(conn, question)
    except AnalistaDocumentalError as error:
        conn.close()
        return render_analista_documental(question=question, page_error=str(error)), 400
    conn.close()
    return render_analista_documental(answer=answer, question=question)


# ================= MÓDULO: REGISTRO DE ACTIVIDADES (SOPORTE TI) =================
@app.route("/actividades")
@permiso_requerido("actividades", "ver")
@login_required
def ver_actividades():
    filtro_estado = request.args.get("estado", "TODOS")
    filtro_cat = request.args.get("categoria", "TODAS")
    filtro_periodo = request.args.get("periodo", "TODOS")
    actividad_nueva_id = request.args.get("nueva", type=int)
    mostrar_tareas_vencidas = session.pop("abrir_tareas_vencidas", False)
    conn = get_db()
    ensure_apowerrec_schema(conn)
    asegurar_tarea_mensual_backup_nas(conn, session.get("usuario_id"))
    cursor = conn.cursor()

    propietario_sql, propietario_params = filtro_propietario()
    base_query = f"""
        SELECT actividades_soporte.*,
               EXISTS(
                   SELECT 1 FROM certificados_digitales
                   WHERE certificados_digitales.actividad_id = actividades_soporte.id
               ) AS certificado_digital_registrado
        FROM actividades_soporte
        WHERE {propietario_sql}
    """
    params = list(propietario_params)

    if filtro_estado != "TODOS":
        base_query += " AND estado = ?"
        params.append(filtro_estado)
    if filtro_cat != "TODAS":
        base_query += " AND categoria = ?"
        params.append(filtro_cat)

    hoy_dt = date.today()
    if filtro_periodo == "HOY":
        base_query += " AND fecha_programada = ?"
        params.append(hoy_dt.isoformat())
    elif filtro_periodo == "SEMANA":
        inicio_semana = hoy_dt - timedelta(days=hoy_dt.weekday())
        fin_semana = inicio_semana + timedelta(days=6)
        base_query += " AND fecha_programada BETWEEN ? AND ?"
        params.extend([inicio_semana.isoformat(), fin_semana.isoformat()])
    elif filtro_periodo == "MES":
        inicio_mes = hoy_dt.replace(day=1)
        siguiente_mes = (inicio_mes.replace(day=28) + timedelta(days=4)).replace(day=1)
        fin_mes = siguiente_mes - timedelta(days=1)
        base_query += " AND fecha_programada BETWEEN ? AND ?"
        params.extend([inicio_mes.isoformat(), fin_mes.isoformat()])

    base_query += " ORDER BY CASE estado WHEN 'PENDIENTE' THEN 0 WHEN 'EN PROGRESO' THEN 1 WHEN 'COMPLETADA' THEN 2 ELSE 3 END, fecha_programada DESC, hora_inicio ASC, id DESC"
    actividades_raw = cursor.execute(base_query, params).fetchall()

    actividades = []
    for a in actividades_raw:
        item = dict(a)
        f_prog = item["fecha_programada"] or datetime.now().strftime("%Y-%m-%d")
        h_ini = (item["hora_inicio"] or "09:00").replace(":", "")
        h_fin = (item["hora_fin"] or "10:00").replace(":", "")
        f_clean = str(f_prog).replace("-", "")
        
        start_iso = f"{f_clean}T{h_ini}00"
        end_iso = f"{f_clean}T{h_fin}00"
        
        titulo_enc = urllib.parse.quote(f"Soporte TI: {item['titulo']}")
        detalles_enc = urllib.parse.quote(f"Área: {item['area_solicitante'] or 'UTI'}\\nCategoría: {item['categoria']}\\nPrioridad: {item['prioridad']}\\n\\nDescripción:\\n{item['descripcion'] or ''}")
        
        item["google_calendar_url"] = f"https://calendar.google.com/calendar/render?action=TEMPLATE&text={titulo_enc}&dates={start_iso}/{end_iso}&details={detalles_enc}&location=UTI%20-%20UT%20Apurimac"
        item["codigo_control"] = codigo_control_actividad(item["id"])
        item["es_solicitud_certificado_digital"] = es_solicitud_certificado_digital(
            item["categoria"]
        )
        actividades.append(item)

    trabajadores = cursor.execute("""
        SELECT id, dni, (nombres || ' ' || apellido_paterno || ' ' || apellido_materno) AS nombre_completo, cargo 
        FROM trabajadores 
        WHERE activo = 1
        ORDER BY nombres ASC
    """).fetchall()
    actividades_vencidas = cursor.execute(f"""
        SELECT * FROM actividades_soporte
        WHERE {propietario_sql}
          AND fecha_programada < ?
          AND estado = 'PENDIENTE'
        ORDER BY fecha_programada ASC, hora_inicio ASC, id ASC
    """, (*propietario_params, hoy_dt.isoformat())).fetchall()

    total_pendientes = cursor.execute(f"SELECT COUNT(*) FROM actividades_soporte WHERE estado = 'PENDIENTE' AND {propietario_sql}", propietario_params).fetchone()[0]
    total_proceso = cursor.execute(f"SELECT COUNT(*) FROM actividades_soporte WHERE estado = 'EN PROGRESO' AND {propietario_sql}", propietario_params).fetchone()[0]
    total_completadas = cursor.execute(f"SELECT COUNT(*) FROM actividades_soporte WHERE estado = 'COMPLETADA' AND {propietario_sql}", propietario_params).fetchone()[0]
    total_general = cursor.execute(f"SELECT COUNT(*) FROM actividades_soporte WHERE {propietario_sql}", propietario_params).fetchone()[0]
    
    ahora_dt = datetime.now()
    hora_actual = ahora_dt.strftime("%H:%M")
    hora_fin_estimada = (ahora_dt + timedelta(hours=1)).strftime("%H:%M")
    fecha_inicio_certificado = date.today()
    try:
        fecha_caducidad_sugerida = fecha_inicio_certificado.replace(
            year=fecha_inicio_certificado.year + 1
        )
    except ValueError:
        fecha_caducidad_sugerida = fecha_inicio_certificado.replace(
            year=fecha_inicio_certificado.year + 1, day=28
        )
    conn.close()

    return render_template("actividades.html",
                           actividades=actividades,
                           actividades_vencidas=actividades_vencidas,
                           trabajadores=trabajadores,
                           filtro_estado=filtro_estado,
                           filtro_cat=filtro_cat,
                           filtro_periodo=filtro_periodo,
                           actividad_nueva_id=actividad_nueva_id,
                           mostrar_tareas_vencidas=mostrar_tareas_vencidas,
                           total_pendientes=total_pendientes,
                           total_proceso=total_proceso,
                           total_completadas=total_completadas,
                           total_general=total_general,
                           hoy=datetime.now().strftime("%Y-%m-%d"),
                           fecha_caducidad_sugerida=fecha_caducidad_sugerida.isoformat(),
                           hora_actual=hora_actual,
                           hora_fin_estimada=hora_fin_estimada)

@app.route("/actividades/nueva", methods=["POST"])
@permiso_requerido("actividades", "modificar")
@login_required
def nueva_actividad():
    titulo = request.form.get("titulo", "").strip()
    descripcion = request.form.get("descripcion", "").strip()
    categoria = request.form.get("categoria", "SOPORTE TECNICO").strip()
    area = request.form.get("area_solicitante", "").strip()
    prioridad = request.form.get("prioridad", "MEDIA").strip()
    estado = request.form.get("estado", "PENDIENTE").strip()
    try:
        validar_campos_actividad(titulo, descripcion, categoria, area, prioridad, estado)
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_actividades"))
    es_certificado_digital = es_solicitud_certificado_digital(categoria)
    if es_certificado_digital and estado == "COMPLETADA":
        flash("Complete las solicitudes de token o certificado desde el flujo de cierre de la tarea.", "warning")
        return redirect(url_for("ver_actividades"))
    try:
        fecha_prog = validar_fecha_formulario(
            request.form.get("fecha_programada") or date.today().isoformat(),
            "la fecha programada",
            obligatoria=True,
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_actividades"))
    h_inicio = request.form.get("hora_inicio", "").strip()
    h_fin = request.form.get("hora_fin", "").strip()
    try:
        whatsapp_telefono = validar_numero_contacto(
            request.form.get("whatsapp_telefono"), "El número de WhatsApp"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_actividades"))

    if not h_inicio:
        h_inicio = datetime.now().strftime("%H:%M")
    if not h_fin:
        h_fin = (datetime.now() + timedelta(hours=1)).strftime("%H:%M")
    try:
        h_inicio = validar_hora_formulario(h_inicio, "La hora de inicio")
        h_fin = validar_hora_formulario(h_fin, "La hora de fin")
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_actividades"))

    conn = get_db()
    cursor = conn.cursor()
    trabajador_solicitante_id = request.form.get("trabajador_solicitante_id", "").strip()
    if trabajador_solicitante_id:
        if not re.fullmatch(r"[0-9]+", trabajador_solicitante_id) or not cursor.execute(
            "SELECT id FROM trabajadores WHERE id = ? AND activo = 1",
            (int(trabajador_solicitante_id),),
        ).fetchone():
            conn.close()
            flash("Seleccione un trabajador activo válido del padrón.", "warning")
            return redirect(url_for("ver_actividades"))
    titular_tipo = ""
    titular_trabajador_id = None
    datos_titular = {
        "dni": "", "apellido_paterno": "", "apellido_materno": "",
        "nombres": "", "cargo": "", "oficina": "", "correo": "",
    }
    if es_certificado_digital:
        titular_tipo = request.form.get("titular_tipo", "").strip().upper()
        if titular_tipo not in {"PERSONAL", "TERCERO"}:
            conn.close()
            flash("Indique si el titular del certificado es personal de planta o un tercero.", "warning")
            return redirect(url_for("ver_actividades"))
        if titular_tipo == "PERSONAL":
            trabajador_id = request.form.get("titular_trabajador_id", "").strip()
            if not re.fullmatch(r"[0-9]+", trabajador_id):
                conn.close()
                flash("Seleccione del padrón al trabajador titular del certificado.", "warning")
                return redirect(url_for("ver_actividades"))
            trabajador = cursor.execute(
                "SELECT * FROM trabajadores WHERE id = ? AND activo = 1",
                (int(trabajador_id),),
            ).fetchone()
            if not trabajador:
                conn.close()
                flash("Seleccione un trabajador activo válido del padrón.", "warning")
                return redirect(url_for("ver_actividades"))
            titular_trabajador_id = trabajador["id"]
            datos_titular = {
                "dni": trabajador["dni"],
                "apellido_paterno": trabajador["apellido_paterno"],
                "apellido_materno": trabajador["apellido_materno"],
                "nombres": trabajador["nombres"],
                "cargo": trabajador["cargo"] or "",
                "oficina": "",
                "correo": trabajador["correo_institucional"] or trabajador["correo_personal"] or "",
            }
        else:
            try:
                datos_titular = datos_titular_tercero(request.form)
            except ValueError as error:
                conn.close()
                flash(str(error), "warning")
                return redirect(url_for("ver_actividades"))
    estado_iniciado_el = time.time() if estado == "EN PROGRESO" else None
    cursor.execute("""
        INSERT INTO actividades_soporte (
            titulo, descripcion, categoria, area_solicitante, prioridad, estado,
            fecha_programada, hora_inicio, hora_fin, whatsapp_telefono, usuario_id,
            estado_iniciado_el, trabajador_solicitante_id, titular_tipo,
            titular_trabajador_id, titular_dni, titular_apellido_paterno,
            titular_apellido_materno, titular_nombres, titular_cargo,
            titular_oficina, titular_correo
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (titulo, descripcion, categoria, area, prioridad, estado, fecha_prog, h_inicio, h_fin,
          whatsapp_telefono,
          session.get("usuario_id"), estado_iniciado_el,
          int(trabajador_solicitante_id) if trabajador_solicitante_id else None,
          titular_tipo, titular_trabajador_id, datos_titular["dni"],
          datos_titular["apellido_paterno"], datos_titular["apellido_materno"],
          datos_titular["nombres"], datos_titular["cargo"], datos_titular["oficina"],
          datos_titular["correo"]))
    actividad_id = cursor.lastrowid
    conn.commit()
    conn.close()

    flash("Actividad registrada exitosamente.", "success")
    return redirect(url_for("ver_actividades", estado="TODOS", nueva=actividad_id))

@app.route("/actividades/editar", methods=["POST"])
@permiso_requerido("actividades", "modificar")
@login_required
def editar_actividad():
    try:
        actividad_id = validar_id_formulario(
            request.form.get("actividad_id"), "actividad"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_actividades"))
    titulo = request.form.get("titulo", "").strip()
    descripcion = request.form.get("descripcion", "").strip()
    categoria = request.form.get("categoria", "SOPORTE TECNICO").strip()
    area = request.form.get("area_solicitante", "").strip()
    prioridad = request.form.get("prioridad", "MEDIA").strip()
    estado = request.form.get("estado", "PENDIENTE").strip()
    try:
        validar_campos_actividad(titulo, descripcion, categoria, area, prioridad, estado)
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_actividades"))
    if es_solicitud_certificado_digital(categoria) and estado == "COMPLETADA":
        conn = get_db()
        propietario_sql, propietario_params = filtro_propietario()
        estado_actual = conn.execute(
            f"""
                SELECT actividades_soporte.estado,
                       EXISTS(
                           SELECT 1 FROM certificados_digitales
                           WHERE certificados_digitales.actividad_id = actividades_soporte.id
                       ) AS certificado_registrado
                FROM actividades_soporte
                WHERE actividades_soporte.id = ? AND {propietario_sql}
            """,
            (actividad_id, *propietario_params),
        ).fetchone()
        conn.close()
        if estado_actual and estado_actual["estado"] != "COMPLETADA" and not estado_actual["certificado_registrado"]:
            flash("Complete las solicitudes de token o certificado desde el flujo de cierre de la tarea.", "warning")
            return redirect(url_for("ver_actividades"))
    try:
        fecha_prog = validar_fecha_formulario(
            request.form.get("fecha_programada") or date.today().isoformat(),
            "la fecha programada",
            obligatoria=True,
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_actividades"))
    h_inicio = request.form.get("hora_inicio", "").strip()
    h_fin = request.form.get("hora_fin", "").strip()
    solucion = request.form.get("solucion_aplicada", "").strip()
    try:
        whatsapp_telefono = validar_numero_contacto(
            request.form.get("whatsapp_telefono"), "El número de WhatsApp"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_actividades"))
    if len(solucion) > 5000:
        flash("La solución aplicada no puede superar los 5000 caracteres.", "warning")
        return redirect(url_for("ver_actividades"))
    try:
        h_inicio = validar_hora_formulario(h_inicio, "La hora de inicio")
        h_fin = validar_hora_formulario(h_fin, "La hora de fin")
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_actividades"))

    conn = get_db()
    propietario_sql, propietario_params = filtro_propietario()
    conn.cursor().execute(f"""
        UPDATE actividades_soporte 
        SET titulo = ?, descripcion = ?, categoria = ?, area_solicitante = ?, prioridad = ?,
            estado = ?, fecha_programada = ?, hora_inicio = ?, hora_fin = ?, whatsapp_telefono = ?, solucion_aplicada = ?,
            estado_iniciado_el = CASE
                WHEN estado = 'EN PROGRESO' AND estado_iniciado_el IS NOT NULL THEN estado_iniciado_el
                WHEN ? = 'EN PROGRESO' THEN ?
                ELSE NULL
            END
        WHERE id = ? AND {propietario_sql}
    """, (titulo, descripcion, categoria, area, prioridad, estado, fecha_prog, h_inicio, h_fin,
          whatsapp_telefono,
          solucion, estado, time.time(), actividad_id, *propietario_params))
    conn.commit()
    conn.close()

    flash("Actividad actualizada correctamente.", "success")
    return redirect(url_for("ver_actividades"))

@app.route("/actividades/estado/<int:actividad_id>/<nuevo_estado>", methods=["POST"])
@permiso_requerido("actividades", "modificar")
@login_required
def cambiar_estado_actividad(actividad_id, nuevo_estado):
    if nuevo_estado in ["PENDIENTE", "EN PROGRESO", "COMPLETADA"]:
        conn = get_db()
        propietario_sql, propietario_params = filtro_propietario()
        cursor = conn.cursor()
        if nuevo_estado == "COMPLETADA":
            actividad = cursor.execute(f"""
                SELECT actividades_soporte.categoria, actividades_soporte.titulo,
                       actividades_soporte.descripcion,
                       EXISTS(
                           SELECT 1 FROM certificados_digitales
                           WHERE certificados_digitales.actividad_id = actividades_soporte.id
                       ) AS certificado_registrado
                FROM actividades_soporte
                WHERE id = ? AND {propietario_sql}
            """, (actividad_id, *propietario_params)).fetchone()
            if actividad and es_solicitud_certificado_digital(
                actividad["categoria"]
            ) and not actividad["certificado_registrado"]:
                conn.close()
                flash("Complete esta solicitud desde el botón COMPLETADA para registrar el certificado digital.", "warning")
                return redirect(request.referrer or url_for("ver_actividades"))
        cursor.execute(f"""
            UPDATE actividades_soporte
            SET estado = ?,
                estado_iniciado_el = CASE
                    WHEN ? = 'EN PROGRESO' THEN
                        CASE
                            WHEN estado = 'EN PROGRESO' AND estado_iniciado_el IS NOT NULL THEN estado_iniciado_el
                            ELSE ?
                        END
                    ELSE NULL
                END
            WHERE id = ? AND {propietario_sql}
        """, (nuevo_estado, nuevo_estado, time.time(), actividad_id, *propietario_params))
        actualizado = cursor.rowcount > 0
        conn.commit()
        conn.close()
        if actualizado:
            session["abrir_tareas_vencidas"] = True
            if nuevo_estado == "PENDIENTE":
                flash("La tarea se mantiene como PENDIENTE porque no se completó; seguirá en TAREAS NO REALIZADAS.", "warning")
            else:
                flash(f"La tarea se marcó correctamente como {nuevo_estado}.", "success")
        else:
            flash("No se encontró la tarea o no tienes permiso para modificarla.", "danger")
    else:
        flash("El estado solicitado no es válido.", "danger")
    return redirect(request.referrer or url_for("ver_actividades"))

@app.route("/actividades/acciones-realizadas", methods=["POST"])
@permiso_requerido("actividades", "modificar")
@login_required
def guardar_acciones_realizadas():
    try:
        actividad_id = validar_id_formulario(
            request.form.get("actividad_id"), "actividad"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_actividades"))
    acciones = request.form.get("solucion_aplicada", "").strip()

    if not acciones:
        flash("Debe registrar las acciones realizadas antes de completar la actividad.", "warning")
        return redirect(url_for("ver_actividades"))

    conn = get_db()
    propietario_sql, propietario_params = filtro_propietario()
    cursor = conn.cursor()
    cursor.execute("BEGIN IMMEDIATE")
    actividad = cursor.execute(f"""
        SELECT * FROM actividades_soporte
        WHERE id = ? AND {propietario_sql}
    """, (actividad_id, *propietario_params)).fetchone()
    if not actividad:
        conn.rollback()
        conn.close()
        flash("No se encontró la tarea o no tienes permiso para modificarla.", "danger")
        return redirect(url_for("ver_actividades"))

    certificado_registrado = False
    debe_registrar_certificado = request.form.get("registrar_certificado_digital") == "1"
    if debe_registrar_certificado and es_solicitud_certificado_digital(
        actividad["categoria"]
    ):
        certificado_existente = cursor.execute(
            "SELECT id FROM certificados_digitales WHERE actividad_id = ?",
            (actividad_id,),
        ).fetchone()
        if not certificado_existente:
            titular_tipo = (
                request.form.get("titular_tipo", "").strip().upper()
                or actividad["titular_tipo"]
                or ""
            )
            tipo_certificado = request.form.get("tipo_certificado", "").strip().upper()
            numero_serie = request.form.get("numero_serie", "").strip()
            nombre_host = request.form.get("nombre_host", "").strip()
            titular_trabajador_id = None
            try:
                if titular_tipo not in {"PERSONAL", "TERCERO"}:
                    raise ValueError("Indique si el titular del certificado es personal de planta o un tercero.")
                if titular_tipo == "PERSONAL":
                    trabajador_id = (
                        request.form.get("titular_trabajador_id", "").strip()
                        or str(actividad["titular_trabajador_id"] or "")
                        or str(actividad["trabajador_solicitante_id"] or "")
                    )
                    if not re.fullmatch(r"[0-9]+", trabajador_id):
                        raise ValueError("Seleccione al trabajador titular del certificado.")
                    trabajador = cursor.execute(
                        "SELECT * FROM trabajadores WHERE id = ? AND activo = 1",
                        (int(trabajador_id),),
                    ).fetchone()
                    if not trabajador:
                        raise ValueError("Seleccione un trabajador activo del padrón.")
                    titular_trabajador_id = trabajador["id"]
                    datos_titular = {
                        "dni": trabajador["dni"],
                        "apellido_paterno": trabajador["apellido_paterno"],
                        "apellido_materno": trabajador["apellido_materno"],
                        "nombres": trabajador["nombres"],
                        "cargo": trabajador["cargo"] or "",
                        "oficina": "",
                        "correo": trabajador["correo_institucional"] or trabajador["correo_personal"] or "",
                    }
                else:
                    datos_tercero = {
                        "titular_dni": (
                            request.form.get("titular_dni", "").strip()
                            or actividad["titular_dni"] or ""
                        ),
                        "titular_apellido_paterno": (
                            request.form.get("titular_apellido_paterno", "").strip()
                            or actividad["titular_apellido_paterno"] or ""
                        ),
                        "titular_apellido_materno": (
                            request.form.get("titular_apellido_materno", "").strip()
                            or actividad["titular_apellido_materno"] or ""
                        ),
                        "titular_nombres": (
                            request.form.get("titular_nombres", "").strip()
                            or actividad["titular_nombres"] or ""
                        ),
                        "titular_cargo": (
                            request.form.get("titular_cargo", "").strip()
                            or actividad["titular_cargo"] or ""
                        ),
                        "titular_oficina": (
                            request.form.get("titular_oficina", "").strip()
                            or actividad["titular_oficina"] or ""
                        ),
                        "titular_correo": (
                            request.form.get("titular_correo", "").strip()
                            or actividad["titular_correo"] or ""
                        ),
                    }
                    datos_titular = datos_titular_tercero(datos_tercero)
                if tipo_certificado not in {"TOKEN", "PARA PC"}:
                    raise ValueError("Seleccione si se trata de un token o de un certificado para PC.")
                if tipo_certificado == "TOKEN" and not numero_serie:
                    raise ValueError("Ingrese el número de serie del token.")
                if tipo_certificado == "PARA PC" and not nombre_host:
                    raise ValueError("Ingrese el nombre del host de la PC donde se instaló.")
                if len(numero_serie) > 150 or len(nombre_host) > 255:
                    raise ValueError("La serie o el nombre del host exceden la longitud permitida.")
                fecha_inicio = validar_fecha_formulario(
                    request.form.get("fecha_inicio"), "la fecha de inicio", obligatoria=True
                )
                fecha_caducidad = validar_fecha_formulario(
                    request.form.get("fecha_caducidad"), "la fecha de caducidad", obligatoria=True
                )
                if fecha_caducidad < fecha_inicio:
                    raise ValueError("La fecha de caducidad no puede ser anterior a la fecha de inicio.")
            except ValueError as error:
                conn.rollback()
                conn.close()
                flash(str(error), "warning")
                return redirect(url_for("ver_actividades"))

            datos_certificado = {
                "dni": datos_titular["dni"],
                "tipo_certificado": tipo_certificado,
                "fecha_inicio": fecha_inicio,
                "fecha_caducidad": fecha_caducidad,
            }
            if buscar_certificado_duplicado(cursor, datos_certificado):
                conn.rollback()
                conn.close()
                flash("Ya existe un certificado de este tipo para el titular durante esas fechas.", "warning")
                return redirect(url_for("ver_actividades"))

            cursor.execute("""
                INSERT INTO certificados_digitales (
                    dni, apellido_paterno, apellido_materno, nombres, cargo, oficina,
                    correo, tipo_certificado, trabajador_id, titular_tipo,
                    fecha_inicio, fecha_caducidad, numero_serie, nombre_host, actividad_id
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                datos_titular["dni"], datos_titular["apellido_paterno"],
                datos_titular["apellido_materno"], datos_titular["nombres"],
                datos_titular["cargo"], datos_titular["oficina"],
                datos_titular["correo"], tipo_certificado, titular_trabajador_id,
                titular_tipo, fecha_inicio, fecha_caducidad,
                numero_serie if tipo_certificado == "TOKEN" else "",
                nombre_host if tipo_certificado == "PARA PC" else "",
                actividad_id,
            ))
            certificado_registrado = True

    cursor.execute(f"""
        UPDATE actividades_soporte
        SET estado = 'COMPLETADA', solucion_aplicada = ?, estado_iniciado_el = NULL
        WHERE id = ? AND {propietario_sql}
    """, (acciones, actividad_id, *propietario_params))
    conn.commit()
    conn.close()

    if certificado_registrado:
        flash("Acciones realizadas guardadas y certificado registrado en TOKENS DIGITALES.", "success")
    else:
        flash("Acciones realizadas guardadas correctamente.", "success")
    return redirect(url_for("ver_actividades"))

@app.route("/actividades/eliminar/<int:actividad_id>", methods=["POST"])
@permiso_requerido("actividades", "eliminar")
@login_required
def eliminar_actividad(actividad_id):
    conn = get_db()
    propietario_sql, propietario_params = filtro_propietario()
    conn.cursor().execute(f"DELETE FROM actividades_soporte WHERE id = ? AND {propietario_sql}", (actividad_id, *propietario_params))
    conn.commit()
    conn.close()
    flash("Actividad eliminada de la bitácora.", "success")
    return redirect(url_for("ver_actividades"))

@app.route("/api/actividades-calendario")
@login_required
def api_actividades_calendario():
    conn = get_db()
    propietario_sql, propietario_params = filtro_propietario()
    filas = conn.cursor().execute(f"SELECT * FROM actividades_soporte WHERE {propietario_sql}", propietario_params).fetchall()
    conn.close()

    colores = {
        "PENDIENTE": "#dc3545",
        "EN PROGRESO": "#ffc107",
        "COMPLETADA": "#198754"
    }

    eventos = []
    for f in filas:
        f_prog = f["fecha_programada"] or datetime.now().strftime("%Y-%m-%d")
        h_ini = f["hora_inicio"] or "08:00"
        h_fin = f["hora_fin"] or "09:00"
        codigo_control = codigo_control_actividad(f["id"])
        
        eventos.append({
            "id": f["id"],
            "title": f"[{codigo_control}] [{f['categoria']}] {f['titulo']}",
            "start": f"{f_prog}T{h_ini}:00",
            "end": f"{f_prog}T{h_fin}:00",
            "backgroundColor": colores.get(f["estado"], "#0d6efd"),
            "borderColor": colores.get(f["estado"], "#0d6efd"),
            "description": f["descripcion"] or "",
            "area": f["area_solicitante"] or "",
            "estado": f["estado"],
            "prioridad": f["prioridad"]
        })
    return jsonify(eventos)

@app.route("/api/actividades-alertas")
@permiso_requerido("actividades", "ver")
@login_required
def api_actividades_alertas():
    ahora = datetime.now()
    limite = ahora + timedelta(minutes=5)
    propietario_sql, propietario_params = filtro_propietario()
    conn = get_db()
    filas = conn.cursor().execute(f"""
        SELECT id, titulo, area_solicitante, fecha_programada, hora_inicio, whatsapp_telefono
        FROM actividades_soporte
        WHERE {propietario_sql}
          AND estado IN ('PENDIENTE', 'EN PROGRESO')
          AND fecha_programada IS NOT NULL AND fecha_programada != ''
          AND hora_inicio IS NOT NULL AND hora_inicio != ''
          AND datetime(fecha_programada || ' ' || hora_inicio) BETWEEN datetime(?) AND datetime(?)
        ORDER BY fecha_programada, hora_inicio, id
    """, (*propietario_params, ahora.isoformat(sep=" ", timespec="seconds"),
          limite.isoformat(sep=" ", timespec="seconds"))).fetchall()
    conn.close()
    return jsonify([
        {
            "id": fila["id"],
            "titulo": fila["titulo"],
            "area_solicitante": fila["area_solicitante"] or "",
            "fecha_programada": fila["fecha_programada"],
            "hora_inicio": fila["hora_inicio"],
            "whatsapp_telefono": fila["whatsapp_telefono"] or "",
        }
        for fila in filas
    ])

@app.route("/actividades/exportar-excel")
@permiso_requerido("actividades", "reportar")
@login_required
def exportar_actividades_excel():
    conn = get_db()
    cursor = conn.cursor()
    propietario_sql, propietario_params = filtro_propietario()
    filas = cursor.execute(f"""
        SELECT id, fecha_programada, hora_inicio, hora_fin, area_solicitante, categoria,
               titulo, descripcion, prioridad, estado, solucion_aplicada
        FROM actividades_soporte
        WHERE {propietario_sql}
        ORDER BY fecha_programada DESC, hora_inicio ASC
    """, propietario_params).fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bitácora de Soporte TI"

    headers = [
        "ID DE CONTROL", "FECHA", "HORA INICIO", "HORA FIN", "ÁREA SOLICITANTE", "CATEGORÍA",
        "ACTIVIDAD / TAREA", "DETALLE / DESCRIPCIÓN", "PRIORIDAD", "ESTADO", "SOLUCIÓN APLICADA / REPORTE"
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )

    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border

    ws.row_dimensions.height = 28

    cols_centradas = (1, 2, 3, 4, 5, 9, 10)
    for r_idx, f in enumerate(filas, start=2):
        row_data = [
            codigo_control_actividad(f["id"]),
            sanitizar_texto_excel(formatear_solo_fecha(f["fecha_programada"])),
            sanitizar_texto_excel(f["hora_inicio"]),
            sanitizar_texto_excel(f["hora_fin"]),
            sanitizar_texto_excel(f["area_solicitante"]),
            sanitizar_texto_excel(f["categoria"]),
            sanitizar_texto_excel(f["titulo"]),
            sanitizar_texto_excel(f["descripcion"]),
            sanitizar_texto_excel(f["prioridad"]),
            sanitizar_texto_excel(f["estado"]),
            sanitizar_texto_excel(f["solucion_aplicada"])
        ]
        ws.append(row_data)
        for col_num in range(1, len(headers) + 1):
            c = ws.cell(row=r_idx, column=col_num)
            c.border = thin_border
            if col_num in cols_centradas:
                c.alignment = Alignment(horizontal="center", vertical="center")

    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 14)

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    nombre_descarga = f"Bitacora_Actividades_TI_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(buffer, as_attachment=True, download_name=nombre_descarga, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/actividades/exportar-docx", methods=["GET", "POST"])
@permiso_requerido("actividades", "reportar")
@login_required
def exportar_actividades_docx():
    periodo_desde = request.values.get("periodo_desde", "").strip()
    periodo_hasta = request.values.get("periodo_hasta", "").strip()
    categoria = request.values.get("categoria", "").strip()
    estado = request.values.get("estado", "").strip()

    conn = get_db()
    cursor = conn.cursor()
    propietario_sql, propietario_params = filtro_propietario()

    query = f"SELECT * FROM actividades_soporte WHERE {propietario_sql}"
    params = list(propietario_params)

    if periodo_desde:
        query += " AND fecha_programada >= ?"
        params.append(periodo_desde)
    if periodo_hasta:
        query += " AND fecha_programada <= ?"
        params.append(periodo_hasta)
    if categoria and categoria != "TODAS":
        query += " AND categoria = ?"
        params.append(categoria)
    if estado and estado != "TODOS":
        query += " AND estado = ?"
        params.append(estado)

    query += " ORDER BY categoria ASC, fecha_programada ASC, hora_inicio ASC"
    filas = cursor.execute(query, params).fetchall()
    conn.close()

    actividades_lista = [dict(f) for f in filas]
    for actividad in actividades_lista:
        actividad["codigo_control"] = codigo_control_actividad(actividad["id"])

    nombre_descarga = f"Reporte_Actividades_TI_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    ruta_salida = os.path.join(ACTAS_FOLDER, nombre_descarga)

    try:
        generar_reporte_actividades_docx(
            actividades_lista=actividades_lista,
            periodo_desde=periodo_desde,
            periodo_hasta=periodo_hasta,
            categoria_filtro=categoria,
            ruta_salida=ruta_salida
        )

        return send_file(
            ruta_salida,
            as_attachment=True,
            download_name=nombre_descarga,
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
    except Exception as e:
        flash(f"Error al generar el reporte Word de actividades: {e}", "danger")
        return redirect(url_for("ver_actividades"))

# ================= API PARA FRONTEND MODERNO =================
@app.route("/api/prestamos/resumen")
@login_required
def api_prestamos_resumen():
    conn = get_db()
    cursor = conn.cursor()

    categorias = ["MOVILES", "TOKENS", "INFORMATICOS", "MOBILIARIO"]
    resumen = {}

    for cat in categorias:
        row = cursor.execute(
            "SELECT COUNT(*) AS total, SUM(CASE WHEN estado='EN PRESTAMO' THEN 1 ELSE 0 END) AS prestados FROM equipos WHERE categoria=?",
            (cat,)
        ).fetchone()
        resumen[cat] = {
            "total": row[0] or 0,
            "prestados": row[1] or 0,
            "almacen": (row[0] or 0) - (row[1] or 0)
        }

    conn.close()
    return jsonify(resumen)

@app.route("/api/prestamos/<categoria>")
@login_required
def api_prestamos_categoria(categoria):
    cat = categoria.upper()
    if cat not in ["MOVILES", "TOKENS", "INFORMATICOS", "MOBILIARIO"]:
        return jsonify({"error": "Categoría no válida"}), 400

    conn = get_db()
    cursor = conn.cursor()

    query = """
    SELECT
        e.id, e.codigo_margesi, e.descripcion, e.estado,
        p.id AS prestamo_id, t.nombres || ' ' || t.apellido_paterno AS custodio
    FROM equipos e
    LEFT JOIN prestamos p ON e.id = p.equipo_id AND p.estado = 'ACTIVO'
    LEFT JOIN trabajadores t ON p.trabajador_id = t.id
    WHERE e.categoria = ?
    ORDER BY CASE WHEN e.estado = 'EN PRESTAMO' THEN 0 ELSE 1 END, e.codigo_margesi ASC
    """
    equipos = cursor.execute(query, (cat,)).fetchall()
    conn.close()

    return jsonify([dict(row) for row in equipos])

# ================= HUB DE PRÉSTAMOS =================
@app.route("/prestamos")
@permiso_requerido("prestamos", "ver")
@login_required
def prestamos_hub():
    conn = get_db()
    cursor = conn.cursor()
    
    moviles = cursor.execute("SELECT COUNT(*) AS total, SUM(CASE WHEN estado='EN PRESTAMO' THEN 1 ELSE 0 END) AS prestados FROM equipos WHERE categoria='MOVILES'").fetchone()
    tokens = cursor.execute("SELECT COUNT(*) AS total, SUM(CASE WHEN estado='EN PRESTAMO' THEN 1 ELSE 0 END) AS prestados FROM equipos WHERE categoria='TOKENS'").fetchone()
    informaticos = cursor.execute("SELECT COUNT(*) AS total, SUM(CASE WHEN estado='EN PRESTAMO' THEN 1 ELSE 0 END) AS prestados FROM equipos WHERE categoria='INFORMATICOS'").fetchone()
    mobiliario = cursor.execute("SELECT COUNT(*) AS total, SUM(CASE WHEN estado='EN PRESTAMO' THEN 1 ELSE 0 END) AS prestados FROM equipos WHERE categoria='MOBILIARIO'").fetchone()
    trabajadores = cursor.execute("""
        SELECT id, dni, cargo,
               TRIM(COALESCE(nombres, '') || ' ' || COALESCE(apellido_paterno, '') || ' ' || COALESCE(apellido_materno, '')) AS nombre_completo
        FROM trabajadores
        WHERE activo = 1
        ORDER BY apellido_paterno ASC, apellido_materno ASC, nombres ASC
    """).fetchall()
    conn.close()

    return render_template("prestamos_hub.html", moviles=moviles, tokens=tokens, informaticos=informaticos, mobiliario=mobiliario, trabajadores=trabajadores)

# ================= VISTA DE CADA SUBMÓDULO DE PRÉSTAMO =================
@app.route("/prestamos/<categoria>")
@permiso_requerido("prestamos", "ver")
@login_required
def ver_submodulo(categoria):
    cat = categoria.upper()
    if cat not in ["MOVILES", "TOKENS", "INFORMATICOS", "MOBILIARIO"]:
        return redirect(url_for("prestamos_hub"))

    conn = get_db()
    cursor = conn.cursor()

    query = """
    SELECT 
        e.*,
        p.id AS prestamo_id,
        p.fecha_prestamo,
        p.archivo_acta_entrega,
        t.id AS trabajador_id,
        t.dni AS trabajador_dni,
        (t.nombres || ' ' || t.apellido_paterno || ' ' || t.apellido_materno) AS trabajador_nombre,
        t.cargo AS trabajador_cargo,
        t.telefono AS trabajador_telefono,
        t.celular_institucional AS trabajador_celular_institucional
    FROM equipos e
    LEFT JOIN prestamos p ON e.id = p.equipo_id AND p.estado = 'ACTIVO'
    LEFT JOIN trabajadores t ON p.trabajador_id = t.id
    WHERE e.categoria = ?
    ORDER BY CASE WHEN e.estado = 'EN PRESTAMO' THEN 0 ELSE 1 END, p.fecha_prestamo DESC, e.codigo_margesi ASC
    """
    equipos = cursor.execute(query, (cat,)).fetchall()
    trabajadores = cursor.execute("""
        SELECT id, dni, (nombres || ' ' || apellido_paterno || ' ' || apellido_materno) AS nombre_completo, cargo 
        FROM trabajadores 
        WHERE activo = 1
        ORDER BY nombres ASC
    """).fetchall()

    tipos_raw = cursor.execute("SELECT DISTINCT descripcion FROM equipos WHERE categoria = ? ORDER BY descripcion ASC", (cat,)).fetchall()
    tipos_disponibles = [r[0] for r in tipos_raw if r[0]]

    total_cat = len(equipos)
    prestados_cat = sum(1 for eq in equipos if eq["estado"] == "EN PRESTAMO")
    almacen_cat = total_cat - prestados_cat
    conn.close()

    nombres_titulos = {
        "MOVILES": "Submódulo de Equipos Móviles (Celulares / Tablets)",
        "TOKENS": "Submódulo de Tokens Digitales / Firmas Criptográficas",
        "INFORMATICOS": "Submódulo de Equipos Informáticos y Audiovisuales",
        "MOBILIARIO": "Submódulo de Mobiliario y Bienes Patrimoniales"
    }

    return render_template("dashboard_categoria.html", 
                           equipos=equipos, 
                           trabajadores=trabajadores, 
                           categoria=cat,
                           titulo_categoria=nombres_titulos.get(cat, cat),
                           tipos_disponibles=tipos_disponibles,
                           total_cat=total_cat,
                           prestados_cat=prestados_cat,
                           almacen_cat=almacen_cat)

@app.route("/api/equipos/buscar-codigo/<codigo>")
@login_required
def api_buscar_equipo_codigo(codigo):
    codigo_limpio = (codigo or "").strip()
    if not codigo_limpio:
        return jsonify({"error": "Código vacío"}), 400

    conn = get_db()
    equipo = conn.execute(
        """
        SELECT e.id, e.codigo_margesi, e.codigo_interno, e.categoria,
               e.descripcion, e.tipo_equipo, e.marca, e.modelo,
               e.serie_medidas, e.numero_serie, e.estado, p.id AS prestamo_id,
               COALESCE(s.estado_existencia, 'PENDIENTE') AS supervision_estado
        FROM equipos e
        LEFT JOIN prestamos p ON e.id = p.equipo_id AND p.estado = 'ACTIVO'
        LEFT JOIN supervision_inventario s ON s.equipo_id = e.id
        WHERE e.codigo_margesi = ? OR e.codigo_interno = ?
        LIMIT 1
        """,
        (codigo_limpio, codigo_limpio)
    ).fetchone()
    conn.close()

    if not equipo:
        return jsonify({"error": f"No se encontró un equipo con el código {codigo_limpio}"}), 404

    return jsonify({
        "id": equipo["id"],
        "codigo": equipo["codigo_margesi"] or equipo["codigo_interno"],
        "categoria": equipo["categoria"],
        "descripcion": equipo["descripcion"] or equipo["tipo_equipo"] or "Equipo",
        "marca": equipo["marca"] or "",
        "modelo": equipo["modelo"] or "",
        "serie": equipo["serie_medidas"] or equipo["numero_serie"] or "",
        "estado": equipo["estado"],
        "prestamo_id": equipo["prestamo_id"],
        "supervision_estado": equipo["supervision_estado"],
    })


@app.route("/api/equipos/verificar-codigo")
@login_required
def api_verificar_codigo_equipo():
    codigo = request.args.get("codigo", "").strip()
    if not codigo:
        return jsonify({"existe": False})

    conn = get_db()
    equipo = buscar_equipo_por_codigo(conn.cursor(), codigo)
    conn.close()
    if not equipo:
        return jsonify({"existe": False})

    return jsonify({
        "existe": True,
        "codigo": equipo["codigo_margesi"] or equipo["codigo_interno"],
        "categoria": equipo["categoria"],
        "descripcion": equipo["descripcion"] or "",
    })


@app.route("/api/historial-equipo/<int:equipo_id>")
@login_required
def api_historial_equipo(equipo_id):
    conn = get_db()
    cursor = conn.cursor()

    eq = cursor.execute("SELECT * FROM equipos WHERE id = ?", (equipo_id,)).fetchone()
    if not eq:
        conn.close()
        return jsonify({"error": "Equipo no encontrado"}), 404

    query = """
    SELECT 
        p.id,
        p.fecha_prestamo,
        p.fecha_devolucion,
        p.estado,
        p.observaciones_entrega,
        p.observaciones_devolucion,
        p.archivo_acta_entrega,
        t.dni,
        (t.nombres || ' ' || t.apellido_paterno || ' ' || t.apellido_materno) AS custodio,
        t.cargo,
        t.telefono
    FROM prestamos p
    JOIN trabajadores t ON p.trabajador_id = t.id
    WHERE p.equipo_id = ?
    ORDER BY p.fecha_prestamo DESC
    """
    filas = cursor.execute(query, (equipo_id,)).fetchall()
    conn.close()

    historial = []
    for f in filas:
        historial.append({
            "id": f["id"],
            "fecha_prestamo": str(f["fecha_prestamo"] or ""),
            "fecha_devolucion": str(f["fecha_devolucion"] or "Aún en custodia"),
            "duracion": calcular_duracion(f["fecha_prestamo"], f["fecha_devolucion"]),
            "estado": f["estado"],
            "custodio": f["custodio"],
            "dni": f["dni"],
            "cargo": f["cargo"],
            "telefono": f["telefono"],
            "observaciones_entrega": f["observaciones_entrega"] or "-",
            "observaciones_devolucion": f["observaciones_devolucion"] or "-",
            "archivo_acta": f["archivo_acta_entrega"]
        })

    return jsonify({
        "codigo_margesi": eq["codigo_margesi"] or eq["codigo_interno"],
        "descripcion": eq["descripcion"] or eq["tipo_equipo"],
        "marca": eq["marca"],
        "modelo": eq["modelo"],
        "serie": eq["serie_medidas"] or eq["numero_serie"],
        "estado_actual": eq["estado"],
        "total_prestamos": len(historial),
        "historial": historial
    })

@app.route("/equipos/nuevo", methods=["GET", "POST"])
@permiso_requerido("prestamos", "modificar")
@login_required
def registrar_equipo():
    if request.method == "GET":
        return redirect(url_for("prestamos_hub"))

    cat = request.form.get("categoria", "").strip().upper()
    cod = request.form.get("codigo_margesi", "").strip()
    desc = request.form.get("descripcion", "").strip()
    serie = request.form.get("serie_medidas", "").strip()
    try:
        celular_institucional = validar_numero_contacto(
            request.form.get("celular_institucional"), "El celular institucional"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))
    if cat not in {"MOVILES", "TOKENS", "INFORMATICOS", "MOBILIARIO"}:
        flash("La categoría seleccionada no es válida.", "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))
    if not cod or not desc:
        flash("El código y la descripción del bien son obligatorios.", "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))

    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("BEGIN IMMEDIATE")
    equipo_duplicado = buscar_equipo_por_codigo(cursor, cod)
    if equipo_duplicado:
        codigo_existente = equipo_duplicado["codigo_margesi"] or equipo_duplicado["codigo_interno"]
        conn.close()
        flash(
            f"El código Margesí {cod} ya está registrado "
            f"(equipo {codigo_existente}). No se puede registrar dos veces.",
            "danger",
        )
        return redirect(f"/prestamos/{cat.lower()}")

    equipo_con_imei = (
        buscar_movil_con_imei(cursor, serie, codigo=cod)
        if cat == "MOVILES" else None
    )
    if equipo_con_imei:
        codigo_existente = (
            equipo_con_imei["codigo_margesi"]
            or equipo_con_imei["codigo_interno"]
            or equipo_con_imei["id"]
        )
        conn.close()
        flash(
            f"El IMEI, serie o código {serie or cod} ya existe en la base de datos "
            f"(equipo {codigo_existente}). No se registró el móvil.",
            "danger",
        )
        return redirect(f"/prestamos/{cat.lower()}")

    if cat == "MOVILES" and celular_ya_registrado_en_otro_equipo(cursor, celular_institucional):
        conn.close()
        flash("Ese número celular ya está registrado en otro equipo móvil.", "danger")
        return redirect(f"/prestamos/{cat.lower()}")

    cursor.execute("""
        INSERT INTO equipos (codigo_margesi, codigo_interno, categoria, tipo_equipo, descripcion, 
                             marca, modelo, serie_medidas, numero_serie,
                             estado_conservacion, color, sede, valor_inicial, valor_neto,
                             observaciones, celular_institucional, estado)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'EN ALMACEN')
    """, (
        cod,
        cod,
        cat,
        desc,
        desc,
        request.form.get("marca", "").strip(),
        request.form.get("modelo", "").strip(),
        serie,
        serie,
        request.form.get("estado_conservacion", "BUENO").strip(),
        request.form.get("color", "").strip(),
        request.form.get("sede", "ABANCAY").strip(),
        request.form.get("valor_inicial", "").strip(),
        request.form.get("valor_neto", "").strip(),
        request.form.get("observaciones", "").strip(),
        celular_institucional
    ))
    conn.commit()
    conn.close()
    flash("Equipo registrado correctamente en Almacén.", "success")
    return redirect(f"/prestamos/{cat.lower()}")

@app.route("/equipos/editar", methods=["GET", "POST"])
@permiso_requerido("prestamos", "modificar")
@login_required
def editar_equipo():
    if request.method == "GET":
        return redirect(url_for("prestamos_hub"))

    try:
        equipo_id = validar_id_formulario(request.form.get("equipo_id"), "bien")
    except ValueError:
        flash("El identificador del bien no es válido.", "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))
    cat = request.form.get("categoria", "INFORMATICOS").strip().upper()
    cod = request.form.get("codigo_margesi", "").strip()
    desc = request.form.get("descripcion", "").strip()
    serie = request.form.get("serie_medidas", "").strip()
    try:
        celular_institucional = validar_numero_contacto(
            request.form.get("celular_institucional"), "El celular institucional"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))
    if cat not in {"MOVILES", "TOKENS", "INFORMATICOS", "MOBILIARIO"}:
        flash("La categoría seleccionada no es válida.", "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))
    if not cod or not desc:
        flash("El código y la descripción del bien son obligatorios.", "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))

    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("BEGIN IMMEDIATE")
    equipo_actual = cursor.execute("""
        SELECT e.categoria, e.celular_institucional, p.trabajador_id
        FROM equipos e
        LEFT JOIN prestamos p ON p.equipo_id = e.id AND p.estado = 'ACTIVO'
        WHERE e.id = ?
    """, (equipo_id,)).fetchone()
    equipo_duplicado = buscar_equipo_por_codigo(cursor, cod, equipo_id)
    if equipo_duplicado:
        codigo_existente = equipo_duplicado["codigo_margesi"] or equipo_duplicado["codigo_interno"]
        conn.close()
        flash(
            f"El código Margesí {cod} ya está registrado "
            f"(equipo {codigo_existente}). No se guardaron los cambios.",
            "danger",
        )
        return redirect(f"/prestamos/{cat.lower()}")

    if equipo_actual and equipo_actual["categoria"] == "MOVILES":
        equipo_con_imei = buscar_movil_con_imei(cursor, serie, equipo_id, codigo=cod)
        if equipo_con_imei:
            codigo_existente = (
                equipo_con_imei["codigo_margesi"]
                or equipo_con_imei["codigo_interno"]
                or equipo_con_imei["id"]
            )
            conn.close()
            flash(
                f"El IMEI, serie o código {serie or cod} ya existe en la base de datos "
                f"(equipo {codigo_existente}). No se registraron los cambios.",
                "danger",
            )
            return redirect(f"/prestamos/{cat.lower()}")

    if cat == "MOVILES" and celular_ya_registrado_en_otro_equipo(
        cursor, celular_institucional, equipo_id
    ):
        conn.close()
        flash("Ese número celular ya está registrado en otro equipo móvil.", "danger")
        return redirect(f"/prestamos/{cat.lower()}")
    if equipo_actual and equipo_actual["categoria"] == "MOVILES" and equipo_actual["trabajador_id"]:
        trabajador_con_celular = buscar_trabajador_con_celular(
            cursor, celular_institucional, equipo_actual["trabajador_id"]
        )
        if trabajador_con_celular:
            nombre = " ".join((
                trabajador_con_celular["nombres"],
                trabajador_con_celular["apellido_paterno"],
                trabajador_con_celular["apellido_materno"],
            )).strip()
            conn.close()
            flash(
                f"El número celular ya está asignado al trabajador {nombre} "
                f"(DNI {trabajador_con_celular['dni']}).",
                "danger",
            )
            return redirect(f"/prestamos/{cat.lower()}")

    cursor.execute("""
        UPDATE equipos 
        SET codigo_margesi = ?, codigo_interno = ?, descripcion = ?, tipo_equipo = ?,
            marca = ?, modelo = ?, serie_medidas = ?, numero_serie = ?,
            estado_conservacion = ?, color = ?, sede = ?, observaciones = ?,
            celular_institucional = ?
        WHERE id = ?
    """, (cod, cod, desc, desc,
          request.form.get("marca", "").strip(),
          request.form.get("modelo", "").strip(),
          serie, serie,
          request.form.get("estado_conservacion", "BUENO").strip(),
          request.form.get("color", "").strip(),
          request.form.get("sede", "ABANCAY").strip(),
          request.form.get("observaciones", "").strip(),
          celular_institucional,
          equipo_id))
    if equipo_actual and equipo_actual["categoria"] == "MOVILES" and equipo_actual["trabajador_id"]:
        cursor.execute("""
            UPDATE trabajadores
            SET celular_institucional = ?, celular_institucional_normalizado = ?
            WHERE id = ?
        """, (
            celular_institucional,
            normalizar_numero_celular(celular_institucional),
            equipo_actual["trabajador_id"],
        ))
    conn.commit()
    conn.close()
    flash("Datos del bien actualizados correctamente.", "success")
    return redirect(f"/prestamos/{cat.lower()}")

@app.route("/equipos/eliminar/<int:equipo_id>", methods=["POST"])
@permiso_requerido("prestamos", "eliminar")
@login_required
def eliminar_equipo(equipo_id):
    cat = request.form.get("categoria", "informaticos").lower()
    conn = get_db()
    cursor = conn.cursor()
    
    eq = cursor.execute("SELECT estado FROM equipos WHERE id = ?", (equipo_id,)).fetchone()
    if eq and eq["estado"] == "EN PRESTAMO":
        flash("No se puede eliminar un bien que se encuentra actualmente en préstamo.", "danger")
    else:
        cursor.execute("DELETE FROM equipos WHERE id = ?", (equipo_id,))
        conn.commit()
        flash("Bien eliminado del inventario correctamente.", "success")
    conn.close()
    return redirect(f"/prestamos/{cat}")

@app.route("/importar-equipos-excel", methods=["POST"])
@permiso_requerido("prestamos", "modificar")
@login_required
def subir_equipos_excel():
    archivo = request.files.get("archivo_equipos")
    categoria_forzada = request.form.get("categoria_forzada", None)
    if categoria_forzada and categoria_forzada.strip().upper() not in {
        "MOVILES", "TOKENS", "INFORMATICOS", "MOBILIARIO",
    }:
        flash("La categoría indicada para importar no es válida.", "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))
    if categoria_forzada:
        categoria_forzada = categoria_forzada.strip().upper()
    if archivo and archivo.filename.endswith((".xlsx", ".xls")):
        ruta = os.path.join(UPLOAD_FOLDER, "margesi_equipos.xlsx")
        archivo.save(ruta)
        resultado = importar_equipos_excel(ruta, categoria_forzada)
        flash(f"Clasificación Exitosa: {resultado['MOVILES']} Móviles, {resultado['TOKENS']} Tokens, {resultado['INFORMATICOS']} Informáticos.", "success")
    else:
        flash("Formato inválido. Debe ser un archivo Excel (.xlsx).", "danger")
    return redirect(request.referrer or url_for("prestamos_hub"))

def _ejecutar_prestamo_individual(cursor, eq, tr, observaciones):
    """Valida, genera acta Word y registra un préstamo individual sobre un cursor activo.

    Retorna ``(acta_generada, nombre_archivo)`` o lanza ``ValueError`` si hay conflicto.
    """
    if eq["estado"] != "EN ALMACEN":
        cod_err = eq["codigo_margesi"] or eq["codigo_interno"] or eq["id"]
        raise ValueError(f"El bien {cod_err} ya no está disponible en almacén.")

    trabajador_id = tr["id"]
    celular_equipo = (eq["celular_institucional"] or "").strip()
    if eq["categoria"] == "MOVILES" and celular_equipo:
        celular_equipo = validar_numero_contacto(
            celular_equipo, "El celular institucional del bien"
        )
        trabajador_con_celular = buscar_trabajador_con_celular(
            cursor, celular_equipo, trabajador_id
        )
        if trabajador_con_celular:
            nombre_dup = " ".join((
                trabajador_con_celular["nombres"],
                trabajador_con_celular["apellido_paterno"],
                trabajador_con_celular["apellido_materno"],
            )).strip()
            raise ValueError(
                f"El celular {celular_equipo} ya está registrado para {nombre_dup} "
                f"(DNI {trabajador_con_celular['dni']})."
            )

    fecha_actual = datetime.now().strftime("%d/%m/%Y %H:%M")
    cod_mostrar = eq["codigo_margesi"] or eq["codigo_interno"] or "EQ"
    nombre_archivo = secure_filename(
        f"Acta_{cod_mostrar}_{tr['dni']}_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.docx"
    )
    ruta_salida = os.path.join(ACTAS_FOLDER, nombre_archivo)

    plantilla = "entrega_celular.docx" if eq["categoria"] == "MOVILES" else "entrega_general.docx"
    ruta_plantilla = os.path.join(PLANTILLAS_FOLDER, plantilla)
    nombre_completo = f"{tr['nombres']} {tr['apellido_paterno']} {tr['apellido_materno']}".strip()

    datos_word = {
        "{{DNI}}": tr["dni"],
        "{{dni}}": tr["dni"],
        "{{NOMBRES_COMPLETOS}}": nombre_completo,
        "{{NOMBRE_COMPLETO}}": nombre_completo,
        "{{NOMBRES}}": tr["nombres"],
        "{{CARGO}}": tr["cargo"],
        "{{TELEFONO}}": tr["telefono"] or "",
        "{{CELULAR_TRABAJADOR}}": tr["celular_institucional"] or "",
        "{{CORREO_INSTITUCIONAL}}": tr["correo_institucional"],
        "{{TIPO_CONTRATO}}": tr["tipo_contrato"],
        "{{FECHA_NACIMIENTO}}": formatear_solo_fecha(tr["fecha_nacimiento"]),
        "{{CODIGO_MARGESI}}": cod_mostrar,
        "{{CODIGO}}": cod_mostrar,
        "{{DESCRIPCION}}": eq["descripcion"] or eq["tipo_equipo"],
        "{{TIPO_EQUIPO}}": eq["descripcion"] or eq["tipo_equipo"],
        "{{MARCA}}": eq["marca"] or "",
        "{{MODELO}}": eq["modelo"] or "",
        "{{SERIE}}": eq["serie_medidas"] or eq["numero_serie"] or "",
        "{{IMEI_1}}": eq["serie_medidas"] or eq["numero_serie"] or "",
        "{{COLOR}}": eq["color"] or "",
        "{{SEDE}}": eq["sede"] or "",
        "{{CELULAR_INSTITUCIONAL}}": eq["celular_institucional"] or "",
        "{{N_LINEA}}": eq["celular_institucional"] or "",
        "{{NUMERO_LINEA}}": eq["celular_institucional"] or "",
        "{{SIM_CARD}}": "",
        "{{ESTADO_CONSERVACION}}": eq["estado_conservacion"] or "",
        "{{OBSERVACIONES_PATRIMONIO}}": eq["observaciones"] or "",
        "{{FECHA_PRESTAMO}}": fecha_actual,
        "{{FECHA}}": fecha_actual,
        "{{OBSERVACIONES}}": observaciones,
        "{{OBSERVACION}}": observaciones,
    }

    acta_generada = False
    if os.path.exists(ruta_plantilla):
        try:
            rellenar_plantilla_docx(ruta_plantilla, datos_word, ruta_salida)
            acta_generada = True
        except Exception:
            nombre_archivo = None
    else:
        nombre_archivo = None

    cursor.execute("""
        INSERT INTO prestamos (equipo_id, trabajador_id, fecha_prestamo, estado, observaciones_entrega, archivo_acta_entrega)
        VALUES (?, ?, CURRENT_TIMESTAMP, 'ACTIVO', ?, ?)
    """, (eq["id"], trabajador_id, observaciones, nombre_archivo))

    cursor.execute("UPDATE equipos SET estado = 'EN PRESTAMO' WHERE id = ?", (eq["id"],))
    if eq["categoria"] == "MOVILES" and celular_equipo:
        cursor.execute("""
            UPDATE trabajadores
            SET celular_institucional = ?, celular_institucional_normalizado = ?
            WHERE id = ?
        """, (celular_equipo, normalizar_numero_celular(celular_equipo), trabajador_id))

    return acta_generada, nombre_archivo


@app.route("/prestar", methods=["POST"])
@app.route("/prestamos/nuevo", methods=["POST"])
@permiso_requerido("prestamos", "modificar")
@login_required
def prestar_equipo():
    equipo_id_raw = request.form.get("equipo_id", "").strip()
    trabajador_id_raw = request.form.get("trabajador_id", "").strip()
    observaciones = request.form.get("observaciones_entrega", request.form.get("observaciones", "")).strip()

    if not re.fullmatch(r"[0-9]+", equipo_id_raw) or not re.fullmatch(r"[0-9]+", trabajador_id_raw):
        flash("Debe seleccionar el bien y el trabajador antes de confirmar el préstamo.", "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))
    equipo_id = int(equipo_id_raw)
    trabajador_id = int(trabajador_id_raw)
    if equipo_id <= 0 or trabajador_id <= 0:
        flash("El bien o el trabajador seleccionado no es válido.", "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))

    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("BEGIN IMMEDIATE")

    eq = cursor.execute("SELECT * FROM equipos WHERE id = ?", (equipo_id,)).fetchone()
    tr = cursor.execute("SELECT * FROM trabajadores WHERE id = ?", (trabajador_id,)).fetchone()

    if not eq or not tr:
        conn.close()
        flash("No se pudo encontrar el bien o el trabajador seleccionado. Intente nuevamente.", "danger")
        return redirect(request.referrer or url_for("prestamos_hub"))

    try:
        acta_generada, _ = _ejecutar_prestamo_individual(cursor, eq, tr, observaciones)
    except ValueError as error:
        conn.rollback()
        conn.close()
        flash(str(error), "danger")
        return redirect(request.referrer or url_for("prestamos_hub"))

    conn.commit()
    conn.close()
    nombre_completo = f"{tr['nombres']} {tr['apellido_paterno']} {tr['apellido_materno']}".strip()
    if acta_generada:
        flash(f"Préstamo registrado para {nombre_completo}.", "success")
    else:
        flash(f"Préstamo registrado para {nombre_completo}, pero no se pudo generar el acta Word.", "warning")
    return redirect(request.referrer or url_for("prestamos_hub"))


@app.route("/prestamos/multiple", methods=["POST"])
@permiso_requerido("prestamos", "modificar")
@login_required
def prestar_equipos_multiples():
    """Registra préstamos múltiples de varios bienes seleccionados a un solo trabajador."""
    trabajador_id_raw = request.form.get("trabajador_id", "").strip()
    observaciones = request.form.get("observaciones_entrega", "").strip()
    raw_ids = request.form.getlist("equipo_ids")

    equipo_ids = []
    vistos = set()
    for val in raw_ids:
        v = str(val or "").strip()
        if re.fullmatch(r"[0-9]+", v) and int(v) > 0 and int(v) not in vistos:
            vistos.add(int(v))
            equipo_ids.append(int(v))

    if not equipo_ids:
        flash("Debe marcar al menos un bien disponible en el checklist.", "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))
    if not re.fullmatch(r"[0-9]+", trabajador_id_raw) or int(trabajador_id_raw) <= 0:
        flash("Debe seleccionar al trabajador custodio.", "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))

    trabajador_id = int(trabajador_id_raw)
    conn = get_db()
    cursor = conn.cursor()
    try:
        cursor.execute("BEGIN IMMEDIATE")
        tr = cursor.execute("SELECT * FROM trabajadores WHERE id = ? AND activo = 1", (trabajador_id,)).fetchone()
        if not tr:
            conn.rollback()
            flash("El trabajador seleccionado no existe o está inactivo.", "danger")
            return redirect(request.referrer or url_for("prestamos_hub"))

        actas_ok = 0
        for eq_id in equipo_ids:
            eq = cursor.execute("SELECT * FROM equipos WHERE id = ?", (eq_id,)).fetchone()
            if not eq:
                raise ValueError(f"El bien ID {eq_id} no existe.")
            acta_gen, _ = _ejecutar_prestamo_individual(cursor, eq, tr, observaciones)
            if acta_gen:
                actas_ok += 1

        conn.commit()
        nombre_completo = f"{tr['nombres']} {tr['apellido_paterno']} {tr['apellido_materno']}".strip()
        flash(
            f"Préstamo múltiple registrado: {len(equipo_ids)} bien(es) asignado(s) a {nombre_completo} "
            f"(actas Word generadas: {actas_ok}).",
            "success",
        )
    except ValueError as error:
        conn.rollback()
        flash(str(error), "danger")
    finally:
        conn.close()

    return redirect(request.referrer or url_for("prestamos_hub"))

@app.route("/devolver", methods=["GET", "POST"])
@app.route("/prestamos/devolver", methods=["GET", "POST"])
@permiso_requerido("prestamos", "modificar")
@login_required
def devolver_equipo():
    if request.method == "GET":
        return redirect(request.referrer or url_for("prestamos_hub"))

    prestamo_id = request.form.get("prestamo_id", "").strip()
    if not prestamo_id:
        equipo_id = request.form.get("equipo_id", "").strip()
        if re.fullmatch(r"[0-9]+", equipo_id) and int(equipo_id) > 0:
            conn = get_db()
            prestamo = conn.execute(
                "SELECT id FROM prestamos WHERE equipo_id = ? AND estado = 'ACTIVO'",
                (int(equipo_id),)
            ).fetchone()
            conn.close()
            prestamo_id = str(prestamo["id"]) if prestamo else ""

    if not re.fullmatch(r"[0-9]+", prestamo_id) or int(prestamo_id) <= 0:
        flash("No se encontró un préstamo activo para devolver.", "warning")
        return redirect(request.referrer or url_for("prestamos_hub"))
    prestamo_id = int(prestamo_id)

    obs_dev = request.form.get("observaciones_devolucion", "").strip()

    conn = get_db()
    cursor = conn.cursor()

    prestamo = cursor.execute("""
        SELECT p.equipo_id, e.categoria, e.descripcion, e.tipo_equipo, e.marca,
               e.modelo, e.serie_medidas, e.numero_serie, e.celular_institucional,
               e.sede, t.dni, t.nombres, t.apellido_paterno, t.apellido_materno, t.cargo
        FROM prestamos p
        JOIN equipos e ON e.id = p.equipo_id
        JOIN trabajadores t ON t.id = p.trabajador_id
        WHERE p.id = ? AND p.estado = 'ACTIVO'
    """, (prestamo_id,)).fetchone()
    if prestamo:
        archivo_devolucion = None
        ruta_salida = None
        if prestamo["categoria"] == "MOVILES":
            motivos = {
                "contrato": "Término de Contrato",
                "reasignacion": "Reasignación / Traslado",
                "renovacion": "Renovación de Equipo",
                "cese": "Cese / Renuncia",
                "otro": "Otro",
            }
            motivo_seleccionado = request.form.get("motivo_devolucion", "").strip()
            if motivo_seleccionado not in motivos:
                conn.close()
                flash("Seleccione el motivo de la devolución del celular.", "warning")
                return redirect(request.referrer or url_for("prestamos_hub"))
            motivo_otro = request.form.get("motivo_otro", "").strip()
            if motivo_seleccionado == "otro" and not motivo_otro:
                conn.close()
                flash("Especifique el motivo de la devolución.", "warning")
                return redirect(request.referrer or url_for("prestamos_hub"))

            iccid = request.form.get("iccid", "").strip()
            if iccid and not re.fullmatch(r"\d{1,30}", iccid):
                conn.close()
                flash("El ICCID debe contener solo números.", "warning")
                return redirect(request.referrer or url_for("prestamos_hub"))

            accesorios = []
            for campo, etiqueta in (
                ("cargador", "Cargador con cable USB"),
                ("audifonos", "Audífonos / Handsfree"),
                ("otros", "Funda / Protecciones / OTROS"),
            ):
                presencia = request.form.get(f"accesorio_{campo}", "").strip().upper()
                estado = request.form.get(f"estado_{campo}", "").strip().upper()
                if presencia not in ("SI", "NO"):
                    conn.close()
                    flash(f"Indique si se recibió el accesorio: {etiqueta}.", "warning")
                    return redirect(request.referrer or url_for("prestamos_hub"))
                if presencia == "SI" and estado not in ("BUENO", "REGULAR", "MALO"):
                    conn.close()
                    flash(f"Indique el estado del accesorio: {etiqueta}.", "warning")
                    return redirect(request.referrer or url_for("prestamos_hub"))
                if campo == "otros" and presencia == "SI" and not request.form.get("accesorio_otros_detalle", "").strip():
                    conn.close()
                    flash("Especifique los otros accesorios recibidos.", "warning")
                    return redirect(request.referrer or url_for("prestamos_hub"))

                opciones_estado = ("BUENO", "REGULAR", "MALO")
                marcas_estado = " ".join(
                    f"{nombre.title()} [ {'X' if presencia == 'SI' and estado == nombre else ' '} ]"
                    for nombre in opciones_estado
                )
                marca_si = "X" if presencia == "SI" else " "
                marca_no = "X" if presencia == "NO" else " "
                detalle = request.form.get("accesorio_otros_detalle", "").strip() if campo == "otros" else ""
                accesorios.append(
                    f"{len(accesorios) + 1}) {etiqueta}:\n"
                    f"SI ( {marca_si} )   NO ( {marca_no} )\n"
                    f"Estado: {marcas_estado}"
                    + (f"\nEspecificar: {detalle}" if campo == "otros" else "")
                )

            estado_equipo = request.form.get("estado_devolucion", "").strip().upper()
            if estado_equipo not in ("OPERATIVO", "REGULAR", "INOPERATIVO"):
                conn.close()
                flash("Indique el estado del celular recibido.", "warning")
                return redirect(request.referrer or url_for("prestamos_hub"))

            recibe_nombre = request.form.get("recibe_nombre", "").strip()
            recibe_dni = request.form.get("recibe_dni", "").strip()
            coordinador_nombre = request.form.get("coordinador_nombre", "").strip()
            coordinador_dni = request.form.get("coordinador_dni", "").strip()
            if not recibe_nombre or not re.fullmatch(r"\d{8}", recibe_dni):
                conn.close()
                flash("Ingrese el nombre y DNI válido de quien recibe el equipo en UTI.", "warning")
                return redirect(request.referrer or url_for("prestamos_hub"))
            if not coordinador_nombre or not re.fullmatch(r"\d{8}", coordinador_dni):
                conn.close()
                flash("Ingrese el nombre y DNI válido de la jefatura o coordinación.", "warning")
                return redirect(request.referrer or url_for("prestamos_hub"))

            motivo_formateado = "   ".join(
                f"[{'X' if clave == motivo_seleccionado else ' '}] {etiqueta}"
                for clave, etiqueta in motivos.items()
            )
            if motivo_seleccionado == "otro":
                motivo_formateado += f": {motivo_otro}"

            nombre_completo = " ".join((
                prestamo["nombres"],
                prestamo["apellido_paterno"],
                prestamo["apellido_materno"],
            )).strip()
            codigo_equipo = secure_filename(
                f"Devolucion_{prestamo['equipo_id']}_{prestamo['dni']}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
            )
            ruta_salida = os.path.join(ACTAS_FOLDER, codigo_equipo)
            datos_devolucion = {
                "{{NOMBRES_COMPLETOS}}": nombre_completo,
                "{{CARGO}}": prestamo["cargo"] or "",
                "{{DNI}}": prestamo["dni"] or "",
                "{{UNIDAD_AREA}}": request.form.get("unidad_area", "").strip() or prestamo["sede"] or "UT APURIMAC",
                "{{FECHA}}": datetime.now().strftime("%d / %m / %Y"),
                "{{MOTIVO}}": motivo_formateado,
                "{{ITEM}}": "1",
                "{{DESCRIPCION}}": prestamo["descripcion"] or prestamo["tipo_equipo"] or "EQUIPO MÓVIL",
                "{{NUMERO_LINEA}}": prestamo["celular_institucional"] or "",
                "{{ICCID}}": iccid,
                "{{IMEI}}": prestamo["serie_medidas"] or prestamo["numero_serie"] or "",
                "{{MARCA}}": prestamo["marca"] or "",
                "{{MODELO}}": prestamo["modelo"] or "",
                "{{ESTADO}}": estado_equipo,
                "{{ACCESORIO_CARGADOR}}": accesorios[0],
                "{{ACCESORIO_AUDIFONOS}}": accesorios[1],
                "{{ACCESORIO_OTROS}}": accesorios[2],
                "{{OBSERVACIONES_RECEPCION}}": obs_dev or "Sin observaciones.",
                "{{FIRMA_DEVUELVE}}": (
                    "ENTREGA / DEVUELVE CONFORME\n____________________________________\n"
                    f"Nombres y apellidos: {nombre_completo}\nDNI N°: {prestamo['dni'] or ''}"
                ),
                "{{FIRMA_RECIBE}}": (
                    "RECIBÍ CONFORME (UTI)\n____________________________________\n"
                    f"Nombres y apellidos:\n{recibe_nombre}\nDNI N°: {recibe_dni}"
                ),
                "{{FIRMA_COORDINADOR}}": (
                    "RECEPCIÓN JEFA/E O COORDINADOR/RA\n____________________________________\n"
                    f"Nombres y apellidos:\n{coordinador_nombre}\nDNI N°: {coordinador_dni}"
                ),
            }
            ruta_plantilla = os.path.join(PLANTILLAS_FOLDER, "formato_devolucion_movil.docx")
            try:
                rellenar_plantilla_docx(ruta_plantilla, datos_devolucion, ruta_salida)
            except (OSError, ValueError, KeyError):
                conn.close()
                app.logger.exception("No se pudo generar el formato de devolución del equipo móvil.")
                flash("No se generó el formato Word y no se registró la devolución. Revise la plantilla o inténtelo nuevamente.", "danger")
                return redirect(request.referrer or url_for("prestamos_hub"))
            archivo_devolucion = codigo_equipo

        cursor.execute("""
            UPDATE prestamos 
            SET fecha_devolucion = CURRENT_TIMESTAMP, estado = 'DEVUELTO', observaciones_devolucion = ?
            WHERE id = ?
        """, (obs_dev, prestamo_id))

        cursor.execute("UPDATE equipos SET estado = 'EN ALMACEN' WHERE id = ?", (prestamo["equipo_id"],))
        conn.commit()
    else:
        flash("El préstamo seleccionado no existe o ya fue devuelto.", "warning")
        conn.close()
        return redirect(request.referrer or url_for("prestamos_hub"))

    conn.close()
    if prestamo["categoria"] == "MOVILES":
        flash("Devolución registrada. Descargue el formato de recepción generado.", "success")
        return redirect(url_for(
            "ver_submodulo",
            categoria="moviles",
            acta_devolucion=archivo_devolucion,
        ))

    flash("Equipo retornado exitosamente a EN ALMACÉN.", "success")
    return redirect(request.referrer or url_for("prestamos_hub"))

@app.route("/descargar-acta/<nombre_archivo>")
@app.route("/actas/descargar/<nombre_archivo>")
@login_required
def descargar_acta(nombre_archivo):
    nombre_archivo = os.path.basename(nombre_archivo)
    ruta = os.path.join(ACTAS_FOLDER, nombre_archivo)
    if os.path.exists(ruta):
        return send_file(ruta, as_attachment=True)
    flash("El archivo no se encuentra en el servidor.", "warning")
    return redirect(request.referrer or url_for("prestamos_hub"))

# ================= PERSONAL / TRABAJADORES =================
@app.route("/trabajadores")
@permiso_requerido("personal", "ver")
@login_required
def ver_trabajadores():
    conn = get_db()
    ensure_access_matrix_schema(conn)
    conn.commit()
    cursor = conn.cursor()

    trabajadores = cursor.execute("""
        SELECT * FROM trabajadores 
        WHERE activo = 1
        ORDER BY apellido_paterno ASC, apellido_materno ASC, nombres ASC
    """).fetchall()
    trabajadores_antiguos = cursor.execute("""
        SELECT * FROM trabajadores
        WHERE activo = 0
        ORDER BY apellido_paterno ASC, apellido_materno ASC, nombres ASC
    """).fetchall()
    contratos = cursor.execute("""
        SELECT id, trabajador_id, tipo_documento, nombre_archivo
        FROM contratos_trabajadores
        ORDER BY creado_el DESC, id DESC
    """).fetchall()
    contratos_por_trabajador = {}
    for contrato in contratos:
        contratos_por_trabajador.setdefault(contrato["trabajador_id"], {})[contrato["tipo_documento"]] = contrato
    bienes_asignados = cursor.execute("""
         SELECT p.trabajador_id, e.codigo_margesi, e.categoria, e.descripcion,
             e.marca, e.modelo, e.numero_serie, e.celular_institucional
        FROM prestamos p
        JOIN equipos e ON e.id = p.equipo_id
        WHERE p.estado = 'ACTIVO'
        ORDER BY e.categoria, e.codigo_margesi
    """).fetchall()
    bienes_activos_por_trabajador = {}
    for bien in bienes_asignados:
        bienes_activos_por_trabajador.setdefault(bien["trabajador_id"], []).append(dict(bien))
    perfiles_cargo_nuevo = _obtener_perfiles_cargo_validados(cursor)
    conn.close()
    return render_template("trabajadores.html", trabajadores=trabajadores,
                           trabajadores_antiguos=trabajadores_antiguos,
                           contratos_por_trabajador=contratos_por_trabajador,
                           bienes_activos_por_trabajador=bienes_activos_por_trabajador,
                           perfiles_cargo_nuevo=perfiles_cargo_nuevo)

@app.route("/trabajadores/nuevo", methods=["POST"])
@permiso_requerido("personal", "modificar")
@login_required
def registrar_trabajador():
    try:
        dni = validar_dni(request.form.get("dni"))
        correo_personal = validar_correo(
            request.form.get("correo_personal"), "El correo personal"
        )
        correo_institucional = validar_correo(
            request.form.get("correo_institucional"), "El correo institucional"
        )
        telefono = validar_numero_contacto(request.form.get("telefono"), "El teléfono")
        celular_institucional = validar_numero_contacto(
            request.form.get("celular_institucional"), "El celular institucional"
        )
        fecha_nacimiento = validar_fecha_formulario(
            request.form.get("fecha_nacimiento"), "la fecha de nacimiento"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(request.referrer or url_for("ver_trabajadores"))

    nombres = request.form["nombres"].strip()
    apellido_paterno = request.form["apellido_paterno"].strip()
    apellido_materno = request.form["apellido_materno"].strip()
    perfil_cargo_raw = request.form.get("perfil_cargo_id", "").strip()
    perfil_cargo_id = None
    perfil_cargo_aviso = None
    tipo_contrato = request.form.get("tipo_contrato", "").strip()
    if not all((nombres, apellido_paterno, apellido_materno)):
        flash("Nombres y ambos apellidos son obligatorios.", "warning")
        return redirect(request.referrer or url_for("ver_trabajadores"))
    if any(len(valor) > maximo for valor, maximo in (
        (nombres, 120), (apellido_paterno, 100), (apellido_materno, 100),
        (request.form.get("cargo", "").strip(), 150),
        (request.form.get("correo_personal", "").strip(), 254),
        (request.form.get("correo_institucional", "").strip(), 254),
    )):
        flash("Uno o más campos de texto superan la longitud permitida.", "warning")
        return redirect(request.referrer or url_for("ver_trabajadores"))
    if len(tipo_contrato) > 100:
        flash("El contrato o régimen laboral no puede superar los 100 caracteres.", "warning")
        return redirect(request.referrer or url_for("ver_trabajadores"))
    if perfil_cargo_raw:
        try:
            perfil_cargo_id = validar_id_formulario(perfil_cargo_raw, "perfil de cargo")
        except ValueError:
            perfil_cargo_aviso = (
                "El perfil de accesos seleccionado no es válido; el trabajador se guardará sin aplicarlo."
            )

    conn = get_db()
    ensure_access_matrix_schema(conn)
    conn.commit()
    cursor = conn.cursor()
    cursor.execute("BEGIN IMMEDIATE")
    try:
        perfil = None
        cargo = ""
        if perfil_cargo_id is not None:
            perfil = cursor.execute("""
                SELECT id, cargo, funciones, autorizador, reportes_requeridos, accion_acceso
                FROM perfiles_cargo_ut
                WHERE id = ? AND activo = 1 AND validado = 1
                  AND TRIM(funciones) != '' AND TRIM(autorizador) != ''
            """, (perfil_cargo_id,)).fetchone()
            if not perfil:
                perfil_cargo_aviso = (
                    "El perfil de accesos ya no está disponible; el trabajador se guardará sin aplicarlo."
                )
            elif not _obtener_niveles_perfil_cargo_ut(cursor, perfil["id"]):
                perfil = None
                perfil_cargo_aviso = (
                    "El perfil no tiene sistemas asignados; el trabajador se guardará sin aplicarlo."
                )
            else:
                cargo = perfil["cargo"]

        existente = cursor.execute(
            "SELECT id, cargo FROM trabajadores WHERE dni = ?", (dni,)
        ).fetchone()
        if not perfil and existente:
            cargo = existente["cargo"] or ""
        trabajador_con_celular = buscar_trabajador_con_celular(
            cursor,
            celular_institucional,
            existente["id"] if existente else None,
        )
        if trabajador_con_celular:
            nombre = " ".join((
                trabajador_con_celular["nombres"],
                trabajador_con_celular["apellido_paterno"],
                trabajador_con_celular["apellido_materno"],
            )).strip()
            flash(
                f"El celular {celular_institucional} ya está registrado para {nombre} "
                f"(DNI {trabajador_con_celular['dni']}).",
                "danger",
            )
            return redirect(request.referrer or url_for("ver_trabajadores"))

        celular_normalizado = normalizar_numero_celular(celular_institucional)
        datos = (nombres, apellido_paterno, apellido_materno, cargo, correo_personal,
                 correo_institucional, tipo_contrato, telefono, celular_institucional,
                 fecha_nacimiento, celular_normalizado)
        if existente:
            cursor.execute("""
                UPDATE trabajadores
                SET nombres = ?, apellido_paterno = ?, apellido_materno = ?, cargo = ?,
                    correo_personal = ?, correo_institucional = ?, tipo_contrato = ?, telefono = ?,
                    celular_institucional = ?, fecha_nacimiento = ?, activo = 1,
                    celular_institucional_normalizado = ?
                WHERE id = ?
            """, datos + (existente["id"],))
            trabajador_id = existente["id"]
        else:
            cursor.execute("""
                INSERT INTO trabajadores (dni, nombres, apellido_paterno, apellido_materno, cargo,
                                          correo_personal, correo_institucional, tipo_contrato, telefono,
                                          celular_institucional, fecha_nacimiento, activo,
                                          celular_institucional_normalizado)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?)
            """, (dni,) + datos)
            trabajador_id = cursor.lastrowid

        if perfil:
            _registrar_snapshot_accesos_trabajador_ut(
                cursor, trabajador_id, perfil, session.get("usuario_id")
            )
        conn.commit()
        mensaje = f"Trabajador {nombres} {apellido_paterno} registrado o reactivado."
        if perfil:
            mensaje += (
                f" Se cargó la matriz del cargo «{cargo}» y quedó pendiente de validación."
            )
        flash(mensaje, "success")
        if perfil_cargo_aviso:
            flash(perfil_cargo_aviso, "warning")
    except Exception:
        conn.rollback()
        app.logger.exception("No se pudo registrar al trabajador y guardar su solicitud de accesos.")
        flash(f"No se pudo guardar al trabajador. Verifique si el DNI {dni} ya está registrado.", "danger")
    finally:
        conn.close()

    return redirect(request.referrer or url_for("ver_trabajadores"))

@app.route("/trabajadores/<int:trabajador_id>/ficha-accesos")
@permiso_requerido("personal", "ver")
@login_required
def ficha_accesos_trabajador(trabajador_id):
    conn = get_db()
    ensure_access_matrix_schema(conn)
    conn.commit()
    cursor = conn.cursor()
    trabajador = cursor.execute("""
        SELECT id, dni, nombres, apellido_paterno, apellido_materno, cargo,
               tipo_contrato, activo
        FROM trabajadores
        WHERE id = ?
    """, (trabajador_id,)).fetchone()
    if not trabajador:
        conn.close()
        flash("No se encontró al trabajador solicitado.", "warning")
        return redirect(url_for("ver_trabajadores"))

    solicitud = cursor.execute("""
        SELECT s.*
        FROM solicitudes_acceso_trabajador_ut s
        WHERE s.trabajador_id = ?
        ORDER BY s.id DESC
        LIMIT 1
    """, (trabajador_id,)).fetchone()
    asignaciones = []
    estado = "PERFIL DEL CARGO PENDIENTE DE VALIDACIÓN"
    responsable = ""
    funciones = ""
    if solicitud:
        asignaciones = [
            dict(row) for row in cursor.execute("""
                SELECT m.id, m.nombre, m.tipo, m.padre_id, a.nivel_acceso
                FROM modulos_solicitud_acceso_trabajador_ut a
                JOIN sistemas_modulos_ut m ON m.id = a.sistema_modulo_id
                WHERE a.solicitud_id = ?
                ORDER BY m.nombre COLLATE NOCASE
            """, (solicitud["id"],)).fetchall()
        ]
        estado = solicitud["estado"]
        responsable = solicitud["autorizador"]
        funciones = solicitud["funciones"]
    else:
        perfil = cursor.execute("""
            SELECT id, funciones, autorizador, validado
            FROM perfiles_cargo_ut
            WHERE LOWER(TRIM(cargo)) = LOWER(TRIM(?)) AND activo = 1
            LIMIT 1
        """, (trabajador["cargo"] or "",)).fetchone()
        if perfil and perfil["validado"]:
            niveles = {
                row["id"]: "CUENTA"
                for row in cursor.execute("""
                    SELECT id FROM sistemas_modulos_ut
                    WHERE activo = 1 AND obligatorio_todos = 1
                """).fetchall()
            }
            niveles.update({
                row["sistema_modulo_id"]: row["nivel_acceso"]
                for row in cursor.execute("""
                    SELECT a.sistema_modulo_id, a.nivel_acceso
                    FROM accesos_perfil_cargo_ut a
                    JOIN sistemas_modulos_ut m
                      ON m.id = a.sistema_modulo_id AND m.activo = 1
                    WHERE a.perfil_id = ?
                """, (perfil["id"],)).fetchall()
            })
            asignaciones = [
                dict(row, nivel_acceso=niveles[row["id"]])
                for row in cursor.execute("""
                    SELECT id, nombre, tipo, padre_id
                    FROM sistemas_modulos_ut
                    WHERE activo = 1
                """).fetchall()
                if row["id"] in niveles
            ]
            estado = "PROPUESTA SEGÚN MATRIZ DEL CARGO"
            responsable = perfil["autorizador"]
            funciones = perfil["funciones"]
        else:
            asignaciones = [
                dict(row, nivel_acceso="CUENTA")
                for row in cursor.execute("""
                    SELECT id, nombre, tipo, padre_id
                    FROM sistemas_modulos_ut
                    WHERE activo = 1 AND obligatorio_todos = 1
                """).fetchall()
            ]
    modulos = {
        row["id"]: dict(row)
        for row in cursor.execute("""
            SELECT id, nombre, padre_id
            FROM sistemas_modulos_ut
        """).fetchall()
    }
    conn.close()

    for asignacion in asignaciones:
        partes = [asignacion["nombre"]]
        padre_id = asignacion["padre_id"]
        visitados = {asignacion["id"]}
        while padre_id in modulos and padre_id not in visitados:
            padre = modulos[padre_id]
            partes.append(padre["nombre"])
            visitados.add(padre_id)
            padre_id = padre["padre_id"]
        asignacion["ruta"] = " / ".join(reversed(partes))
        asignacion["nivel_nombre"] = _etiqueta_nivel_acceso_ut(
            asignacion["nivel_acceso"]
        )
    asignaciones.sort(key=lambda item: item["ruta"].casefold())

    buffer = BytesIO()
    documento = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=42,
        leftMargin=42,
        topMargin=42,
        bottomMargin=42,
        title=f"Ficha de accesos - {trabajador['nombres']} {trabajador['apellido_paterno']}",
    )
    estilos = getSampleStyleSheet()
    estilo_celda = ParagraphStyle(
        "CeldaFichaAccesos",
        parent=estilos["BodyText"],
        fontSize=8,
        leading=10,
    )
    nombre_completo = " ".join(
        valor for valor in (
            trabajador["nombres"],
            trabajador["apellido_paterno"],
            trabajador["apellido_materno"],
        ) if valor
    )
    elementos = [
        Paragraph("FICHA DE SISTEMAS Y PERMISOS ASIGNADOS", estilos["Title"]),
        Spacer(1, 12),
        Paragraph(f"<b>Trabajador:</b> {escape_xml(nombre_completo)}", estilos["BodyText"]),
        Paragraph(f"<b>DNI:</b> {escape_xml(trabajador['dni'] or '-')}", estilos["BodyText"]),
        Paragraph(f"<b>Cargo:</b> {escape_xml(trabajador['cargo'] or 'Sin cargo registrado')}", estilos["BodyText"]),
        Paragraph(f"<b>Contrato / régimen:</b> {escape_xml(trabajador['tipo_contrato'] or '-')}", estilos["BodyText"]),
        Paragraph(f"<b>Estado de la matriz:</b> {escape_xml(estado)}", estilos["BodyText"]),
        Paragraph(f"<b>Responsable que valida:</b> {escape_xml(responsable or '-')}", estilos["BodyText"]),
        Paragraph(f"<b>Funciones del perfil:</b> {escape_xml(funciones or '-')}", estilos["BodyText"]),
        Spacer(1, 12),
    ]
    datos_tabla = [[
        Paragraph("<b>Sistema / módulo / aplicativo</b>", estilo_celda),
        Paragraph("<b>Nivel de acceso</b>", estilo_celda),
    ]]
    for asignacion in asignaciones:
        datos_tabla.append([
            Paragraph(escape_xml(asignacion["ruta"]), estilo_celda),
            Paragraph(escape_xml(asignacion["nivel_nombre"]), estilo_celda),
        ])
    if not asignaciones:
        datos_tabla.append([
            Paragraph("No hay sistemas registrados para este trabajador.", estilo_celda),
            "",
        ])
    tabla = Table(datos_tabla, colWidths=[365, 130], repeatRows=1)
    tabla.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#17365D")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#B7C9D6")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#EFF4F8")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    elementos.extend([
        tabla,
        Spacer(1, 14),
        Paragraph(
            "Esta ficha documenta los accesos requeridos; no crea cuentas ni concede permisos "
            "en los sistemas externos. La habilitación debe realizarse luego de la validación "
            "correspondiente.",
            estilos["Italic"],
        ),
    ])
    documento.build(elementos)
    buffer.seek(0)
    nombre_archivo = f"Ficha_Accesos_{trabajador_id}.pdf"
    return send_file(
        buffer,
        as_attachment=True,
        download_name=nombre_archivo,
        mimetype="application/pdf",
    )

@app.route("/trabajadores/editar", methods=["POST"])
@permiso_requerido("personal", "modificar")
@login_required
def editar_trabajador():
    try:
        trabajador_id = validar_id_formulario(
            request.form.get("trabajador_id"), "trabajador"
        )
    except ValueError:
        flash("El identificador del trabajador no es válido.", "warning")
        return redirect(url_for("ver_trabajadores"))
    try:
        dni = validar_dni(request.form.get("dni"))
        correo_personal = validar_correo(
            request.form.get("correo_personal"), "El correo personal"
        )
        correo_institucional = validar_correo(
            request.form.get("correo_institucional"), "El correo institucional"
        )
        telefono = validar_numero_contacto(request.form.get("telefono"), "El teléfono")
        celular_institucional = validar_numero_contacto(
            request.form.get("celular_institucional"), "El celular institucional"
        )
        fecha_nacimiento = validar_fecha_formulario(
            request.form.get("fecha_nacimiento"), "la fecha de nacimiento"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_trabajadores"))

    nombres = request.form["nombres"].strip()
    apellido_paterno = request.form["apellido_paterno"].strip()
    apellido_materno = request.form["apellido_materno"].strip()
    cargo = request.form.get("cargo", "").strip()
    tipo_contrato = request.form.get("tipo_contrato", "").strip()
    if not all((nombres, apellido_paterno, apellido_materno)):
        flash("Nombres y ambos apellidos son obligatorios.", "warning")
        return redirect(url_for("ver_trabajadores"))
    if any(len(valor) > maximo for valor, maximo in (
        (nombres, 120), (apellido_paterno, 100), (apellido_materno, 100),
        (cargo, 150), (correo_personal, 254), (correo_institucional, 254),
    )):
        flash("Uno o más campos de texto superan la longitud permitida.", "warning")
        return redirect(url_for("ver_trabajadores"))
    if len(tipo_contrato) > 100:
        flash("El contrato o régimen laboral no puede superar los 100 caracteres.", "warning")
        return redirect(url_for("ver_trabajadores"))

    conn = get_db()
    ensure_access_matrix_schema(conn)
    conn.commit()
    cursor = conn.cursor()
    cursor.execute("BEGIN IMMEDIATE")
    trabajador_actual = cursor.execute(
        "SELECT cargo FROM trabajadores WHERE id = ?",
        (trabajador_id,),
    ).fetchone()
    if not trabajador_actual:
        conn.rollback()
        conn.close()
        flash("No se encontró al trabajador que desea editar.", "warning")
        return redirect(url_for("ver_trabajadores"))

    perfil_nuevo_cargo = None
    cargo_actual = (trabajador_actual["cargo"] or "").strip()
    if cargo.casefold() != cargo_actual.casefold():
        perfil_nuevo_cargo = cursor.execute("""
            SELECT id, cargo, funciones, autorizador, reportes_requeridos, accion_acceso
            FROM perfiles_cargo_ut
            WHERE LOWER(TRIM(cargo)) = LOWER(TRIM(?))
              AND activo = 1 AND validado = 1
              AND TRIM(funciones) != '' AND TRIM(autorizador) != ''
            LIMIT 1
        """, (cargo,)).fetchone()
        if perfil_nuevo_cargo and not _obtener_niveles_perfil_cargo_ut(
            cursor, perfil_nuevo_cargo["id"]
        ):
            perfil_nuevo_cargo = None

    trabajador_con_celular = buscar_trabajador_con_celular(
        cursor, celular_institucional, trabajador_id
    )
    if trabajador_con_celular:
        nombre = " ".join((
            trabajador_con_celular["nombres"],
            trabajador_con_celular["apellido_paterno"],
            trabajador_con_celular["apellido_materno"],
        )).strip()
        conn.close()
        flash(
            f"El celular {celular_institucional} ya está registrado para {nombre} "
            f"(DNI {trabajador_con_celular['dni']}).",
            "danger",
        )
        return redirect(url_for("ver_trabajadores"))

    try:
        cursor.execute("""
            UPDATE trabajadores 
            SET dni = ?, nombres = ?, apellido_paterno = ?, apellido_materno = ?, cargo = ?,
                                correo_personal = ?, correo_institucional = ?, tipo_contrato = ?, telefono = ?,
                                celular_institucional = ?, fecha_nacimiento = ?,
                                celular_institucional_normalizado = ?
            WHERE id = ?
                """, (dni, nombres, apellido_paterno, apellido_materno, cargo, correo_personal,
                            correo_institucional, tipo_contrato, telefono, celular_institucional,
                            fecha_nacimiento, normalizar_numero_celular(celular_institucional),
                            trabajador_id))
        if perfil_nuevo_cargo:
            _registrar_snapshot_accesos_trabajador_ut(
                cursor,
                trabajador_id,
                perfil_nuevo_cargo,
                session.get("usuario_id"),
            )
        conn.commit()
        flash(
            f"Datos de {nombres} {apellido_paterno} actualizados correctamente."
            + (
                f" Se cargó la matriz validada del cargo «{perfil_nuevo_cargo['cargo']}»."
                if perfil_nuevo_cargo else ""
            ),
            "success",
        )
        if cargo.casefold() != cargo_actual.casefold() and not perfil_nuevo_cargo:
            flash(
                "El cargo se actualizó sin modificar los accesos del trabajador.",
                "warning",
            )
    except Exception:
        conn.rollback()
        app.logger.exception("No se pudieron guardar los datos o actualizar los accesos del trabajador.")
        flash(f"Error al actualizar: Verifique que el DNI no esté duplicado.", "danger")
    finally:
        conn.close()

    return redirect(url_for("ver_trabajadores"))

@app.route("/trabajadores/eliminar/<int:trabajador_id>", methods=["POST"])
@permiso_requerido("personal", "eliminar")
@login_required
def eliminar_trabajador(trabajador_id):
    conn = get_db()
    cursor = conn.cursor()

    prestamos_activos = cursor.execute("""
         SELECT e.codigo_margesi, e.categoria, e.descripcion, e.marca, e.modelo,
             e.numero_serie, e.celular_institucional
        FROM prestamos p
        JOIN equipos e ON e.id = p.equipo_id
        WHERE p.trabajador_id = ? AND p.estado = 'ACTIVO'
        ORDER BY e.categoria, e.codigo_margesi
    """, (trabajador_id,)).fetchall()

    if prestamos_activos:
        bienes_pendientes = []
        nombres_categoria = {
            "MOVILES": "Celulares y equipos móviles",
            "TOKENS": "Tokens y firmas digitales",
            "INFORMATICOS": "Equipos informáticos",
            "MOBILIARIO": "Mobiliario institucional",
        }
        for bien in prestamos_activos:
            detalle = " - ".join(str(valor) for valor in (
                nombres_categoria.get(bien["categoria"], bien["categoria"]),
                bien["codigo_margesi"], bien["descripcion"], bien["marca"],
                bien["modelo"], bien["numero_serie"],
                f"Línea: {bien['celular_institucional']}" if bien["celular_institucional"] else None
            ) if valor)
            bienes_pendientes.append(detalle or "Bien institucional sin descripción")
        flash("No se puede desactivar al trabajador. Registre la devolución de estos bienes: " + "; ".join(bienes_pendientes), "warning")
    else:
        cursor.execute("UPDATE trabajadores SET activo = 0 WHERE id = ?", (trabajador_id,))
        conn.commit()
        flash("Trabajador trasladado a Trabajadores Antiguos.", "success")

    conn.close()
    return redirect(url_for("ver_trabajadores"))

@app.route("/trabajadores/cambiar-estado/<int:trabajador_id>", methods=["POST"])
@permiso_requerido("personal", "eliminar")
@login_required
def cambiar_estado_trabajador(trabajador_id):
    conn = get_db()
    trabajador = conn.execute(
        """
        SELECT activo, celular_institucional_normalizado
        FROM trabajadores
        WHERE id = ?
        """,
        (trabajador_id,),
    ).fetchone()
    if trabajador:
        nuevo_estado = 0 if trabajador["activo"] else 1
        if nuevo_estado == 1 and trabajador["celular_institucional_normalizado"]:
            conflicto = conn.execute(
                """
                SELECT nombres, apellido_paterno, apellido_materno
                FROM trabajadores
                WHERE activo = 1
                  AND id != ?
                  AND celular_institucional_normalizado = ?
                LIMIT 1
                """,
                (trabajador_id, trabajador["celular_institucional_normalizado"]),
            ).fetchone()
            if conflicto:
                nombre = " ".join(
                    conflicto[campo] or ""
                    for campo in ("nombres", "apellido_paterno", "apellido_materno")
                ).strip()
                conn.close()
                flash(
                    f"No se puede reactivar al trabajador: el celular institucional ya está asignado a {nombre}.",
                    "warning",
                )
                return redirect(url_for("ver_trabajadores"))
        conn.execute("UPDATE trabajadores SET activo = ? WHERE id = ?", (nuevo_estado, trabajador_id))
        conn.commit()
        flash("Trabajador activado correctamente." if nuevo_estado else "Trabajador trasladado a Trabajadores Antiguos.", "success")
    conn.close()
    return redirect(url_for("ver_trabajadores"))

@app.route("/trabajadores/<int:trabajador_id>/contrato", methods=["POST"])
@login_required
def subir_contrato_trabajador(trabajador_id):
    tipo_documento = request.form.get("tipo_documento", "").strip().upper()
    archivo = request.files.get("archivo_contrato")
    if tipo_documento not in ("OS", "CAS") or not archivo or not archivo.filename:
        flash("Seleccione un archivo válido y el tipo OS o CAS.", "danger")
        return redirect(url_for("ver_trabajadores"))

    ruta_archivo, nombre_original = guardar_archivo_subido(
        archivo, CONTRATOS_FOLDER, {".pdf", ".doc", ".docx"}
    )
    ruta_relativa = os.path.relpath(ruta_archivo, UPLOAD_FOLDER)
    conn = get_db()
    conn.execute("DELETE FROM contratos_trabajadores WHERE trabajador_id = ? AND tipo_documento = ?", (trabajador_id, tipo_documento))
    conn.execute("INSERT INTO contratos_trabajadores (trabajador_id, tipo_documento, nombre_archivo, ruta_archivo) VALUES (?, ?, ?, ?)",
                 (trabajador_id, tipo_documento, nombre_original, ruta_relativa))
    conn.commit()
    conn.close()
    flash(f"Documento {tipo_documento} guardado correctamente.", "success")
    return redirect(url_for("ver_trabajadores"))

@app.route("/trabajadores/contrato/<int:contrato_id>")
@login_required
def descargar_contrato_trabajador(contrato_id):
    conn = get_db()
    contrato = conn.execute("SELECT nombre_archivo, ruta_archivo FROM contratos_trabajadores WHERE id = ?", (contrato_id,)).fetchone()
    conn.close()
    if not contrato:
        flash("El contrato no existe.", "warning")
        return redirect(url_for("ver_trabajadores"))
    ruta = os.path.join(UPLOAD_FOLDER, contrato["ruta_archivo"])
    if not os.path.isfile(ruta):
        flash("El archivo del contrato no se encuentra en el servidor.", "warning")
        return redirect(url_for("ver_trabajadores"))
    return send_file(ruta, as_attachment=True, download_name=contrato["nombre_archivo"])

@app.route("/trabajadores/exportar-excel")
@permiso_requerido("personal", "reportar")
@login_required
def exportar_trabajadores_excel():
    campos, etiquetas, filas = obtener_datos_exportacion_trabajadores()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Personal"
    ws.append(etiquetas)

    header_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="000000")
    thin_border = Border(
        left=Side(style='thin', color='000000'), right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'), bottom=Side(style='thin', color='000000')
    )
    for col_num in range(1, len(etiquetas) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws.row_dimensions.height = 28

    for r_idx, fila in enumerate(filas, start=2):
        ws.append([valor_exportacion_trabajador(fila, campo) for campo in campos])
        for col_num in range(1, len(etiquetas) + 1):
            celda = ws.cell(row=r_idx, column=col_num)
            celda.border = thin_border
            celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 34)

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    nombre_descarga = f"Lista_Trabajadores_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(buffer, as_attachment=True, download_name=nombre_descarga, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


TRABAJADORES_EXPORTABLES = {
    "dni": ("DNI", "dni"),
    "nombre": ("NOMBRES Y APELLIDOS", "nombre"),
    "cargo": ("CARGO", "cargo"),
    "tipo_contrato": ("TIPO DE CONTRATO", "tipo_contrato"),
    "telefono": ("TELÉFONO", "telefono"),
    "celular_institucional": ("CELULAR INSTITUCIONAL", "celular_institucional"),
    "correo_institucional": ("CORREO INSTITUCIONAL", "correo_institucional"),
    "correo_personal": ("CORREO PERSONAL", "correo_personal"),
    "fecha_nacimiento": ("FECHA DE NACIMIENTO", "fecha_nacimiento"),
}


def valor_exportacion_trabajador(fila, campo):
    if campo == "nombre":
        return " ".join(filter(None, [fila["nombres"], fila["apellido_paterno"], fila["apellido_materno"]]))
    if campo == "fecha_nacimiento":
        return formatear_solo_fecha(fila[campo])
    return str(fila[campo] or "")


def obtener_datos_exportacion_trabajadores():
    solicitados = request.args.getlist("campos")
    campos = [campo for campo in solicitados if campo in TRABAJADORES_EXPORTABLES]
    if not campos:
        campos = list(TRABAJADORES_EXPORTABLES)
    estado = request.args.get("estado", "activos")
    condicion = "" if estado == "todos" else " AND activo = ?"
    parametros = () if estado == "todos" else (1 if estado == "activos" else 0,)

    conn = get_db()
    cursor = conn.cursor()
    filas = cursor.execute("""
        SELECT nombres, apellido_paterno, apellido_materno, dni, cargo,
             correo_personal, correo_institucional, tipo_contrato, telefono,
             celular_institucional, fecha_nacimiento, activo
        FROM trabajadores
        WHERE 1 = 1""" + condicion + """
        ORDER BY apellido_paterno ASC, apellido_materno ASC, nombres ASC
    """, parametros).fetchall()
    conn.close()
    etiquetas = [TRABAJADORES_EXPORTABLES[campo][0] for campo in campos]
    return campos, etiquetas, filas


@app.route("/trabajadores/exportar-pdf")
@permiso_requerido("personal", "reportar")
@login_required
def exportar_trabajadores_pdf():
    campos, etiquetas, filas = obtener_datos_exportacion_trabajadores()
    orientacion = request.args.get("orientacion", "auto")
    if orientacion not in ("auto", "vertical", "horizontal"):
        orientacion = "auto"
    es_horizontal = orientacion == "horizontal" or (orientacion == "auto" and len(campos) > 5)
    pagina = landscape(A4) if es_horizontal else A4
    margen = 24
    buffer = BytesIO()
    documento = SimpleDocTemplate(buffer, pagesize=pagina, rightMargin=margen,
                                  leftMargin=margen, topMargin=28, bottomMargin=28,
                                  title="Reporte de Personal")
    estilos = getSampleStyleSheet()
    estilo_celda = estilos["Normal"].clone("celda_exportacion")
    estilo_celda.fontSize = 7.2 if es_horizontal else 6.8
    estilo_celda.leading = estilo_celda.fontSize + 1.5
    estilo_celda.alignment = 1
    datos = [[Paragraph(f"<b>{etiqueta}</b>", estilo_celda) for etiqueta in etiquetas]]
    for fila in filas:
        datos.append([Paragraph(escape_xml(valor_exportacion_trabajador(fila, campo)), estilo_celda) for campo in campos])
    ancho_util = pagina[0] - (margen * 2)
    pesos_columnas = {
        "nombre": 1.55,
        "cargo": 1.25,
        "correo_institucional": 2.25,
        "correo_personal": 2.25,
        "tipo_contrato": 1.35,
        "celular_institucional": 1.3,
        "fecha_nacimiento": 1.25,
        "dni": 0.9,
        "telefono": 1.1,
    }
    pesos = [pesos_columnas.get(campo, 1) for campo in campos]
    suma_pesos = sum(pesos)
    tabla = Table(datos, colWidths=[ancho_util * peso / suma_pesos for peso in pesos], repeatRows=1, hAlign="CENTER")
    tabla.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#075985")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#64748b")),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f1f5f9")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    documento.build([
        Paragraph("<b>PADRÓN DE PERSONAL</b>", estilos["Title"]),
        Spacer(1, 6),
        Paragraph(f"Reporte generado el {datetime.now().strftime('%d/%m/%Y %H:%M')} | Registros: {len(filas)}", estilos["Normal"]),
        Spacer(1, 12), tabla
    ])
    buffer.seek(0)
    nombre_descarga = f"Reporte_Personal_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
    return send_file(buffer, as_attachment=True, download_name=nombre_descarga, mimetype="application/pdf")

@app.route("/trabajadores/reporte-bienes", methods=["GET", "POST"])
@permiso_requerido("prestamos", "ver")
@login_required
def reporte_bienes_trabajador():
    """Genera reporte (PDF, Excel o JPG) de todos los bienes asignados a un trabajador."""
    CAMPOS_REPORTE = [
        ("categoria", "Categoría"),
        ("codigo_margesi", "Código Margesí"),
        ("descripcion", "Descripción / Bien"),
        ("marca", "Marca"),
        ("modelo", "Modelo"),
        ("serie", "Serie / IMEI"),
        ("celular_institucional", "Celular Institucional"),
        ("estado_conservacion", "Estado Físico"),
        ("sede", "Sede"),
        ("ubicacion_cad", "Ubicación CAD (Piso / Ambiente)"),
        ("fecha_prestamo", "Fecha de Entrega"),
        ("observaciones_entrega", "Observaciones"),
    ]
    mapa_campos = dict(CAMPOS_REPORTE)

    datos_req = request.form if request.method == "POST" else request.args
    trabajador_id_raw = str(datos_req.get("trabajador_id") or "").strip()
    fecha_entrega = str(datos_req.get("fecha_entrega") or "").strip()
    formato = str(datos_req.get("formato") or "pdf").strip().lower()
    if formato not in ("pdf", "excel", "jpg"):
        formato = "pdf"

    campos_sel = [c for c in datos_req.getlist("campos") if c in mapa_campos]
    if not campos_sel:
        campos_sel = [k for k, _ in CAMPOS_REPORTE]

    if not trabajador_id_raw.isdigit() or int(trabajador_id_raw) <= 0:
        flash("Debe seleccionar un trabajador válido para generar el reporte.", "warning")
        return redirect(request.referrer or url_for("trabajadores"))

    if fecha_entrega:
        try:
            fecha_validada = datetime.strptime(fecha_entrega, "%Y-%m-%d")
            if fecha_validada.strftime("%Y-%m-%d") != fecha_entrega:
                raise ValueError
        except ValueError:
            flash("Ingrese una fecha de entrega válida.", "warning")
            return redirect(request.referrer or url_for("trabajadores"))

    trabajador_id = int(trabajador_id_raw)
    conn = get_db()
    tr = conn.execute("SELECT * FROM trabajadores WHERE id = ?", (trabajador_id,)).fetchone()
    if not tr:
        conn.close()
        flash("El trabajador seleccionado no existe.", "danger")
        return redirect(request.referrer or url_for("trabajadores"))

    consulta_filas = """
        SELECT e.categoria,
               COALESCE(NULLIF(TRIM(e.codigo_margesi), ''), e.codigo_interno, '-') AS codigo_margesi,
               COALESCE(NULLIF(TRIM(e.descripcion), ''), e.tipo_equipo, '-') AS descripcion,
               COALESCE(NULLIF(TRIM(e.marca), ''), '-') AS marca,
               COALESCE(NULLIF(TRIM(e.modelo), ''), '-') AS modelo,
               COALESCE(NULLIF(TRIM(e.serie_medidas), ''), NULLIF(TRIM(e.numero_serie), ''), '-') AS serie,
               COALESCE(NULLIF(TRIM(e.celular_institucional), ''), '-') AS celular_institucional,
               COALESCE(NULLIF(TRIM(e.estado_conservacion), ''), 'BUENO') AS estado_conservacion,
               COALESCE(NULLIF(TRIM(e.sede), ''), 'ABANCAY') AS sede,
               CASE
                   WHEN u.en_plano = 1 THEN 'Piso ' || u.piso || COALESCE(' - ' || NULLIF(TRIM(u.ambiente), ''), '')
                   ELSE 'Sin ubicar en CAD'
               END AS ubicacion_cad,
               COALESCE(p.fecha_prestamo, '-') AS fecha_prestamo,
               COALESCE(NULLIF(TRIM(p.observaciones_entrega), ''), '-') AS observaciones_entrega
        FROM prestamos p
        JOIN equipos e ON e.id = p.equipo_id
        LEFT JOIN bienes_patrimoniales_ubicaciones u ON u.equipo_id = e.id
        WHERE p.trabajador_id = ? AND p.estado = 'ACTIVO'
    """
    parametros_filas = [trabajador_id]
    if fecha_entrega:
        consulta_filas += " AND date(p.fecha_prestamo) = date(?)"
        parametros_filas.append(fecha_entrega)
    consulta_filas += " ORDER BY e.categoria ASC, e.descripcion ASC"
    filas = conn.execute(consulta_filas, parametros_filas).fetchall()
    conn.close()

    nombre_trab = f"{tr['nombres']} {tr['apellido_paterno']} {tr['apellido_materno']}".strip()
    tipo_acta = normalizar_tipo_acta(datos_req) or "entrega"
    titulo = obtener_titulo_acta(tipo_acta)
    filtro_fecha = (
        f"  |  Fecha de entrega: {datetime.strptime(fecha_entrega, '%Y-%m-%d').strftime('%d/%m/%Y')}"
        if fecha_entrega else ""
    )
    subtitulo = (
        f"Trabajador: {nombre_trab.upper()}  |  DNI: {tr['dni']}  |  "
        f"Cargo: {tr['cargo'] or '-'}  |  Total bienes: {len(filas)}{filtro_fecha}"
    )
    prefijo_archivo = "Acta_Devolucion" if tipo_acta == "devolucion" else "Acta_Entrega"
    firmantes = parsear_firmantes(datos_req)
    firmantes[2] = {
        "nombre": nombre_trab,
        "dni": str(tr["dni"] or ""),
    }
    headers = ["N°"] + [mapa_campos[c] for c in campos_sel]
    rows_export = []
    for idx, f in enumerate(filas, start=1):
        rows_export.append([str(idx)] + [str(f[c] or "-") for c in campos_sel])

    if not rows_export:
        mensaje_vacio = (
            "Sin bienes asignados para la fecha seleccionada"
            if fecha_entrega else "Sin bienes asignados actualmente"
        )
        rows_export = [["-"] + [mensaje_vacio if i == 0 else "-" for i in range(len(campos_sel))]]

    if formato == "excel":
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Bienes Asignados"
        row_offset = agregar_encabezado_pae_excel(ws, len(headers))
        r_title = row_offset + 1
        r_sub = row_offset + 2
        r_head = row_offset + 3

        ws.merge_cells(start_row=r_title, start_column=1, end_row=r_title, end_column=len(headers))
        ws.cell(row=r_title, column=1, value=titulo)
        ws.cell(row=r_title, column=1).font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        ws.cell(row=r_title, column=1).fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        ws.cell(row=r_title, column=1).alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[r_title].height = 26

        ws.merge_cells(start_row=r_sub, start_column=1, end_row=r_sub, end_column=len(headers))
        ws.cell(row=r_sub, column=1, value=f"{subtitulo}  |  Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}")
        ws.cell(row=r_sub, column=1).font = Font(name="Calibri", size=10, italic=True, color="1F4E79")
        ws.cell(row=r_sub, column=1).alignment = Alignment(horizontal="center", vertical="center")

        for c_num, h_txt in enumerate(headers, start=1):
            cell = ws.cell(row=r_head, column=c_num, value=h_txt)
            cell.fill = PatternFill(start_color="244062", end_color="244062", fill_type="solid")
            cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        cur_row = r_head + 1
        for r in rows_export:
            for c_num, val in enumerate(r, start=1):
                ws.cell(row=cur_row, column=c_num, value=val)
            cur_row += 1

        agregar_firmas_excel(ws, cur_row, len(headers), firmantes, tipo_acta)

        for col in ws.columns:
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            max_len = max(len(str(cell.value or "")) for cell in col[r_head - 1:cur_row]) if cur_row >= r_head else 12
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 42)

        buf = BytesIO()
        wb.save(buf)
        buf.seek(0)
        return send_file(
            buf,
            as_attachment=True,
            download_name=f"{prefijo_archivo}_{tr['dni']}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    if formato == "pdf":
        buf = BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=22, rightMargin=22, topMargin=18, bottomMargin=20)
        styles = getSampleStyleSheet()
        t_style = ParagraphStyle("BT", parent=styles["Heading1"], fontSize=12, leading=15, textColor=colors.HexColor("#1F4E79"), spaceAfter=4)
        s_style = ParagraphStyle("BS", parent=styles["Normal"], fontSize=8.5, leading=11, textColor=colors.HexColor("#475569"), spaceAfter=10)
        h_style = ParagraphStyle("BH", parent=styles["Normal"], fontSize=7.5, leading=9.5, textColor=colors.white, fontName="Helvetica-Bold")
        c_style = ParagraphStyle("BC", parent=styles["Normal"], fontSize=7.5, leading=9.5)

        data = [[Paragraph(escape_xml(h), h_style) for h in headers]]
        for r in rows_export:
            data.append([Paragraph(escape_xml(val), c_style) for val in r])

        usable_w = landscape(A4)[0] - 44
        pesos = [0.45] + [1.1 for _ in campos_sel]
        total_p = sum(pesos)
        col_widths = [round((p / total_p) * usable_w, 1) for p in pesos]

        table = Table(data, colWidths=col_widths, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        story = []
        agregar_encabezado_pae_pdf(story, usable_w)
        story.extend([
            Paragraph(escape_xml(titulo), t_style),
            Paragraph(escape_xml(f"{subtitulo}  |  Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}"), s_style),
            table,
        ])
        agregar_firmas_pdf(story, firmantes, usable_w, tipo_acta)
        doc.build(story)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name=f"{prefijo_archivo}_{tr['dni']}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf", mimetype="application/pdf")

    # Formato JPG
    num_cols = len(headers)
    width = max(1400, min(2200, 185 * num_cols))
    banner_h = altura_encabezado_pae_jpg(width)
    header_h, table_head_h, row_h, footer_h = 92, 40, 36, 36
    height = banner_h + header_h + table_head_h + (len(rows_export) * row_h) + ALTURA_BLOQUE_FIRMAS_JPG + footer_h
    img = Image.new("RGB", (width, height), (248, 250, 252))
    draw = ImageDraw.Draw(img)
    pegar_encabezado_pae_jpg(img, width)
    font_title = _cargar_fuente_pil(22, bold=True)
    font_sub = _cargar_fuente_pil(14, bold=False)
    font_head = _cargar_fuente_pil(13, bold=True)
    font_cell = _cargar_fuente_pil(12, bold=False)

    draw.rectangle([(0, banner_h), (width, banner_h + header_h)], fill=(31, 78, 121))
    draw.text((24, banner_h + 14), titulo[:95], fill=(255, 255, 255), font=font_title)
    draw.text((24, banner_h + 52), f"{subtitulo}  |  Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}"[:140], fill=(219, 234, 254), font=font_sub)

    pesos = [0.45] + [1.1 for _ in campos_sel]
    total_p = sum(pesos)
    col_widths = [int((p / total_p) * (width - 24)) for p in pesos]

    y = banner_h + header_h
    draw.rectangle([(0, y), (width, y + table_head_h)], fill=(36, 64, 98))
    x = 12
    for h, cw in zip(headers, col_widths):
        max_chars = max(4, int((cw - 10) / 8))
        draw.text((x + 6, y + 11), h[:max_chars], fill=(255, 255, 255), font=font_head)
        x += cw

    y += table_head_h
    for r_idx, row in enumerate(rows_export, start=1):
        bg = (255, 255, 255) if r_idx % 2 == 1 else (241, 245, 249)
        draw.rectangle([(0, y), (width, y + row_h)], fill=bg)
        draw.line([(0, y + row_h - 1), (width, y + row_h - 1)], fill=(203, 213, 225), width=1)
        x = 12
        for val, cw in zip(row, col_widths):
            txt = str(val or "-").strip()
            max_chars = max(4, int((cw - 10) / 7))
            if len(txt) > max_chars:
                txt = txt[:max_chars - 1] + "…"
            draw.text((x + 6, y + 9), txt, fill=(30, 41, 59), font=font_cell)
            x += cw
        y += row_h

    dibujar_firmas_jpg(draw, width, y, firmantes, tipo_acta)
    draw.text((24, height - 26), "SISGEMOSI - Unidad Territorial Apurímac - PAE", fill=(100, 116, 139), font=font_sub)
    buf = BytesIO()
    img.save(buf, format="JPEG", quality=95)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"{prefijo_archivo}_{tr['dni']}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.jpg", mimetype="image/jpeg")


@app.route("/importar-excel", methods=["POST"])
@permiso_requerido("personal", "modificar")
@login_required
def subir_excel():
    archivo = request.files.get("archivo_excel")
    if archivo and archivo.filename.lower().endswith(".xlsx"):
        ruta, _ = guardar_archivo_subido(archivo, UPLOAD_FOLDER, {".xlsx"})
        resultado = importar_trabajadores_excel(ruta)
        if isinstance(resultado, dict):
            total = resultado.get("total", 0)
            nuevos = resultado.get("nuevos", 0)
            actualizados = resultado.get("actualizados", 0)
            diferencias = resultado.get("mismatches", [])
            celulares_duplicados = resultado.get("celulares_duplicados", [])
            filas_invalidas = resultado.get("filas_invalidas", 0)
            mensaje = f"Se procesaron {total} trabajadores ({nuevos} nuevos, {actualizados} actualizados)."
            if diferencias:
                detalle = "; ".join(
                    f"{d['dni']} ({len(d['cambios'])} cambios)" for d in diferencias[:3]
                )
                if len(diferencias) > 3:
                    detalle += f" ... y {len(diferencias) - 3} más"
                flash(f"{mensaje} Hay diferencias en: {detalle}", "warning")
            else:
                flash(mensaje, "success")
            if celulares_duplicados:
                detalle = "; ".join(
                    f"DNI {fila['dni']} omitido (celular ya registrado para DNI {fila['dni_existente']})"
                    for fila in celulares_duplicados[:3]
                )
                if len(celulares_duplicados) > 3:
                    detalle += f" ... y {len(celulares_duplicados) - 3} más"
                flash(f"No se importaron números celulares duplicados: {detalle}.", "warning")
            if filas_invalidas:
                flash(f"Se omitieron {filas_invalidas} filas por DNI, teléfono, celular o fecha inválidos.", "warning")
        else:
            flash(f"Se importaron / actualizaron {resultado} trabajadores exitosamente.", "success")
    else:
        flash("Formato inválido. Seleccione un archivo Excel (.xlsx).", "danger")
    return redirect(request.referrer or url_for("ver_trabajadores"))

@app.route("/trabajadores/importar-excel", methods=["POST"])
@permiso_requerido("personal", "modificar")
@login_required
def subir_excel_trabajadores():
    archivo = request.files.get("archivo_excel_trabajadores")
    if archivo and archivo.filename.lower().endswith(".xlsx"):
        ruta, _ = guardar_archivo_subido(archivo, UPLOAD_FOLDER, {".xlsx"})
        resultado = importar_trabajadores_excel(ruta)
        if isinstance(resultado, dict):
            total = resultado.get("total", 0)
            nuevos = resultado.get("nuevos", 0)
            actualizados = resultado.get("actualizados", 0)
            diferencias = resultado.get("mismatches", [])
            celulares_duplicados = resultado.get("celulares_duplicados", [])
            filas_invalidas = resultado.get("filas_invalidas", 0)
            mensaje = f"Se procesaron {total} trabajadores ({nuevos} nuevos, {actualizados} actualizados)."
            if diferencias:
                detalle = "; ".join(
                    f"{d['dni']} ({', '.join(d['cambios'][:2])}{'...' if len(d['cambios']) > 2 else ''})" for d in diferencias[:3]
                )
                if len(diferencias) > 3:
                    detalle += f" ... y {len(diferencias) - 3} más"
                flash(f"{mensaje} Diferencias detectadas: {detalle}", "warning")
            else:
                flash(mensaje, "success")
            if celulares_duplicados:
                detalle = "; ".join(
                    f"DNI {fila['dni']} omitido (celular ya registrado para DNI {fila['dni_existente']})"
                    for fila in celulares_duplicados[:3]
                )
                if len(celulares_duplicados) > 3:
                    detalle += f" ... y {len(celulares_duplicados) - 3} más"
                flash(f"No se importaron números celulares duplicados: {detalle}.", "warning")
            if filas_invalidas:
                flash(f"Se omitieron {filas_invalidas} filas por DNI, teléfono, celular o fecha inválidos.", "warning")
        else:
            flash(f"Se importaron / actualizaron {resultado} trabajadores exitosamente.", "success")
    else:
        flash("Formato inválido. Seleccione un archivo Excel (.xlsx) para personal.", "danger")
    return redirect(url_for("ver_trabajadores"))

# ================= GESTIÓN DE CERTIFICADOS DIGITALES =================
@app.route("/tokens")
@permiso_requerido("tokens", "ver")
@login_required
def ver_tokens():
    filtro = request.args.get("estado", "ACTIVOS").upper()
    condiciones = {
        "ACTIVOS": "estado = 'VIGENTE'",
        "RETIRADOS": "estado = 'RETIRADO'",
        "TODOS": "1 = 1",
        "ALERTAS": "estado = 'VIGENTE' AND fecha_caducidad <= ?",
    }
    if filtro not in condiciones:
        filtro = "ACTIVOS"

    hoy = date.today()
    conn = get_db()
    cursor = conn.cursor()
    parametros = []
    if filtro == "ALERTAS":
        parametros.append((date.today() + timedelta(days=DIAS_ALERTA_CERTIFICADO)).isoformat())
    certificados = cursor.execute(
        "SELECT * FROM certificados_digitales WHERE "
        + condiciones[filtro]
        + " ORDER BY CASE WHEN estado = 'VIGENTE' THEN 0 ELSE 1 END, fecha_caducidad, apellido_paterno, nombres",
        parametros,
    ).fetchall()
    alertas = cursor.execute("""
        SELECT * FROM certificados_digitales
        WHERE estado = 'VIGENTE' AND fecha_caducidad <= ?
        ORDER BY fecha_caducidad, apellido_paterno, nombres
    """, ((date.today() + timedelta(days=DIAS_ALERTA_CERTIFICADO)).isoformat(),)).fetchall()
    total_activos = cursor.execute(
        """
        SELECT COUNT(*) FROM certificados_digitales
        WHERE estado = 'VIGENTE' AND fecha_inicio <= ? AND fecha_caducidad >= ?
        """,
        (hoy.isoformat(), hoy.isoformat()),
    ).fetchone()[0]
    total_retirados = cursor.execute(
        "SELECT COUNT(*) FROM certificados_digitales WHERE estado = 'RETIRADO'"
    ).fetchone()[0]
    trabajadores = cursor.execute("""
        SELECT id, dni, nombres, apellido_paterno, apellido_materno, cargo,
               correo_personal, correo_institucional
        FROM trabajadores
        WHERE activo = 1
        ORDER BY apellido_paterno COLLATE NOCASE, apellido_materno COLLATE NOCASE, nombres COLLATE NOCASE
    """).fetchall()
    gestoras_compras = obtener_gestoras_compras(cursor)
    conn.close()

    filas_certificados = []
    for certificado in certificados:
        fila = dict(certificado)
        dias = (date.fromisoformat(fila["fecha_caducidad"]) - hoy).days
        fila["fecha_inicio_display"] = date.fromisoformat(fila["fecha_inicio"]).strftime("%d/%m/%Y")
        fila["fecha_caducidad_display"] = date.fromisoformat(fila["fecha_caducidad"]).strftime("%d/%m/%Y")
        fila["dias_restantes"] = dias
        fila["alerta"] = (
            "RETIRADO" if fila["estado"] == "RETIRADO"
            else "VENCIDO" if dias < 0
            else "POR INICIAR" if date.fromisoformat(fila["fecha_inicio"]) > hoy
            else "POR VENCER" if dias <= DIAS_ALERTA_CERTIFICADO
            else "VIGENTE"
        )
        filas_certificados.append(fila)

    filas_alerta = []
    for certificado in alertas:
        fila = dict(certificado)
        fila["dias_restantes"] = (date.fromisoformat(fila["fecha_caducidad"]) - hoy).days
        fila["fecha_caducidad_display"] = date.fromisoformat(fila["fecha_caducidad"]).strftime("%d/%m/%Y")
        filas_alerta.append(fila)

    return render_template(
        "tokens.html",
        certificados=filas_certificados,
        alertas=filas_alerta,
        filtro=filtro,
        total_activos=total_activos,
        total_retirados=total_retirados,
        total_alertas=len(filas_alerta),
        dias_alerta=DIAS_ALERTA_CERTIFICADO,
        trabajadores=trabajadores,
        gestoras_compras=gestoras_compras,
    )


@app.route("/tokens/nuevo", methods=["POST"])
@permiso_requerido("tokens", "modificar")
@login_required
def nuevo_token():
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("BEGIN IMMEDIATE")
    try:
        datos = datos_certificado_desde_formulario(
            request.form, cursor, exigir_titular=True
        )
    except ValueError as error:
        conn.close()
        flash(str(error), "danger")
        return redirect(url_for("ver_tokens"))

    if buscar_certificado_duplicado(cursor, datos):
        conn.close()
        flash("Ese certificado ya está registrado con las mismas fechas para esta persona.", "danger")
        return redirect(url_for("ver_tokens"))
    if datos["numero_acta_entrega"] and buscar_numero_acta_duplicado(
        cursor, datos["numero_acta_entrega"]
    ):
        conn.close()
        flash("Ese número de acta ya está asignado a otro certificado.", "danger")
        return redirect(url_for("ver_tokens"))
    cursor.execute("""
        INSERT INTO certificados_digitales (
            dni, apellido_paterno, apellido_materno, nombres, cargo, oficina,
            correo, tipo_certificado, trabajador_id, titular_tipo, numero_resolucion,
            fecha_inicio, fecha_caducidad, numero_serie, nombre_host,
            numero_acta_entrega, gestora_compras_id
        ) VALUES (
            :dni, :apellido_paterno, :apellido_materno, :nombres, :cargo, :oficina,
            :correo, :tipo_certificado, :trabajador_id, :titular_tipo, :numero_resolucion,
            :fecha_inicio, :fecha_caducidad, :numero_serie, :nombre_host,
            :numero_acta_entrega, :gestora_compras_id
        )
    """, datos)
    conn.commit()
    conn.close()
    if datos["tipo_certificado"] == "TOKEN":
        flash("Token registrado. Puede descargar su acta de entrega desde Acciones.", "success")
    else:
        flash("Certificado digital registrado correctamente.", "success")
    return redirect(url_for("ver_tokens"))


@app.route("/tokens/editar/<int:certificado_id>", methods=["POST"])
@permiso_requerido("tokens", "modificar")
@login_required
def editar_token(certificado_id):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("BEGIN IMMEDIATE")
    existe = cursor.execute(
        "SELECT id FROM certificados_digitales WHERE id = ?", (certificado_id,)
    ).fetchone()
    if not existe:
        conn.close()
        flash("No se encontró el certificado que desea editar.", "warning")
        return redirect(url_for("ver_tokens"))
    try:
        datos = datos_certificado_desde_formulario(
            request.form, cursor, exigir_titular=True
        )
    except ValueError as error:
        conn.close()
        flash(str(error), "danger")
        return redirect(url_for("ver_tokens"))
    if buscar_certificado_duplicado(cursor, datos, certificado_id):
        conn.close()
        flash("Ya existe otro registro para esa persona, tipo y periodo de certificado.", "danger")
        return redirect(url_for("ver_tokens"))
    if datos["numero_acta_entrega"] and buscar_numero_acta_duplicado(
        cursor, datos["numero_acta_entrega"], certificado_id
    ):
        conn.close()
        flash("Ese número de acta ya está asignado a otro certificado.", "danger")
        return redirect(url_for("ver_tokens"))

    cursor.execute("""
        UPDATE certificados_digitales
        SET dni = :dni, apellido_paterno = :apellido_paterno,
            apellido_materno = :apellido_materno, nombres = :nombres, cargo = :cargo,
            oficina = :oficina, correo = :correo, tipo_certificado = :tipo_certificado,
            trabajador_id = :trabajador_id, titular_tipo = :titular_tipo,
            numero_resolucion = :numero_resolucion,
            fecha_inicio = :fecha_inicio, fecha_caducidad = :fecha_caducidad,
            numero_serie = :numero_serie, nombre_host = :nombre_host,
            numero_acta_entrega = :numero_acta_entrega,
            gestora_compras_id = :gestora_compras_id,
            actualizado_el = CURRENT_TIMESTAMP
        WHERE id = :id
    """, dict(datos, id=certificado_id))
    conn.commit()
    conn.close()
    flash("Certificado digital actualizado correctamente.", "success")
    return redirect(url_for("ver_tokens"))


@app.route("/tokens/<int:certificado_id>/acta-entrega")
@permiso_requerido("tokens", "ver")
@login_required
def descargar_acta_entrega_token(certificado_id):
    conn = get_db()
    certificado = conn.execute("""
        SELECT c.*, g.nombres AS gestora_nombres,
               g.apellido_paterno AS gestora_apellido_paterno,
               g.apellido_materno AS gestora_apellido_materno,
               g.cargo AS gestora_cargo
        FROM certificados_digitales c
        LEFT JOIN trabajadores g ON g.id = c.gestora_compras_id
        WHERE c.id = ?
    """, (certificado_id,)).fetchone()
    conn.close()
    if not certificado or certificado["tipo_certificado"] != "TOKEN":
        flash("No se encontró un registro de token para generar el acta.", "warning")
        return redirect(url_for("ver_tokens"))
    if not certificado["numero_acta_entrega"]:
        flash("Complete el número de acta para este token desde la opción Editar.", "warning")
        return redirect(url_for("ver_tokens"))
    if certificado["titular_tipo"] in {"TERCERO", "COMITE"} and not certificado["gestora_compras_id"]:
        flash("Seleccione una gestora de compras para generar el acta de este titular.", "warning")
        return redirect(url_for("ver_tokens"))
    if not certificado["numero_serie"] or not certificado["cargo"]:
        flash("Complete el cargo y la serie del token antes de generar el acta.", "warning")
        return redirect(url_for("ver_tokens"))

    ruta_plantilla = os.path.join(PLANTILLAS_FOLDER, "acta_entrega_token.xlsx")
    if not os.path.isfile(ruta_plantilla):
        app.logger.error("No se encontró la plantilla de acta de entrega: %s", ruta_plantilla)
        flash("No se encontró la plantilla Excel del acta de entrega.", "danger")
        return redirect(url_for("ver_tokens"))

    libro = openpyxl.load_workbook(ruta_plantilla)
    hoja = libro["ejemplo"] if "ejemplo" in libro.sheetnames else libro.active
    nombre_completo = " ".join(" ".join((
        certificado["nombres"],
        certificado["apellido_paterno"],
        certificado["apellido_materno"],
    )).split())

    for celda, valor in (
        ("K8", certificado["numero_acta_entrega"]),
        ("C12", nombre_completo),
        ("C13", "UT APURIMAC"),
        ("B14", "CARGO:"),
        ("C14", certificado["cargo"]),
        ("I17", certificado["numero_serie"]),
        ("K17", "PLATEADO"),
        ("A22", "OBSERVACIONES:"),
    ):
        hoja[celda] = str(valor or "")
        hoja[celda].data_type = "s"

    hoja["K10"] = date.fromisoformat(str(certificado["creado_el"])[:10])
    if certificado["titular_tipo"] in {"TERCERO", "COMITE"} and certificado["gestora_compras_id"]:
        nombre_gestora = " ".join((
            certificado["gestora_nombres"] or "",
            certificado["gestora_apellido_paterno"] or "",
            certificado["gestora_apellido_materno"] or "",
        )).strip()
        for celda, valor in (
            ("E28", nombre_gestora),
            ("E29", certificado["gestora_cargo"] or "GESTORA DE COMPRAS"),
        ):
            hoja[celda] = str(valor)
            hoja[celda].data_type = "s"

    salida = BytesIO()
    libro.save(salida)
    salida.seek(0)
    nombre_archivo = secure_filename(
        f"Acta_Entrega_Token_{certificado['numero_acta_entrega']}_{certificado['dni']}.xlsx"
    )
    return send_file(
        salida,
        as_attachment=True,
        download_name=nombre_archivo,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/tokens/retirar/<int:certificado_id>", methods=["POST"])
@permiso_requerido("tokens", "eliminar")
@login_required
def retirar_token(certificado_id):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("""
        UPDATE certificados_digitales
        SET estado = 'RETIRADO', actualizado_el = CURRENT_TIMESTAMP
        WHERE id = ? AND estado = 'VIGENTE'
    """, (certificado_id,))
    if cursor.rowcount:
        conn.commit()
        flash("Certificado retirado. Se conserva su registro para mantener el historial.", "success")
    else:
        conn.rollback()
        flash("No se encontró un certificado vigente con ese identificador.", "warning")
    conn.close()
    return redirect(url_for("ver_tokens"))


@app.route("/tokens/importar-excel", methods=["POST"])
@permiso_requerido("tokens", "modificar")
@login_required
def importar_tokens_excel():
    archivo = request.files.get("archivo_excel_tokens")
    if not archivo or not archivo.filename or not archivo.filename.lower().endswith(".xlsx"):
        flash("Seleccione un archivo Excel válido (.xlsx).", "danger")
        return redirect(url_for("ver_tokens"))

    try:
        libro = openpyxl.load_workbook(archivo, data_only=True, read_only=True)
    except Exception:
        flash("No se pudo leer el archivo Excel. Verifique que sea un .xlsx válido.", "danger")
        return redirect(url_for("ver_tokens"))

    aliases = {
        "dni": {"dni", "documento", "documento_de_identidad", "identificacion"},
        "apellido_paterno": {"apellido_paterno", "apell_paterno", "paterno"},
        "apellido_materno": {"apellido_materno", "apell_materno", "materno"},
        "nombres": {"nombres", "nombre"},
        "cargo": {"cargo", "puesto"},
        "oficina": {"oficina", "area", "dependencia"},
        "correo": {"correo", "email", "correo_electronico"},
        "tipo_certificado": {
            "tipo_certificado", "tipo_de_certificado", "tipo_de_certificado_digital",
            "certificado", "tipo", "software",
        },
        "tipo_titular": {"tipo_titular", "tipo_de_titular", "titular", "origen"},
        "numero_resolucion": {
            "numero_resolucion", "numero_de_resolucion", "nro_resolucion",
            "n_de_resolucion", "resolucion",
        },
        "fecha_inicio": {"fecha_inicio", "inicio", "fecha_de_inicio", "fecha_emision"},
        "fecha_caducidad": {"fecha_caducidad", "fecha_expiracion", "fecha_de_expiracion", "caducidad", "vencimiento"},
        "numero_serie": {"numero_serie", "numero_de_serie", "serie", "serie_del_token"},
        "nombre_host": {"nombre_host", "host", "hostname", "nombre_de_host", "pc"},
    }
    requeridos = {
        "dni", "apellido_paterno", "apellido_materno", "nombres",
        "tipo_certificado", "fecha_caducidad",
    }

    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("BEGIN IMMEDIATE")
    importados = 0
    duplicados = 0
    errores_filas = []
    fecha_inicio_por_defecto = date.today().isoformat()
    uso_fecha_inicio_por_defecto = False

    for hoja in libro.worksheets:
        encabezado_encontrado = None
        mapa_columnas = {}
        primera_fila_datos = None
        for numero_fila, fila in enumerate(hoja.iter_rows(min_row=1, max_row=20, values_only=True), start=1):
            candidatos = {
                campo: indice
                for indice, valor in enumerate(fila)
                for campo, nombres in aliases.items()
                if normalizar_encabezado_certificado(valor) in nombres
            }
            if requeridos <= candidatos.keys():
                tipo_certificado_encabezado = next(
                    (
                        indice for indice, valor in enumerate(fila)
                        if normalizar_encabezado_certificado(valor)
                        == "tipo_de_certificado_digital"
                    ),
                    None,
                )
                indice_software = None
                if tipo_certificado_encabezado is not None and numero_fila < hoja.max_row:
                    fila_secundaria = next(
                        hoja.iter_rows(
                            min_row=numero_fila + 1,
                            max_row=numero_fila + 1,
                            values_only=True,
                        ),
                        (),
                    )
                    indice_software = next(
                        (
                            indice for indice, valor in enumerate(fila_secundaria)
                            if normalizar_encabezado_certificado(valor) == "software"
                        ),
                        None,
                    )
                    if indice_software is not None:
                        candidatos["tipo_certificado"] = indice_software
                encabezado_encontrado = numero_fila
                primera_fila_datos = numero_fila + 1
                if tipo_certificado_encabezado is not None and indice_software is not None:
                    primera_fila_datos += 1
                mapa_columnas = candidatos
                break
        if encabezado_encontrado is None:
            errores_filas.append(f"{hoja.title}: no se detectaron los encabezados requeridos")
            continue
        if "fecha_inicio" not in mapa_columnas:
            uso_fecha_inicio_por_defecto = True

        for numero_fila, fila in enumerate(
            hoja.iter_rows(min_row=primera_fila_datos, values_only=True),
            start=primera_fila_datos,
        ):
            if not any(valor is not None and str(valor).strip() for valor in fila):
                continue
            datos_fila = {}
            for campo, indice in mapa_columnas.items():
                if campo in ("fecha_inicio", "fecha_caducidad"):
                    continue
                valor = fila[indice] if indice < len(fila) else None
                if isinstance(valor, float) and valor.is_integer():
                    valor = int(valor)
                datos_fila[campo] = str(valor).strip() if valor is not None else ""
            try:
                indice_inicio = mapa_columnas.get("fecha_inicio")
                if indice_inicio is None:
                    datos_fila["fecha_inicio"] = fecha_inicio_por_defecto
                else:
                    datos_fila["fecha_inicio"] = fecha_certificado_iso(
                        fila[indice_inicio] if indice_inicio < len(fila) else None
                    )
                indice_caducidad = mapa_columnas.get("fecha_caducidad")
                datos_fila["fecha_caducidad"] = fecha_certificado_iso(
                    fila[indice_caducidad]
                    if indice_caducidad is not None and indice_caducidad < len(fila)
                    else None
                )
                dni_importado = validar_documento_numerico(datos_fila.get("dni"))
                trabajador = cursor.execute(
                    "SELECT id FROM trabajadores WHERE dni = ? AND activo = 1",
                    (dni_importado,),
                ).fetchone()
                if trabajador and not datos_fila.get("tipo_titular"):
                    datos_fila["tipo_titular"] = "PERSONAL"
                    datos_fila["personal_id"] = str(trabajador["id"])
                datos = datos_certificado_desde_formulario(datos_fila, cursor)
            except ValueError as error:
                errores_filas.append(f"{hoja.title}, fila {numero_fila}: {error}")
                continue

            if buscar_certificado_duplicado(cursor, datos):
                duplicados += 1
                continue
            cursor.execute("""
                INSERT INTO certificados_digitales (
                    dni, apellido_paterno, apellido_materno, nombres, cargo, oficina,
                        correo, tipo_certificado, trabajador_id, numero_resolucion,
                            fecha_inicio, fecha_caducidad, numero_serie, nombre_host,
                            titular_tipo
                    ) VALUES (
                        :dni, :apellido_paterno, :apellido_materno, :nombres, :cargo, :oficina,
                            :correo, :tipo_certificado, :trabajador_id, :numero_resolucion,
                            :fecha_inicio, :fecha_caducidad, :numero_serie, :nombre_host,
                            :titular_tipo
                    )
            """, datos)
            importados += 1

    libro.close()
    conn.commit()
    conn.close()
    flash(f"Importación terminada: {importados} certificados agregados, {duplicados} duplicados omitidos.", "success")
    if uso_fecha_inicio_por_defecto:
        flash(
            "En las hojas sin columna de fecha de inicio se registró la fecha de importación como inicio.",
            "info",
        )
    if errores_filas:
        detalle = "; ".join(errores_filas[:4])
        if len(errores_filas) > 4:
            detalle += f"; y {len(errores_filas) - 4} errores más"
        flash(f"Algunas filas no se importaron: {detalle}.", "warning")
    return redirect(url_for("ver_tokens"))


@app.route("/tokens/exportar-excel")
@permiso_requerido("tokens", "reportar")
@login_required
def exportar_tokens_excel():
    filtro = request.args.get("estado", "TODOS").upper()
    condiciones = {
        "TODOS": "1 = 1",
        "ACTIVOS": "estado = 'VIGENTE'",
        "RETIRADOS": "estado = 'RETIRADO'",
        "ALERTAS": "estado = 'VIGENTE' AND fecha_caducidad <= ?",
    }
    if filtro not in condiciones:
        filtro = "TODOS"
    parametros = (
        ((date.today() + timedelta(days=DIAS_ALERTA_CERTIFICADO)).isoformat(),)
        if filtro == "ALERTAS" else ()
    )
    conn = get_db()
    certificados = conn.execute(
        "SELECT * FROM certificados_digitales WHERE "
        + condiciones[filtro]
        + " ORDER BY fecha_caducidad, apellido_paterno, nombres",
        parametros,
    ).fetchall()
    conn.close()

    libro = openpyxl.Workbook()
    hoja = libro.active
    hoja.title = "Certificados digitales"
    encabezados = [
        "N°", "DNI", "APELL. PATERNO", "APELL. MATERNO", "NOMBRES", "CARGO",
        "OFICINA", "CORREO", "TITULAR", "N° DE RESOLUCIÓN", "TIPO DE CERTIFICADO", "FECHA DE INICIO",
        "FECHA EXPIRACIÓN", "NÚMERO DE SERIE", "HOST DE PC", "ESTADO",
    ]
    hoja.append(encabezados)
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    border = Border(
        left=Side(style="thin", color="000000"), right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"), bottom=Side(style="thin", color="000000"),
    )
    for celda in hoja[1]:
        celda.fill = header_fill
        celda.font = header_font
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border = border

    hoy = date.today()
    for numero, certificado in enumerate(certificados, start=1):
        caducidad = date.fromisoformat(certificado["fecha_caducidad"])
        dias = (caducidad - hoy).days
        alerta = (
            "RETIRADO" if certificado["estado"] == "RETIRADO"
            else "VENCIDO" if dias < 0
            else "POR INICIAR" if date.fromisoformat(certificado["fecha_inicio"]) > hoy
            else "POR VENCER" if dias <= DIAS_ALERTA_CERTIFICADO
            else "VIGENTE"
        )
        hoja.append([
            numero, certificado["dni"], certificado["apellido_paterno"],
            certificado["apellido_materno"], certificado["nombres"], certificado["cargo"],
            certificado["oficina"], certificado["correo"],
            (
                certificado["titular_tipo"] or (
                    "PERSONAL" if certificado["trabajador_id"]
                    else "COMITE" if certificado["numero_resolucion"]
                    else "REGISTRO_PREVIO"
                )
            ),
            certificado["numero_resolucion"], certificado["tipo_certificado"],
            certificado["fecha_inicio"], certificado["fecha_caducidad"],
            certificado["numero_serie"], certificado["nombre_host"], alerta,
        ])
        for celda in hoja[hoja.max_row]:
            celda.border = border
            celda.alignment = Alignment(vertical="center", wrap_text=True)
    for columna in hoja.columns:
        largo = max(len(str(celda.value or "")) for celda in columna)
        letra = openpyxl.utils.get_column_letter(columna[0].column)
        hoja.column_dimensions[letra].width = min(max(largo + 3, 12), 32)
    hoja.freeze_panes = "A2"
    hoja.auto_filter.ref = hoja.dimensions
    buffer = BytesIO()
    libro.save(buffer)
    buffer.seek(0)
    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"Certificados_Digitales_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ================= MÓDULO DE REPORTES Y TRAZABILIDAD =================
@app.route("/reportes")
@permiso_requerido("reportes", "ver")
@login_required
def ver_reportes():
    filtro_estado = request.args.get("estado", "TODOS")
    categoria = request.args.get("categoria", "TODAS").upper()
    if categoria not in ["TODAS", "MOVILES", "TOKENS", "INFORMATICOS", "MOBILIARIO"]:
        categoria = "TODAS"
    periodo = request.args.get("periodo", "TODOS").upper()
    try:
        f_desde, f_hasta = validar_rango_fechas(
            request.args.get("desde", ""), request.args.get("hasta", ""), "reporte"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_reportes"))
    
    conn = get_db()
    cursor = conn.cursor()

    categoria_where = "" if categoria == "TODAS" else " AND categoria = ?"
    categoria_param = [] if categoria == "TODAS" else [categoria]

    total_equipos = cursor.execute(
        "SELECT COUNT(*) FROM equipos WHERE categoria IN ('MOVILES', 'TOKENS', 'INFORMATICOS', 'MOBILIARIO')" + categoria_where,
        categoria_param
    ).fetchone()[0]
    total_almacen = cursor.execute(
        "SELECT COUNT(*) FROM equipos WHERE estado = 'EN ALMACEN' AND categoria IN ('MOVILES', 'TOKENS', 'INFORMATICOS', 'MOBILIARIO')" + categoria_where,
        categoria_param
    ).fetchone()[0]
    total_prestamo = cursor.execute(
        "SELECT COUNT(*) FROM equipos WHERE estado = 'EN PRESTAMO' AND categoria IN ('MOVILES', 'TOKENS', 'INFORMATICOS', 'MOBILIARIO')" + categoria_where,
        categoria_param
    ).fetchone()[0]
    total_historico_query = "SELECT COUNT(*) FROM prestamos p JOIN equipos e ON p.equipo_id = e.id"
    if categoria != "TODAS":
        total_historico_query += " WHERE e.categoria = ?"
    total_historico = cursor.execute(total_historico_query, categoria_param).fetchone()[0]

    base_query = """
    SELECT 
        p.id AS prestamo_id,
        p.fecha_prestamo,
        p.fecha_devolucion,
        p.estado AS estado_prestamo,
        p.observaciones_entrega,
        p.observaciones_devolucion,
        p.archivo_acta_entrega,
        e.codigo_margesi,
        e.categoria,
        e.descripcion,
        e.marca,
        e.modelo,
        e.serie_medidas,
        t.dni AS trabajador_dni,
        (t.nombres || ' ' || t.apellido_paterno || ' ' || t.apellido_materno) AS trabajador_nombre,
        t.cargo AS trabajador_cargo,
        t.telefono AS trabajador_telefono
    FROM prestamos p
    JOIN equipos e ON p.equipo_id = e.id
    JOIN trabajadores t ON p.trabajador_id = t.id
    WHERE 1=1
    """
    params = []

    if categoria != "TODAS":
        base_query += " AND e.categoria = ?"
        params.append(categoria)

    if filtro_estado == "EN_PRESTAMO":
        base_query += " AND p.estado = 'ACTIVO'"
    elif filtro_estado == "DEVUELTOS":
        base_query += " AND p.estado = 'DEVUELTO'"

    if periodo == "HOY":
        base_query += " AND (date(p.fecha_prestamo) = date('now', 'localtime') OR date(p.fecha_devolucion) = date('now', 'localtime'))"
    elif periodo == "SEMANA":
        base_query += " AND (date(p.fecha_prestamo) >= date('now', '-7 days', 'localtime') OR date(p.fecha_devolucion) >= date('now', '-7 days', 'localtime'))"
    elif periodo == "MES":
        base_query += " AND (strftime('%Y-%m', p.fecha_prestamo) = strftime('%Y-%m', 'now', 'localtime') OR strftime('%Y-%m', p.fecha_devolucion) = strftime('%Y-%m', 'now', 'localtime'))"
    elif periodo == "RANGO" and f_desde and f_hasta:
        base_query += " AND date(p.fecha_prestamo) BETWEEN ? AND ?"
        params.extend([f_desde, f_hasta])

    base_query += " ORDER BY p.fecha_prestamo DESC, p.id DESC"
    movimientos = cursor.execute(base_query, params).fetchall()

    equipos_almacen = cursor.execute("""
        SELECT * FROM equipos 
        WHERE estado = 'EN ALMACEN' AND categoria IN ('MOVILES', 'TOKENS', 'INFORMATICOS', 'MOBILIARIO')
    """ + categoria_where + " ORDER BY codigo_margesi ASC", categoria_param).fetchall()
    conn.close()

    return render_template("reportes.html", 
                           movimientos=movimientos, 
                           equipos_almacen=equipos_almacen,
                           filtro_estado=filtro_estado,
                           categoria=categoria,
                           periodo=periodo,
                           f_desde=f_desde,
                           f_hasta=f_hasta,
                           total_equipos=total_equipos,
                           total_almacen=total_almacen,
                           total_prestamo=total_prestamo,
                           total_historico=total_historico)

@app.route("/reportes/exportar-excel")
@app.route("/reportes/exportar-excel/")
@permiso_requerido("reportes", "reportar")
@login_required
def exportar_reporte_excel():
    filtro_estado = request.args.get("estado", "TODOS")
    categoria = request.args.get("categoria", "TODAS").upper()
    if categoria not in ["TODAS", "MOVILES", "TOKENS", "INFORMATICOS", "MOBILIARIO"]:
        categoria = "TODAS"
    periodo = request.args.get("periodo", "TODOS").upper()
    try:
        f_desde, f_hasta = validar_rango_fechas(
            request.args.get("desde", ""), request.args.get("hasta", ""), "reporte"
        )
    except ValueError as error:
        flash(str(error), "warning")
        return redirect(url_for("ver_reportes"))

    conn = get_db()
    cursor = conn.cursor()

    base_query = """
    SELECT 
        e.codigo_margesi,
        e.categoria,
        e.descripcion,
        e.marca,
        e.modelo,
        e.serie_medidas,
        e.celular_institucional,
        t.dni,
        (t.nombres || ' ' || t.apellido_paterno || ' ' || t.apellido_materno) AS trabajador,
        t.cargo,
        t.telefono,
        p.fecha_prestamo,
        p.fecha_devolucion,
        p.estado,
        p.observaciones_entrega,
        p.observaciones_devolucion
    FROM prestamos p
    JOIN equipos e ON p.equipo_id = e.id
    JOIN trabajadores t ON p.trabajador_id = t.id
    WHERE 1=1
    """
    params = []

    if categoria != "TODAS":
        base_query += " AND e.categoria = ?"
        params.append(categoria)

    if filtro_estado == "EN_PRESTAMO":
        base_query += " AND p.estado = 'ACTIVO'"
    elif filtro_estado == "DEVUELTOS":
        base_query += " AND p.estado = 'DEVUELTO'"

    if periodo == "HOY":
        base_query += " AND (date(p.fecha_prestamo) = date('now', 'localtime') OR date(p.fecha_devolucion) = date('now', 'localtime'))"
    elif periodo == "SEMANA":
        base_query += " AND (date(p.fecha_prestamo) >= date('now', '-7 days', 'localtime') OR date(p.fecha_devolucion) >= date('now', '-7 days', 'localtime'))"
    elif periodo == "MES":
        base_query += " AND (strftime('%Y-%m', p.fecha_prestamo) = strftime('%Y-%m', 'now', 'localtime') OR strftime('%Y-%m', p.fecha_devolucion) = strftime('%Y-%m', 'now', 'localtime'))"
    elif periodo == "RANGO" and f_desde and f_hasta:
        base_query += " AND date(p.fecha_prestamo) BETWEEN ? AND ?"
        params.extend([f_desde, f_hasta])

    base_query += " ORDER BY p.fecha_prestamo DESC"
    filas = cursor.execute(base_query, params).fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Historial y Trazabilidad"

    headers = [
        "Cód. Margesí", "Categoría", "Descripción", "Marca", "Modelo", "N° Serie/Medidas",
        "Celular Institucional",
        "DNI Custodio", "Trabajador", "Cargo", "Teléfono",
        "Fecha Préstamo (Salida)", "Fecha Devolución (Retorno)", "Tiempo de Uso / Duración",
        "Estado", "Obs. Entrega", "Obs. Devolución"
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )

    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions.height = 28

    cols_reportes = (1, 2, 7, 10, 11, 12, 13, 14)
    for r_idx, f in enumerate(filas, start=2):
        ws.append([
            f["codigo_margesi"], f["categoria"], f["descripcion"], f["marca"], f["modelo"], f["serie_medidas"],
            f["celular_institucional"],
            f["dni"], f["trabajador"], f["cargo"], f["telefono"],
            str(f["fecha_prestamo"] or ""), str(f["fecha_devolucion"] or "Aún en custodia"),
            calcular_duracion(f["fecha_prestamo"], f["fecha_devolucion"]),
            "EN PRÉSTAMO" if f["estado"] == "ACTIVO" else "DEVUELTO",
            f["observaciones_entrega"] or "", f["observaciones_devolucion"] or ""
        ])
        for col_num in range(1, len(headers) + 1):
            c = ws.cell(row=r_idx, column=col_num)
            c.border = thin_border
            if col_num in cols_reportes:
                c.alignment = Alignment(horizontal="center", vertical="center")

    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 3, 13)

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    nombre_descarga = f"Historial_Prestamos_{periodo}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(buffer, as_attachment=True, download_name=nombre_descarga, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# =========================================================================
# FUNCIÓN: EXPORTAR REPORTE DE EQUIPOS A EXCEL (MÓVILES / TOKENS / ETC.)
# =========================================================================
@app.route("/prestamos/exportar-excel/<categoria>")
@permiso_requerido("prestamos", "reportar")
@login_required
def exportar_equipos_excel(categoria):
    cat = categoria.upper()
    filtro_estado = request.args.get("estado", "TODOS").upper()
    
    conn = get_db()
    cursor = conn.cursor()
    
    # Consulta a la base de datos con los datos del equipo y del trabajador/custodio
    base_query = """
        SELECT e.codigo_margesi, e.descripcion, e.marca, e.modelo, 
             e.serie_medidas, e.celular_institucional, e.estado_conservacion, e.sede, e.estado,
               t.dni AS trabajador_dni,
               (t.nombres || ' ' || t.apellido_paterno || ' ' || t.apellido_materno) AS trabajador_nombre,
               t.cargo AS trabajador_cargo,
               t.telefono AS trabajador_telefono,
               p.fecha_prestamo,
               p.observaciones_entrega
        FROM equipos e
        LEFT JOIN prestamos p ON e.id = p.equipo_id AND p.estado = 'ACTIVO'
        LEFT JOIN trabajadores t ON p.trabajador_id = t.id
        WHERE e.categoria = ?
    """
    params = [cat]
    
    # Filtro según la opción elegida
    if filtro_estado == "PRESTADOS":
        base_query += " AND e.estado = 'EN PRESTAMO'"
    elif filtro_estado == "ALMACEN":
        base_query += " AND e.estado = 'EN ALMACEN'"
        
    base_query += " ORDER BY CASE WHEN e.estado = 'EN PRESTAMO' THEN 0 ELSE 1 END, p.fecha_prestamo DESC, e.codigo_margesi ASC"
    
    filas = cursor.execute(base_query, params).fetchall()
    conn.close()
    
    # Crear libro de Excel con formato institucional
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Reporte {cat}"
    
    headers = [
        "N°", "CÓD. MARGESÍ", "DESCRIPCIÓN / TIPO", "MARCA", "MODELO",
        "SERIE / IMEI", "CELULAR INSTITUCIONAL", "ESTADO FÍSICO", "SEDE", "ESTADO DE CONTROL",
        "CUSTODIO ACTUAL", "DNI", "CARGO", "TELÉFONO", "FECHA SALIDA / PRÉSTAMO", "OBSERVACIONES"
    ]
    ws.append(headers)
    
    # Estilos de encabezado azul institucional
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )
    
    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws.row_dimensions[1].height = 28
    
    cols_centradas = (1, 2, 4, 5, 7, 8, 9, 11, 13, 14)
    for r_idx, f in enumerate(filas, start=2):
        row_data = [
            r_idx - 1,
            f["codigo_margesi"] or "",
            f["descripcion"] or "",
            f["marca"] or "-",
            f["modelo"] or "-",
            f["serie_medidas"] or "-",
            f["celular_institucional"] or "-",
            f["estado_conservacion"] or "BUENO",
            f["sede"] or "ABANCAY",
            "EN PRÉSTAMO" if f["estado"] == "EN PRESTAMO" else "EN ALMACÉN",
            f["trabajador_nombre"] if f["estado"] == "EN PRESTAMO" else "En Almacén",
            f["trabajador_dni"] if f["estado"] == "EN PRESTAMO" else "-",
            f["trabajador_cargo"] if f["estado"] == "EN PRESTAMO" else "-",
            f["trabajador_telefono"] if f["estado"] == "EN PRESTAMO" else "-",
            str(f["fecha_prestamo"]) if f["estado"] == "EN PRESTAMO" and f["fecha_prestamo"] else "-",
            f["observaciones_entrega"] or "-"
        ]
        ws.append(row_data)
        for col_num in range(1, len(headers) + 1):
            c = ws.cell(row=r_idx, column=col_num)
            c.border = thin_border
            if col_num in cols_centradas:
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")
                
    # Ajustar ancho de columnas automáticamente
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)
        
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    
    nombre_descarga = f"Reporte_{cat}_{filtro_estado}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(
        buffer,
        as_attachment=True,
        download_name=nombre_descarga,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ════════════════════════════════════════════════════════════
# MÓDULO DE MONITOREO E INVENTARIO DE RED LOCAL
# ════════════════════════════════════════════════════════════

_HEALTH_LABELS = {
    "ok": "ÓPTIMO",
    "warning": "LENTO / WI-FI DÉBIL",
    "critical": "FALLA / INESTABLE",
    "firewall": "FIREWALL (SIN PING)",
}


def _api_admin_guard():
    if not session.get("usuario_id") or session.get("rol") != "ADMIN":
        return jsonify(error="Acceso restringido: Se requieren permisos de Administrador."), 403
    return None


def _salud_etiqueta(health):
    return _HEALTH_LABELS.get(str(health or "ok").lower(), "ÓPTIMO")


def _validar_datos_dispositivo_red(data, conn):
    ip_address = str(data.get("ip_address") or data.get("ip") or "").strip()
    if not ip_address:
        raise ValueError("La dirección IP es obligatoria.")

    mac_raw = str(data.get("mac_address") or data.get("mac") or "").strip()
    mac_norm = normalize_mac(mac_raw)
    if mac_raw and mac_raw not in ("Desconocida", "Local / Sin MAC") and not mac_norm:
        raise ValueError("La dirección MAC debe tener formato XX:XX:XX:XX:XX:XX.")

    hostname = str(data.get("hostname") or "Sin nombre").strip() or "Sin nombre"
    vendor = str(data.get("vendor") or "").strip()
    if not vendor or vendor == "Red Local":
        inferred_vendor, _ = infer_vendor_from_mac(mac_norm)
        vendor = inferred_vendor

    device_type = str(data.get("device_type") or "").strip()
    if device_type not in NETWORK_DEVICE_TYPES:
        device_type = infer_device_type(hostname, mac_norm, vendor)

    trabajador_id_raw = str(data.get("trabajador_id") or "").strip()
    trabajador_id = None
    if trabajador_id_raw:
        if not trabajador_id_raw.isdigit():
            raise ValueError("El trabajador seleccionado no es válido.")
        trabajador_id = int(trabajador_id_raw)
        trabajador = conn.execute(
            "SELECT id FROM trabajadores WHERE id = ? AND activo = 1",
            (trabajador_id,),
        ).fetchone()
        if not trabajador:
            raise ValueError("El trabajador seleccionado no existe o está inactivo.")

    observaciones = str(data.get("observaciones") or "").strip()
    last_status = str(data.get("last_status") or data.get("status") or "up").strip() or "up"
    last_health = str(data.get("last_health") or data.get("health") or "ok").strip().lower()
    if last_health not in _HEALTH_LABELS:
        last_health = "ok"

    lat_raw = data.get("last_latency_ms", data.get("latency_ms"))
    try:
        last_latency_ms = float(lat_raw) if lat_raw not in (None, "", "null") else None
    except (TypeError, ValueError):
        last_latency_ms = None

    loss_raw = data.get("last_packet_loss", data.get("packet_loss", 0))
    try:
        last_packet_loss = max(0, min(100, int(loss_raw)))
    except (TypeError, ValueError):
        last_packet_loss = 0

    return {
        "ip_address": ip_address,
        "mac_address": mac_norm,
        "hostname": hostname,
        "vendor": vendor,
        "device_type": device_type,
        "trabajador_id": trabajador_id,
        "observaciones": observaciones,
        "last_status": last_status,
        "last_latency_ms": last_latency_ms,
        "last_packet_loss": last_packet_loss,
        "last_health": last_health,
    }


def _consultar_dispositivos_red(conn, tipo="", trabajador_id="", salud="", q=""):
    query = """
        SELECT d.*,
               t.dni AS trabajador_dni,
               t.cargo AS trabajador_cargo,
               TRIM(COALESCE(t.nombres, '') || ' ' || COALESCE(t.apellido_paterno, '') || ' ' || COALESCE(t.apellido_materno, '')) AS trabajador_nombre
        FROM dispositivos_red d
        LEFT JOIN trabajadores t ON t.id = d.trabajador_id
        WHERE 1=1
    """
    params = []
    if tipo and tipo != "TODOS":
        query += " AND d.device_type = ?"
        params.append(tipo)
    if trabajador_id == "SIN_ASIGNAR":
        query += " AND d.trabajador_id IS NULL"
    elif trabajador_id and str(trabajador_id).isdigit():
        query += " AND d.trabajador_id = ?"
        params.append(int(trabajador_id))
    if salud and salud != "TODOS":
        query += " AND d.last_health = ?"
        params.append(salud)
    if q:
        like_q = f"%{normalizar_texto_busqueda(q)}%"
        query += """
            AND (
                NORMALIZAR_BUSQUEDA(d.ip_address) LIKE ?
                OR NORMALIZAR_BUSQUEDA(d.mac_address) LIKE ?
                OR NORMALIZAR_BUSQUEDA(d.hostname) LIKE ?
                OR NORMALIZAR_BUSQUEDA(d.vendor) LIKE ?
                OR NORMALIZAR_BUSQUEDA(d.device_type) LIKE ?
                OR NORMALIZAR_BUSQUEDA(COALESCE(d.observaciones, '')) LIKE ?
                OR NORMALIZAR_BUSQUEDA(COALESCE(t.nombres, '')) LIKE ?
                OR NORMALIZAR_BUSQUEDA(COALESCE(t.apellido_paterno, '')) LIKE ?
                OR NORMALIZAR_BUSQUEDA(COALESCE(t.apellido_materno, '')) LIKE ?
                OR NORMALIZAR_BUSQUEDA(COALESCE(t.dni, '')) LIKE ?
            )
        """
        params.extend([like_q] * 10)

    query += " ORDER BY COALESCE(t.apellido_paterno, 'ZZZZ'), d.device_type, d.ip_address"
    rows = conn.execute(query, params).fetchall()
    result = []
    for row in rows:
        item = dict(row)
        if not item.get("trabajador_id"):
            item["trabajador_nombre"] = "Sin asignar"
            item["trabajador_dni"] = "-"
            item["trabajador_cargo"] = "-"
        result.append(item)
    return result


@app.route("/red")
@admin_required
def monitor_red():
    conn = get_db()
    trabajadores = conn.execute("""
        SELECT id, dni, nombres, apellido_paterno, apellido_materno, cargo
        FROM trabajadores
        WHERE activo = 1
        ORDER BY apellido_paterno ASC, apellido_materno ASC, nombres ASC
    """).fetchall()
    dispositivos_guardados = _consultar_dispositivos_red(conn)
    ultimo_speedtest = conn.execute("""
        SELECT * FROM pruebas_velocidad_red ORDER BY id DESC LIMIT 1
    """).fetchone()
    conn.close()

    try:
        network_info = detect_local_network()
        network_error = None
    except Exception as exc:
        network_info = {
            "local_ip": "-",
            "subnet_mask": "-",
            "cidr": "-",
            "gateway": "-",
            "metodo": "No disponible",
            "arp_deep_scan": False,
        }
        network_error = str(exc)

    return render_template(
        "red.html",
        network_info=network_info,
        network_error=network_error,
        trabajadores=trabajadores,
        dispositivos_guardados=dispositivos_guardados,
        device_types=NETWORK_DEVICE_TYPES,
        ultimo_speedtest=ultimo_speedtest,
    )


@app.route("/api/red/info")
def api_red_info():
    guard = _api_admin_guard()
    if guard:
        return guard
    try:
        return jsonify(detect_local_network())
    except Exception as exc:
        return jsonify(error=str(exc)), 500


@app.route("/api/red/escanear")
def api_red_escanear():
    guard = _api_admin_guard()
    if guard:
        return guard
    try:
        net_info = detect_local_network()
        scan_result = scan_local_network(net_info)
    except Exception as exc:
        return jsonify(error=str(exc)), 500

    conn = get_db()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    guardados = _consultar_dispositivos_red(conn)
    por_mac = {d["mac_address"]: d for d in guardados if d.get("mac_address")}
    por_ip = {d["ip_address"]: d for d in guardados if d.get("ip_address")}

    enriched_devices = []
    for dev in scan_result["devices"]:
        mac_norm = dev.get("mac_normalized") or ""
        existente = por_mac.get(mac_norm) if mac_norm else None
        if not existente:
            existente = por_ip.get(dev["ip"])

        if existente:
            nuevo_tipo = existente["device_type"]
            if nuevo_tipo == "Por revisar" and dev["device_type"] != "Por revisar":
                nuevo_tipo = dev["device_type"]
            nuevo_vendor = existente["vendor"]
            if not nuevo_vendor or nuevo_vendor == "Red Local":
                nuevo_vendor = dev["vendor"]

            conn.execute("""
                UPDATE dispositivos_red
                SET ip_address = ?,
                    mac_address = CASE WHEN ? != '' THEN ? ELSE mac_address END,
                    hostname = ?,
                    vendor = ?,
                    device_type = ?,
                    last_status = ?,
                    last_latency_ms = ?,
                    last_packet_loss = ?,
                    last_health = ?,
                    last_seen_at = ?,
                    updated_at = ?
                WHERE id = ?
            """, (
                dev["ip"],
                mac_norm, mac_norm,
                dev["hostname"],
                nuevo_vendor,
                nuevo_tipo,
                dev["status"],
                dev["latency_ms"],
                dev["packet_loss"],
                dev["health"],
                now_str,
                now_str,
                existente["id"],
            ))
            dev["saved"] = True
            dev["saved_id"] = existente["id"]
            dev["device_type"] = nuevo_tipo
            dev["vendor"] = nuevo_vendor
            dev["trabajador_id"] = existente["trabajador_id"]
            dev["trabajador_nombre"] = existente["trabajador_nombre"]
            dev["trabajador_cargo"] = existente["trabajador_cargo"]
            dev["observaciones"] = existente.get("observaciones") or ""
        else:
            dev["saved"] = False
            dev["saved_id"] = None
            dev["trabajador_id"] = None
            dev["trabajador_nombre"] = "Sin asignar"
            dev["trabajador_cargo"] = "-"
            dev["observaciones"] = ""
        enriched_devices.append(dev)

    conn.commit()
    conn.close()
    scan_result["devices"] = enriched_devices
    return jsonify(scan_result)


@app.route("/api/red/speedtest")
def api_red_speedtest():
    guard = _api_admin_guard()
    if guard:
        return guard
    try:
        net_info = detect_local_network()
        res = run_speed_test(net_info.get("gateway"))
        conn = get_db()
        conn.execute("""
            INSERT INTO pruebas_velocidad_red (download_mbps, upload_mbps, ping_internet_ms, ping_local_ms, provider)
            VALUES (?, ?, ?, ?, ?)
        """, (
            res["download_mbps"],
            res["upload_mbps"],
            res["ping_internet_ms"],
            res["ping_local_ms"],
            res["provider"],
        ))
        conn.commit()
        conn.close()
        return jsonify(res)
    except Exception as exc:
        return jsonify(error=str(exc)), 500


@app.route("/api/red/dispositivos", methods=["GET", "POST"])
def api_red_dispositivos():
    guard = _api_admin_guard()
    if guard:
        return guard

    conn = get_db()
    if request.method == "GET":
        items = _consultar_dispositivos_red(
            conn,
            tipo=request.args.get("tipo", ""),
            trabajador_id=request.args.get("trabajador_id", ""),
            salud=request.args.get("salud", ""),
            q=request.args.get("q", ""),
        )
        conn.close()
        return jsonify(dispositivos=items)

    payload = request.get_json(silent=True) or request.form.to_dict()
    try:
        datos = _validar_datos_dispositivo_red(payload, conn)
    except ValueError as err:
        conn.close()
        return jsonify(error=str(err)), 400

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    existente = None
    dispositivo_id = str(payload.get("id") or "").strip()
    if dispositivo_id.isdigit():
        existente = conn.execute("SELECT id FROM dispositivos_red WHERE id = ?", (int(dispositivo_id),)).fetchone()
    if not existente and datos["mac_address"]:
        existente = conn.execute(
            "SELECT id FROM dispositivos_red WHERE mac_address = ?",
            (datos["mac_address"],),
        ).fetchone()
    if not existente and not datos["mac_address"]:
        existente = conn.execute(
            "SELECT id FROM dispositivos_red WHERE ip_address = ? AND (mac_address IS NULL OR mac_address = '')",
            (datos["ip_address"],),
        ).fetchone()

    if existente:
        conn.execute("""
            UPDATE dispositivos_red
            SET ip_address = ?,
                mac_address = ?,
                hostname = ?,
                vendor = ?,
                device_type = ?,
                trabajador_id = ?,
                observaciones = ?,
                last_status = ?,
                last_latency_ms = ?,
                last_packet_loss = ?,
                last_health = ?,
                last_seen_at = COALESCE(last_seen_at, ?),
                updated_at = ?
            WHERE id = ?
        """, (
            datos["ip_address"],
            datos["mac_address"],
            datos["hostname"],
            datos["vendor"],
            datos["device_type"],
            datos["trabajador_id"],
            datos["observaciones"],
            datos["last_status"],
            datos["last_latency_ms"],
            datos["last_packet_loss"],
            datos["last_health"],
            now_str,
            now_str,
            existente["id"],
        ))
        saved_id = existente["id"]
    else:
        cursor = conn.execute("""
            INSERT INTO dispositivos_red (
                mac_address, ip_address, hostname, vendor, device_type,
                trabajador_id, observaciones, last_status, last_latency_ms,
                last_packet_loss, last_health, last_seen_at, created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            datos["mac_address"],
            datos["ip_address"],
            datos["hostname"],
            datos["vendor"],
            datos["device_type"],
            datos["trabajador_id"],
            datos["observaciones"],
            datos["last_status"],
            datos["last_latency_ms"],
            datos["last_packet_loss"],
            datos["last_health"],
            now_str,
            now_str,
            now_str,
        ))
        saved_id = cursor.lastrowid

    conn.commit()
    items = _consultar_dispositivos_red(conn)
    conn.close()
    return jsonify(ok=True, id=saved_id, dispositivos=items)


@app.route("/api/red/dispositivos/<int:dispositivo_id>/editar", methods=["POST"])
def api_red_dispositivo_editar(dispositivo_id):
    guard = _api_admin_guard()
    if guard:
        return guard

    conn = get_db()
    existente = conn.execute("SELECT * FROM dispositivos_red WHERE id = ?", (dispositivo_id,)).fetchone()
    if not existente:
        conn.close()
        return jsonify(error="El dispositivo no existe."), 404

    payload = request.get_json(silent=True) or request.form.to_dict()
    try:
        datos = _validar_datos_dispositivo_red(payload, conn)
    except ValueError as err:
        conn.close()
        return jsonify(error=str(err)), 400

    if datos["mac_address"]:
        duplicado = conn.execute(
            "SELECT id FROM dispositivos_red WHERE mac_address = ? AND id != ?",
            (datos["mac_address"], dispositivo_id),
        ).fetchone()
        if duplicado:
            conn.close()
            return jsonify(error="Ya existe otro equipo registrado con esa dirección MAC."), 400

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn.execute("""
        UPDATE dispositivos_red
        SET ip_address = ?,
            mac_address = ?,
            hostname = ?,
            vendor = ?,
            device_type = ?,
            trabajador_id = ?,
            observaciones = ?,
            updated_at = ?
        WHERE id = ?
    """, (
        datos["ip_address"],
        datos["mac_address"],
        datos["hostname"],
        datos["vendor"],
        datos["device_type"],
        datos["trabajador_id"],
        datos["observaciones"],
        now_str,
        dispositivo_id,
    ))
    conn.commit()
    items = _consultar_dispositivos_red(conn)
    conn.close()
    return jsonify(ok=True, id=dispositivo_id, dispositivos=items)


@app.route("/api/red/dispositivos/<int:dispositivo_id>/eliminar", methods=["POST"])
def api_red_dispositivo_eliminar(dispositivo_id):
    guard = _api_admin_guard()
    if guard:
        return guard

    conn = get_db()
    existente = conn.execute("SELECT id FROM dispositivos_red WHERE id = ?", (dispositivo_id,)).fetchone()
    if not existente:
        conn.close()
        return jsonify(error="El dispositivo no existe."), 404

    conn.execute("DELETE FROM dispositivos_red WHERE id = ?", (dispositivo_id,))
    conn.commit()
    items = _consultar_dispositivos_red(conn)
    conn.close()
    return jsonify(ok=True, dispositivos=items)


def _obtener_datos_reporte_red():
    conn = get_db()
    dispositivos = _consultar_dispositivos_red(
        conn,
        tipo=request.args.get("tipo", ""),
        trabajador_id=request.args.get("trabajador_id", ""),
        salud=request.args.get("salud", ""),
        q=request.args.get("q", ""),
    )
    conn.close()
    try:
        net_info = detect_local_network()
    except Exception:
        net_info = {"local_ip": "-", "cidr": "-", "gateway": "-"}
    return dispositivos, net_info


@app.route("/red/reporte/excel")
@admin_required
def reporte_red_excel():
    dispositivos, net_info = _obtener_datos_reporte_red()
    titulo_red_excel = "REPORTE DE EQUIPOS CONECTADOS EN RED LOCAL - SISGEMOSI UT APURÍMAC"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Inventario de Red"

    headers = [
        "N°", "IP", "MAC", "HOST / NOMBRE", "FABRICANTE", "TIPO DE EQUIPO",
        "TRABAJADOR ASIGNADO", "DNI", "CARGO", "LATENCIA (ms)", "PÉRDIDA (%)",
        "SALUD DE RED", "OBSERVACIONES"
    ]
    row_offset = agregar_encabezado_pae_excel(ws, len(headers))
    r_title = row_offset + 1
    r_sub = row_offset + 2
    r_head = row_offset + 3

    ws.merge_cells(start_row=r_title, start_column=1, end_row=r_title, end_column=len(headers))
    ws.cell(row=r_title, column=1, value=titulo_red_excel)
    ws.cell(row=r_title, column=1).font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    ws.cell(row=r_title, column=1).fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    ws.cell(row=r_title, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[r_title].height = 28

    ws.merge_cells(start_row=r_sub, start_column=1, end_row=r_sub, end_column=len(headers))
    ws.cell(
        row=r_sub,
        column=1,
        value=(
            f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  "
            f"Red: {net_info.get('cidr', '-')}  |  Gateway: {net_info.get('gateway', '-')}  |  "
            f"Total equipos: {len(dispositivos)}"
        ),
    )
    ws.cell(row=r_sub, column=1).font = Font(name="Calibri", size=10, italic=True, color="1F4E79")
    ws.cell(row=r_sub, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[r_sub].height = 20

    header_fill = PatternFill(start_color="244062", end_color="244062", fill_type="solid")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    for col_num, h_txt in enumerate(headers, start=1):
        cell = ws.cell(row=r_head, column=col_num, value=h_txt)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws.row_dimensions[r_head].height = 24

    cur_row = r_head + 1
    for idx, d in enumerate(dispositivos, start=1):
        lat = f"{d['last_latency_ms']} ms" if d.get("last_latency_ms") is not None else "Bloqueado"
        loss = "N/A" if d.get("last_health") == "firewall" else f"{d.get('last_packet_loss', 0)}%"
        row_data = [
            idx,
            d.get("ip_address") or "-",
            d.get("mac_address") or "Sin MAC",
            d.get("hostname") or "Sin nombre",
            d.get("vendor") or "Red Local",
            d.get("device_type") or "Por revisar",
            d.get("trabajador_nombre") or "Sin asignar",
            d.get("trabajador_dni") or "-",
            d.get("trabajador_cargo") or "-",
            lat,
            loss,
            _salud_etiqueta(d.get("last_health")),
            d.get("observaciones") or "-",
        ]
        for col_num, val in enumerate(row_data, start=1):
            c = ws.cell(row=cur_row, column=col_num, value=val)
            c.border = thin_border
            c.alignment = Alignment(
                horizontal="center" if col_num in (1, 2, 3, 6, 8, 10, 11, 12) else "left",
                vertical="center",
            )
        cur_row += 1

    for col in ws.columns:
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        max_len = max(len(str(cell.value or "")) for cell in col[r_head - 1:cur_row]) if cur_row >= r_head else 12
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 42)

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    filename = f"Inventario_Red_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(
        buffer,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/red/reporte/pdf")
@admin_required
def reporte_red_pdf():
    dispositivos, net_info = _obtener_datos_reporte_red()
    titulo_red_pdf = "REPORTE DE EQUIPOS CONECTADOS EN RED LOCAL - SISGEMOSI UT APURÍMAC"

    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=landscape(A4),
        leftMargin=24,
        rightMargin=24,
        topMargin=24,
        bottomMargin=24,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "RedTitle",
        parent=styles["Heading1"],
        fontSize=14,
        leading=17,
        textColor=colors.HexColor("#1F4E79"),
        spaceAfter=4,
    )
    sub_style = ParagraphStyle(
        "RedSub",
        parent=styles["Normal"],
        fontSize=8.5,
        leading=11,
        textColor=colors.HexColor("#475569"),
        spaceAfter=10,
    )
    cell_style = ParagraphStyle(
        "RedCell",
        parent=styles["Normal"],
        fontSize=7.5,
        leading=9.5,
    )
    header_cell_style = ParagraphStyle(
        "RedHeaderCell",
        parent=styles["Normal"],
        fontSize=7.5,
        leading=9.5,
        textColor=colors.white,
        fontName="Helvetica-Bold",
    )

    usable_w = landscape(A4)[0] - 48
    story = []
    agregar_encabezado_pae_pdf(story, usable_w)
    story.extend([
        Paragraph(escape_xml(titulo_red_pdf), title_style),
        Paragraph(
            f"Fecha: {datetime.now().strftime('%d/%m/%Y %H:%M')} | "
            f"Subred: {escape_xml(str(net_info.get('cidr', '-')))} | "
            f"Puerta de enlace: {escape_xml(str(net_info.get('gateway', '-')))} | "
            f"Total equipos: {len(dispositivos)}",
            sub_style,
        ),
    ])

    headers = [
        "N°", "IP", "MAC", "Host / Equipo", "Tipo", "Trabajador Asignado",
        "Cargo", "Latencia", "Salud", "Observaciones"
    ]
    data = [[Paragraph(h, header_cell_style) for h in headers]]
    for idx, d in enumerate(dispositivos, start=1):
        lat = f"{d['last_latency_ms']} ms" if d.get("last_latency_ms") is not None else "Bloq."
        data.append([
            Paragraph(str(idx), cell_style),
            Paragraph(escape_xml(d.get("ip_address") or "-"), cell_style),
            Paragraph(escape_xml(d.get("mac_address") or "Sin MAC"), cell_style),
            Paragraph(escape_xml(f"{d.get('hostname') or 'Sin nombre'} ({d.get('vendor') or 'Red Local'})"), cell_style),
            Paragraph(escape_xml(d.get("device_type") or "Por revisar"), cell_style),
            Paragraph(escape_xml(d.get("trabajador_nombre") or "Sin asignar"), cell_style),
            Paragraph(escape_xml(d.get("trabajador_cargo") or "-"), cell_style),
            Paragraph(escape_xml(lat), cell_style),
            Paragraph(escape_xml(_salud_etiqueta(d.get("last_health"))), cell_style),
            Paragraph(escape_xml(d.get("observaciones") or "-"), cell_style),
        ])

    col_widths = [24, 68, 86, 115, 58, 128, 95, 48, 76, 95]
    table = Table(data, colWidths=col_widths, repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(table)
    doc.build(story)
    buffer.seek(0)

    filename = f"Inventario_Red_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype="application/pdf")


def _cargar_fuente_pil(size, bold=False):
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


@app.route("/red/reporte/jpg")
@admin_required
def reporte_red_jpg():
    dispositivos, net_info = _obtener_datos_reporte_red()

    width = 1680
    banner_h = altura_encabezado_pae_jpg(width)
    header_h = 130
    table_head_h = 42
    row_h = 36
    footer_h = 38
    rows_count = max(1, len(dispositivos))
    height = banner_h + header_h + table_head_h + (rows_count * row_h) + footer_h

    img = Image.new("RGB", (width, height), (248, 250, 252))
    draw = ImageDraw.Draw(img)
    pegar_encabezado_pae_jpg(img, width)

    font_title = _cargar_fuente_pil(24, bold=True)
    font_sub = _cargar_fuente_pil(15, bold=False)
    font_head = _cargar_fuente_pil(14, bold=True)
    font_cell = _cargar_fuente_pil(13, bold=False)

    # Encabezado institucional
    titulo_red_jpg = "REPORTE DE INVENTARIO DE RED LOCAL - SISGEMOSI UT APURIMAC"
    draw.rectangle([(0, banner_h), (width, banner_h + 88)], fill=(31, 78, 121))
    draw.text((28, banner_h + 14), titulo_red_jpg, fill=(255, 255, 255), font=font_title)
    draw.text(
        (28, banner_h + 50),
        f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}   |   Subred: {net_info.get('cidr', '-')}   |   "
        f"Gateway: {net_info.get('gateway', '-')}   |   Total equipos: {len(dispositivos)}",
        fill=(219, 234, 254),
        font=font_sub,
    )

    asignados = sum(1 for d in dispositivos if d.get("trabajador_id"))
    laptops = sum(1 for d in dispositivos if d.get("device_type") == "Laptop")
    celulares = sum(1 for d in dispositivos if d.get("device_type") == "Celular")
    draw.rectangle([(0, banner_h + 88), (width, banner_h + header_h)], fill=(226, 232, 240))
    draw.text(
        (28, banner_h + 100),
        f"Resumen:  {len(dispositivos)} Equipos registrados   |   {asignados} Asignados a personal   |   "
        f"{laptops} Laptops   |   {celulares} Celulares",
        fill=(15, 23, 42),
        font=font_head,
    )

    cols = [
        ("N°", 50),
        ("IP", 145),
        ("MAC", 170),
        ("HOST / EQUIPO", 255),
        ("TIPO", 115),
        ("TRABAJADOR ASIGNADO", 315),
        ("CARGO", 220),
        ("LATENCIA", 100),
        ("SALUD", 155),
        ("OBSERVACIONES", 155),
    ]

    y = banner_h + header_h
    draw.rectangle([(0, y), (width, y + table_head_h)], fill=(36, 64, 98))
    x = 12
    for label, col_w in cols:
        draw.text((x + 6, y + 12), label, fill=(255, 255, 255), font=font_head)
        x += col_w

    y += table_head_h
    if not dispositivos:
        draw.text((28, y + 10), "No hay dispositivos registrados con los filtros seleccionados.", fill=(100, 116, 139), font=font_cell)
        y += row_h
    else:
        for idx, d in enumerate(dispositivos, start=1):
            bg = (255, 255, 255) if idx % 2 == 1 else (241, 245, 249)
            draw.rectangle([(0, y), (width, y + row_h)], fill=bg)
            draw.line([(0, y + row_h - 1), (width, y + row_h - 1)], fill=(203, 213, 225), width=1)

            lat = f"{d['last_latency_ms']} ms" if d.get("last_latency_ms") is not None else "Bloq."
            vals = [
                str(idx),
                d.get("ip_address") or "-",
                d.get("mac_address") or "Sin MAC",
                (d.get("hostname") or "Sin nombre")[:30],
                d.get("device_type") or "Por revisar",
                (d.get("trabajador_nombre") or "Sin asignar")[:36],
                (d.get("trabajador_cargo") or "-")[:25],
                lat,
                _salud_etiqueta(d.get("last_health")),
                (d.get("observaciones") or "-")[:18],
            ]
            x = 12
            for val, (_, col_w) in zip(vals, cols):
                draw.text((x + 6, y + 9), str(val), fill=(30, 41, 59), font=font_cell)
                x += col_w
            y += row_h

    draw.text((28, height - 26), "SISGEMOSI - Unidad Territorial Apurímac - PAE", fill=(100, 116, 139), font=font_sub)

    buffer = BytesIO()
    img.save(buffer, format="JPEG", quality=95)
    buffer.seek(0)
    filename = f"Inventario_Red_{datetime.now().strftime('%Y%m%d_%H%M%S')}.jpg"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype="image/jpeg")


@app.route("/api/exportar-tabla/<formato>", methods=["POST"])
@login_required
def exportar_tabla_filtrada(formato):
    formato = (formato or "").strip().lower()
    if formato not in ("pdf", "jpg", "excel"):
        return jsonify(error="Formato no soportado. Use 'pdf', 'jpg' o 'excel'."), 400

    payload = request.get_json(silent=True) or {}
    titulo_origen = str(payload.get("titulo") or "REPORTE FILTRADO - SISGEMOSI").strip()[:140]
    subtitulo = str(payload.get("subtitulo") or "").strip()[:220]
    headers = [str(h).strip() for h in (payload.get("headers") or []) if str(h).strip()]
    rows = payload.get("rows") or []
    titulo = titulo_origen
    prefijo_archivo = "Reporte_Filtrado"

    if not headers:
        return jsonify(error="No se recibieron columnas para exportar."), 400
    if not rows:
        return jsonify(error="No hay filas visibles para exportar con el filtro actual."), 400

    fecha_txt = datetime.now().strftime("%d/%m/%Y %H:%M")
    sub_completo = f"Generado: {fecha_txt}  |  Registros: {len(rows)}"
    if subtitulo:
        sub_completo += f"  |  {subtitulo}"

    if formato == "excel":
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Reporte Filtrado"
        row_offset = agregar_encabezado_pae_excel(ws, len(headers))
        r_title = row_offset + 1
        r_sub = row_offset + 2
        r_head = row_offset + 3

        ws.merge_cells(start_row=r_title, start_column=1, end_row=r_title, end_column=len(headers))
        title_cell = ws.cell(row=r_title, column=1, value=titulo)
        title_cell.data_type = "s"
        title_cell.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        title_cell.fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        title_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[r_title].height = 26

        ws.merge_cells(start_row=r_sub, start_column=1, end_row=r_sub, end_column=len(headers))
        subtitle_cell = ws.cell(row=r_sub, column=1, value=sub_completo)
        subtitle_cell.data_type = "s"
        subtitle_cell.font = Font(name="Calibri", size=10, italic=True, color="1F4E79")
        subtitle_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        header_fill = PatternFill(start_color="244062", end_color="244062", fill_type="solid")
        header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        thin_border = Border(
            left=Side(style="thin", color="CBD5E1"),
            right=Side(style="thin", color="CBD5E1"),
            top=Side(style="thin", color="CBD5E1"),
            bottom=Side(style="thin", color="CBD5E1"),
        )
        for col_num, header in enumerate(headers, start=1):
            cell = ws.cell(row=r_head, column=col_num, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border
        ws.row_dimensions[r_head].height = 28

        cur_row = r_head + 1
        for row in rows:
            for col_num in range(1, len(headers) + 1):
                value = str(row[col_num - 1] if col_num - 1 < len(row) else "")
                cell = ws.cell(row=cur_row, column=col_num, value=value)
                cell.data_type = "s"
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            cur_row += 1

        ws.freeze_panes = ws.cell(row=r_head + 1, column=1)
        ws.auto_filter.ref = f"A{r_head}:{openpyxl.utils.get_column_letter(len(headers))}{cur_row - 1}"

        for col in ws.columns:
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            max_len = max(len(str(cell.value or "")) for cell in col[:cur_row])
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 42)

        buffer = BytesIO()
        wb.save(buffer)
        buffer.seek(0)
        return send_file(
            buffer,
            as_attachment=True,
            download_name=f"{prefijo_archivo}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    if formato == "pdf":
        buffer = BytesIO()
        doc = SimpleDocTemplate(
            buffer,
            pagesize=landscape(A4),
            leftMargin=22,
            rightMargin=22,
            topMargin=18,
            bottomMargin=20,
        )
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle(
            "GenTitle", parent=styles["Heading1"], fontSize=12, leading=15,
            textColor=colors.HexColor("#1F4E79"), spaceAfter=4,
        )
        sub_style = ParagraphStyle(
            "GenSub", parent=styles["Normal"], fontSize=8.5, leading=11,
            textColor=colors.HexColor("#475569"), spaceAfter=10,
        )
        head_style = ParagraphStyle(
            "GenHead", parent=styles["Normal"], fontSize=7.5, leading=9.5,
            textColor=colors.white, fontName="Helvetica-Bold",
        )
        cell_style = ParagraphStyle(
            "GenCell", parent=styles["Normal"], fontSize=7.5, leading=9.5,
        )

        data = [[Paragraph(escape_xml(h), head_style) for h in headers]]
        for row in rows:
            fila_limpia = [
                Paragraph(escape_xml(str(row[i] if i < len(row) else "")), cell_style)
                for i in range(len(headers))
            ]
            data.append(fila_limpia)

        usable_w = landscape(A4)[0] - 44
        pesos = []
        for idx, h in enumerate(headers):
            hl = h.lower()
            if idx == 0 and hl in ("n°", "nº", "#", "id"):
                pesos.append(0.45)
            elif any(k in hl for k in ("fecha", "dni", "estado", "control", "prioridad", "latencia", "salud")):
                pesos.append(0.85)
            else:
                pesos.append(1.35)
        total_peso = sum(pesos) or 1
        col_widths = [round((p / total_peso) * usable_w, 1) for p in pesos]

        table = Table(data, colWidths=col_widths, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E79")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]))
        story = []
        agregar_encabezado_pae_pdf(story, usable_w)
        story.extend([
            Paragraph(escape_xml(titulo), title_style),
            Paragraph(escape_xml(sub_completo), sub_style),
            table,
        ])
        doc.build(story)
        buffer.seek(0)
        return send_file(
            buffer,
            as_attachment=True,
            download_name=f"{prefijo_archivo}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf",
            mimetype="application/pdf",
        )

    # Formato JPG
    num_cols = len(headers)
    width = max(1400, min(2200, 180 * num_cols))
    banner_h = altura_encabezado_pae_jpg(width)
    header_h = 92
    table_head_h = 40
    row_h = 36
    footer_h = 36
    height = banner_h + header_h + table_head_h + (len(rows) * row_h) + footer_h

    img = Image.new("RGB", (width, height), (248, 250, 252))
    draw = ImageDraw.Draw(img)
    pegar_encabezado_pae_jpg(img, width)
    font_title = _cargar_fuente_pil(22, bold=True)
    font_sub = _cargar_fuente_pil(14, bold=False)
    font_head = _cargar_fuente_pil(13, bold=True)
    font_cell = _cargar_fuente_pil(12, bold=False)

    draw.rectangle([(0, banner_h), (width, banner_h + header_h)], fill=(31, 78, 121))
    draw.text((24, banner_h + 14), titulo[:95], fill=(255, 255, 255), font=font_title)
    draw.text((24, banner_h + 52), sub_completo[:140], fill=(219, 234, 254), font=font_sub)

    pesos = []
    for idx, h in enumerate(headers):
        hl = h.lower()
        if idx == 0 and hl in ("n°", "nº", "#", "id"):
            pesos.append(0.42)
        elif any(k in hl for k in ("fecha", "dni", "estado", "control", "prioridad")):
            pesos.append(0.85)
        else:
            pesos.append(1.3)
    total_peso = sum(pesos) or 1
    usable_w = width - 24
    col_widths = [int((p / total_peso) * usable_w) for p in pesos]

    y = banner_h + header_h
    draw.rectangle([(0, y), (width, y + table_head_h)], fill=(36, 64, 98))
    x = 12
    for h, cw in zip(headers, col_widths):
        max_chars = max(4, int((cw - 10) / 8))
        draw.text((x + 6, y + 11), h[:max_chars], fill=(255, 255, 255), font=font_head)
        x += cw

    y += table_head_h
    for r_idx, row in enumerate(rows, start=1):
        bg = (255, 255, 255) if r_idx % 2 == 1 else (241, 245, 249)
        draw.rectangle([(0, y), (width, y + row_h)], fill=bg)
        draw.line([(0, y + row_h - 1), (width, y + row_h - 1)], fill=(203, 213, 225), width=1)
        x = 12
        for c_idx, cw in enumerate(col_widths):
            val = str(row[c_idx] if c_idx < len(row) else "").strip()
            max_chars = max(4, int((cw - 10) / 7))
            if len(val) > max_chars:
                val = val[:max_chars - 1] + "…"
            draw.text((x + 6, y + 9), val, fill=(30, 41, 59), font=font_cell)
            x += cw
        y += row_h

    draw.text((24, height - 26), "SISGEMOSI - Unidad Territorial Apurímac - PAE", fill=(100, 116, 139), font=font_sub)

    buffer = BytesIO()
    img.save(buffer, format="JPEG", quality=95)
    buffer.seek(0)
    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"{prefijo_archivo}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.jpg",
        mimetype="image/jpeg",
    )


# ════════════════════════════════════════════════════════════
# MÓDULO: SUPERVISIÓN DE INVENTARIO (CHECKLIST MÓVIL + SYNC CAD)
# ════════════════════════════════════════════════════════════

def _obtener_pisos_y_ambientes_cad(conn):
    """Lee pisos y oficinas configurados en Bienes Patrimoniales CAD."""
    pisos_default = [
        {"number": 1, "label": "Piso 1 - Recepción, Mesa de Partes & Almacén"},
        {"number": 2, "label": "Piso 2 - Asesoría Legal, Administración & Supervisión"},
        {"number": 3, "label": "Piso 3 - Dirección / JUT, Coordinación Técnica & Sistemas"},
        {"number": 4, "label": "Piso 4 - ALMACÉN UTI"},
        {"number": 5, "label": "Piso 5 - COCHERA"},
        {"number": 6, "label": "Piso 6 - Auditorio Institucional & Archivo Central"},
    ]
    rooms_by_floor = {}
    estado_cad = _leer_estado_bienes_patrimoniales(conn)
    if estado_cad and isinstance(estado_cad.get("state"), dict):
        state = estado_cad["state"]
        if state.get("floors"):
            pisos_default = state["floors"]
        raw_rooms = state.get("rooms") or {}
        if isinstance(raw_rooms, dict):
            for floor_key, room_list in raw_rooms.items():
                if not isinstance(room_list, list):
                    continue
                rooms_by_floor[str(floor_key)] = [
                    {
                        "name": (r.get("name") or r.get("label") or "").strip(),
                        "x": float(r.get("x") or 80),
                        "y": float(r.get("y") or 80),
                    }
                    for r in room_list
                    if (r.get("name") or r.get("label") or "").strip()
                ]
    return pisos_default, rooms_by_floor


def _coordenadas_cad_para_ambiente(conn, piso, ambiente):
    """Calcula coordenadas dentro del ambiente elegido en el plano CAD."""
    _, rooms_by_floor = _obtener_pisos_y_ambientes_cad(conn)
    rooms = rooms_by_floor.get(str(piso), [])
    base_x, base_y = 120.0, 120.0
    amb_norm = normalizar_texto_busqueda(ambiente)
    for room in rooms:
        if normalizar_texto_busqueda(room["name"]) == amb_norm:
            base_x = room["x"] + 35.0
            base_y = room["y"] + 45.0
            break

    existentes = conn.execute(
        "SELECT COUNT(*) FROM bienes_patrimoniales_ubicaciones WHERE piso = ? AND ambiente = ? AND en_plano = 1",
        (piso, ambiente),
    ).fetchone()[0]
    offset_x = (existentes % 5) * 42.0
    offset_y = (existentes // 5) * 42.0
    return base_x + offset_x, base_y + offset_y


def _es_equipo_laptop_o_cpu(tipo_equipo, descripcion):
    texto = unicodedata.normalize(
        "NFKD",
        f"{tipo_equipo or ''} {descripcion or ''}",
    ).encode("ascii", "ignore").decode("ascii").upper()
    return bool(
        re.search(r"\bLAPTOP\b|\bCPU\b|UNIDAD\s+CENTRAL\s+DE\s+PROCESO", texto)
    )


def _sincronizar_supervision_sistemas_operativos(
    conn, equipo, trabajador_id, piso, ambiente, observaciones, datos_so
):
    existente = conn.execute(
        """
        SELECT * FROM registro_sistemas_operativos
        WHERE equipo_id = ?
        ORDER BY id DESC LIMIT 1
        """,
        (equipo["id"],),
    ).fetchone()
    trabajador = None
    if trabajador_id:
        trabajador = conn.execute(
            """
            SELECT id, dni, nombres, apellido_paterno, apellido_materno, cargo
            FROM trabajadores WHERE id = ?
            """,
            (trabajador_id,),
        ).fetchone()

    responsable = "Sin responsable asignado"
    dni = ""
    cargo = ""
    if trabajador:
        apellidos = " ".join(
            str(trabajador[campo] or "").strip()
            for campo in ("apellido_paterno", "apellido_materno")
            if str(trabajador[campo] or "").strip()
        )
        nombres = str(trabajador["nombres"] or "").strip()
        responsable = f"{nombres} {apellidos}".strip()
        dni = str(trabajador["dni"] or "")
        cargo = str(trabajador["cargo"] or "")

    tipo_equipo = f"{equipo['tipo_equipo'] or ''} {equipo['descripcion'] or ''}".upper()
    tipo_so = "LAPTOP" if "LAPTOP" in tipo_equipo else "PC ESCRITORIO"
    sistema_operativo = datos_so["sistema_operativo"] or (
        existente["sistema_operativo"] if existente else "No verificado"
    )
    version_office = datos_so["version_office"] or (
        existente["version_office"] if existente else "No verificado"
    )
    ip_address = datos_so["ip_address"] or (
        existente["ip_address"] if existente else ""
    )
    nombre_equipo = datos_so["nombre_equipo"] or (
        existente["nombre_equipo"] if existente else ""
    )

    observaciones_so = str(existente["observaciones"] or "") if existente else ""
    if observaciones and observaciones not in observaciones_so:
        observaciones_so = (
            f"{observaciones_so}\n{observaciones}" if observaciones_so else observaciones
        )
    ubicacion = f"Piso {piso} - {ambiente}"
    valores = (
        trabajador_id,
        responsable,
        dni,
        cargo,
        ubicacion,
        equipo["id"],
        tipo_so,
        equipo["codigo_margesi"] or equipo["codigo_interno"] or "",
        equipo["marca"] or "",
        equipo["modelo"] or "",
        equipo["serie_medidas"] or equipo["numero_serie"] or "",
        nombre_equipo,
        sistema_operativo,
        version_office,
        ip_address,
        date.today().isoformat(),
        observaciones_so,
    )

    if existente:
        conn.execute(
            """
            UPDATE registro_sistemas_operativos SET
                trabajador_id=?, responsable_nombre=?, responsable_dni=?, responsable_cargo=?,
                sede_ubicacion=?, equipo_id=?, origen_equipo='INSTITUCIONAL', tipo_equipo=?,
                codigo_patrimonial=?, marca=?, modelo=?, numero_serie=?, nombre_equipo=?,
                sistema_operativo=?, version_office=?, ip_address=?, fecha_verificacion=?,
                observaciones=?, updated_at=CURRENT_TIMESTAMP
            WHERE id=?
            """,
            (*valores, existente["id"]),
        )
    else:
        conn.execute(
            """
            INSERT INTO registro_sistemas_operativos (
                trabajador_id, responsable_nombre, responsable_dni, responsable_cargo,
                sede_ubicacion, equipo_id, origen_equipo, tipo_equipo, codigo_patrimonial,
                marca, modelo, numero_serie, nombre_equipo, sistema_operativo,
                version_office, ip_address, fecha_verificacion, observaciones,
                usuario_registro_id
            ) VALUES (?, ?, ?, ?, ?, ?, 'INSTITUCIONAL', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (*valores, session.get("usuario_id")),
        )


def _consultar_supervision_inventario(conn, categoria="INFORMATICOS"):
    """Consulta el detalle y resúmenes del submódulo Supervisión de Inventario."""
    ensure_so_schema(conn)
    rows = conn.execute(
        """
        SELECT v.*,
               COALESCE(e.tipo_equipo, '') AS tipo_equipo,
               COALESCE(so.ip_address, '') AS ip_address,
               COALESCE(so.nombre_equipo, '') AS nombre_equipo,
               COALESCE(so.sistema_operativo, '') AS sistema_operativo,
               COALESCE(so.version_office, '') AS version_office
        FROM vw_supervision_inventario_detalle v
        JOIN equipos e ON e.id = v.equipo_id
        LEFT JOIN registro_sistemas_operativos so
            ON so.id = (
                SELECT MAX(so_latest.id)
                FROM registro_sistemas_operativos so_latest
                WHERE so_latest.equipo_id = v.equipo_id
            )
        WHERE v.categoria = ?
        ORDER BY v.denominacion ASC, v.codigo_margesi ASC
        """,
        (categoria,),
    ).fetchall()
    items = [dict(r) for r in rows]

    resumen_denom_map = {}
    resumen_piso_map = {}
    totales = {"total": 0, "si_existe": 0, "no_existe": 0, "pendiente": 0, "en_cad": 0}

    for item in items:
        denom = item["denominacion"] or "SIN DENOMINACIÓN"
        estado = item["estado_existencia"] or "PENDIENTE"
        piso = int(item["piso"] or 1)
        en_cad = 1 if item["en_plano_cad"] else 0

        totales["total"] += 1
        totales["en_cad"] += en_cad
        if estado == "SI EXISTE":
            totales["si_existe"] += 1
        elif estado == "NO EXISTE":
            totales["no_existe"] += 1
        else:
            totales["pendiente"] += 1

        d_bucket = resumen_denom_map.setdefault(
            denom,
            {"denominacion": denom, "total": 0, "si_existe": 0, "no_existe": 0, "pendiente": 0, "en_cad": 0},
        )
        d_bucket["total"] += 1
        d_bucket["en_cad"] += en_cad
        if estado == "SI EXISTE":
            d_bucket["si_existe"] += 1
        elif estado == "NO EXISTE":
            d_bucket["no_existe"] += 1
        else:
            d_bucket["pendiente"] += 1

        p_bucket = resumen_piso_map.setdefault(
            piso,
            {"piso": piso, "total": 0, "si_existe": 0, "no_existe": 0, "pendiente": 0},
        )
        p_bucket["total"] += 1
        if estado == "SI EXISTE":
            p_bucket["si_existe"] += 1
        elif estado == "NO EXISTE":
            p_bucket["no_existe"] += 1
        else:
            p_bucket["pendiente"] += 1

    resumen_denominaciones = sorted(resumen_denom_map.values(), key=lambda x: x["denominacion"])
    resumen_pisos = sorted(resumen_piso_map.values(), key=lambda x: x["piso"])
    return items, resumen_denominaciones, resumen_pisos, totales


@app.route("/supervision-inventario")
@permiso_requerido("bienes_patrimoniales", "ver")
@login_required
def supervision_inventario():
    categoria = (request.args.get("categoria") or "INFORMATICOS").strip().upper()
    if categoria not in ("INFORMATICOS", "MOBILIARIO", "MOVILES", "TOKENS"):
        categoria = "INFORMATICOS"

    conn = get_db()
    items, resumen_denominaciones, resumen_pisos, totales = _consultar_supervision_inventario(conn, categoria)
    floors, rooms_by_floor = _obtener_pisos_y_ambientes_cad(conn)
    trabajadores = conn.execute(
        """
        SELECT id, dni, nombres, apellido_paterno, apellido_materno, cargo
        FROM trabajadores
        WHERE activo = 1
        ORDER BY apellido_paterno ASC, apellido_materno ASC, nombres ASC
        """
    ).fetchall()
    conn.close()

    return render_template(
        "supervision_inventario.html",
        categoria=categoria,
        items=items,
        resumen_denominaciones=resumen_denominaciones,
        resumen_pisos=resumen_pisos,
        totales=totales,
        floors=floors,
        rooms_by_floor=rooms_by_floor,
        trabajadores=trabajadores,
        sistemas_operativos=SISTEMAS_OPERATIVOS,
        versiones_office=VERSIONES_OFFICE,
        puede_modificar=usuario_tiene_permiso("bienes_patrimoniales", "modificar"),
    )


@app.route("/api/equipos/cambiar-categoria", methods=["POST"])
@login_required
def api_equipos_cambiar_categoria():
    """Permite reasignar un equipo a otra categoría (ej. MOBILIARIO -> INFORMATICOS)."""
    if not (usuario_tiene_permiso("prestamos", "modificar") or usuario_tiene_permiso("bienes_patrimoniales", "modificar")):
        return jsonify(error="No tiene permiso para cambiar la categoría del equipo."), 403

    payload = request.get_json(silent=True) or {}
    equipo_id_raw = str(payload.get("equipo_id") or "").strip()
    nueva_cat = str(payload.get("nueva_categoria") or "").strip().upper()
    if not equipo_id_raw.isdigit():
        return jsonify(error="Equipo no válido."), 400
    if nueva_cat not in ("INFORMATICOS", "MOBILIARIO", "MOVILES", "TOKENS"):
        return jsonify(error="Categoría destino no válida."), 400

    equipo_id = int(equipo_id_raw)
    conn = get_db()
    try:
        eq = conn.execute("SELECT id, categoria FROM equipos WHERE id = ?", (equipo_id,)).fetchone()
        if not eq:
            return jsonify(error="El equipo no existe."), 404
        conn.execute("UPDATE equipos SET categoria = ? WHERE id = ?", (nueva_cat, equipo_id))
        conn.execute("UPDATE supervision_inventario SET categoria = ? WHERE equipo_id = ?", (nueva_cat, equipo_id))
        conn.commit()

        item = conn.execute(
            "SELECT * FROM vw_supervision_inventario_detalle WHERE equipo_id = ?",
            (equipo_id,),
        ).fetchone()
        return jsonify(ok=True, item=dict(item) if item else None)
    finally:
        conn.close()


@app.route("/api/supervision-inventario/registrar", methods=["POST"])
@login_required
def api_supervision_inventario_registrar():
    if not usuario_tiene_permiso("bienes_patrimoniales", "modificar"):
        return jsonify(error="No tiene permiso para registrar supervisión de inventario."), 403

    payload = request.get_json(silent=True) or {}
    equipo_id_raw = str(payload.get("equipo_id") or "").strip()
    if not equipo_id_raw.isdigit():
        return jsonify(error="Equipo no válido."), 400
    equipo_id = int(equipo_id_raw)

    estado_existencia = str(payload.get("estado_existencia") or "SI EXISTE").strip().upper()
    if estado_existencia not in ("PENDIENTE", "SI EXISTE", "NO EXISTE"):
        return jsonify(error="Estado de existencia no válido."), 400

    try:
        piso = max(1, int(payload.get("piso") or 1))
    except (TypeError, ValueError):
        return jsonify(error="El piso debe ser numérico."), 400

    ambiente = str(payload.get("ambiente") or "").strip()
    if estado_existencia == "SI EXISTE" and not ambiente:
        ambiente = f"Piso {piso}"
    elif estado_existencia == "NO EXISTE":
        ambiente = "NO UBICADO (NO EXISTE)"

    estado_conservacion = str(payload.get("estado_conservacion") or "BUENO").strip().upper()
    if estado_conservacion not in ("BUENO", "REGULAR", "MALO"):
        estado_conservacion = "BUENO"

    observaciones = str(payload.get("observaciones") or "").strip()
    trabajador_id_raw = str(payload.get("trabajador_id") or "").strip()
    trabajador_id = None

    conn = get_db()
    try:
        equipo = conn.execute("SELECT * FROM equipos WHERE id = ?", (equipo_id,)).fetchone()
        if not equipo:
            return jsonify(error="El equipo no existe en el inventario."), 404

        if trabajador_id_raw:
            if not trabajador_id_raw.isdigit():
                return jsonify(error="Trabajador responsable no válido."), 400
            trabajador_id = int(trabajador_id_raw)
            trab = conn.execute("SELECT id FROM trabajadores WHERE id = ? AND activo = 1", (trabajador_id,)).fetchone()
            if not trab:
                return jsonify(error="El trabajador seleccionado no existe o está inactivo."), 400

        datos_so = None
        if estado_existencia == "SI EXISTE" and _es_equipo_laptop_o_cpu(
            equipo["tipo_equipo"], equipo["descripcion"]
        ):
            sistema_operativo = str(payload.get("sistema_operativo") or "").strip()
            version_office = str(payload.get("version_office") or "").strip()
            ip_address = str(payload.get("ip_address") or "").strip()
            nombre_equipo = str(payload.get("nombre_equipo") or "").strip()
            if sistema_operativo and sistema_operativo not in SISTEMAS_OPERATIVOS:
                return jsonify(error="Sistema operativo no válido."), 400
            if version_office and version_office not in VERSIONES_OFFICE:
                return jsonify(error="Versión de Office no válida."), 400
            if ip_address:
                try:
                    ip_address = str(ipaddress.ip_address(ip_address))
                except ValueError:
                    return jsonify(error="La dirección IP no es válida."), 400
            if len(nombre_equipo) > 255:
                return jsonify(error="El nombre del equipo no debe superar 255 caracteres."), 400
            datos_so = {
                "sistema_operativo": sistema_operativo,
                "version_office": version_office,
                "ip_address": ip_address,
                "nombre_equipo": nombre_equipo,
            }
            ensure_so_schema(conn)

        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # 1. Guardar verificación en supervision_inventario
        conn.execute(
            """
            INSERT INTO supervision_inventario (
                equipo_id, categoria, estado_existencia, piso, ambiente,
                trabajador_id, estado_conservacion, observaciones, supervisado_por,
                fecha_supervision, actualizado_el
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(equipo_id) DO UPDATE SET
                estado_existencia = excluded.estado_existencia,
                piso = excluded.piso,
                ambiente = excluded.ambiente,
                trabajador_id = excluded.trabajador_id,
                estado_conservacion = excluded.estado_conservacion,
                observaciones = excluded.observaciones,
                supervisado_por = excluded.supervisado_por,
                fecha_supervision = excluded.fecha_supervision,
                actualizado_el = excluded.actualizado_el
            """,
            (
                equipo_id, equipo["categoria"], estado_existencia, piso, ambiente,
                trabajador_id, estado_conservacion, observaciones, session.get("usuario_id"),
                now_str, now_str,
            ),
        )

        # 2. Actualizar estado de conservación en equipos
        conn.execute(
            "UPDATE equipos SET estado_conservacion = ? WHERE id = ?",
            (estado_conservacion, equipo_id),
        )

        if datos_so is not None:
            _sincronizar_supervision_sistemas_operativos(
                conn, equipo, trabajador_id, piso, ambiente, observaciones, datos_so
            )

        # 3. Reflejar ubicación en Bienes Patrimoniales CAD
        if estado_existencia == "SI EXISTE":
            ub_actual = conn.execute(
                "SELECT x, y, rotacion, piso, ambiente FROM bienes_patrimoniales_ubicaciones WHERE equipo_id = ?",
                (equipo_id,),
            ).fetchone()
            if ub_actual and ub_actual["piso"] == piso and ub_actual["ambiente"] == ambiente:
                coord_x, coord_y, rotacion = ub_actual["x"], ub_actual["y"], ub_actual["rotacion"]
            else:
                coord_x, coord_y = _coordenadas_cad_para_ambiente(conn, piso, ambiente)
                rotacion = ub_actual["rotacion"] if ub_actual else 0

            conn.execute(
                """
                INSERT INTO bienes_patrimoniales_ubicaciones (equipo_id, piso, x, y, rotacion, ambiente, en_plano)
                VALUES (?, ?, ?, ?, ?, ?, 1)
                ON CONFLICT(equipo_id) DO UPDATE SET
                    piso = excluded.piso,
                    x = excluded.x,
                    y = excluded.y,
                    ambiente = excluded.ambiente,
                    en_plano = 1
                """,
                (equipo_id, piso, coord_x, coord_y, rotacion, ambiente),
            )
        elif estado_existencia == "NO EXISTE":
            conn.execute(
                """
                INSERT INTO bienes_patrimoniales_ubicaciones (equipo_id, piso, x, y, rotacion, ambiente, en_plano)
                VALUES (?, ?, 0, 0, 0, ?, 0)
                ON CONFLICT(equipo_id) DO UPDATE SET
                    ambiente = excluded.ambiente,
                    en_plano = 0
                """,
                (equipo_id, piso, ambiente),
            )

        # 4. Confirmar / actualizar persona responsable en préstamos activos
        prestamo_activo = conn.execute(
            "SELECT id, trabajador_id FROM prestamos WHERE equipo_id = ? AND estado = 'ACTIVO' ORDER BY id DESC LIMIT 1",
            (equipo_id,),
        ).fetchone()

        if trabajador_id is not None:
            if not prestamo_activo or prestamo_activo["trabajador_id"] != trabajador_id:
                if prestamo_activo:
                    conn.execute(
                        "UPDATE prestamos SET estado = 'DEVUELTO', fecha_devolucion = ?, observaciones_devolucion = ? WHERE id = ?",
                        (now_str, "Reasignado desde Supervisión de Inventario", prestamo_activo["id"]),
                    )
                conn.execute(
                    """
                    INSERT INTO prestamos (equipo_id, trabajador_id, fecha_prestamo, estado, observaciones_entrega)
                    VALUES (?, ?, ?, 'ACTIVO', ?)
                    """,
                    (equipo_id, trabajador_id, now_str, "Confirmado en Supervisión de Inventario"),
                )
                conn.execute("UPDATE equipos SET estado = 'EN PRESTAMO' WHERE id = ?", (equipo_id,))
        else:
            if prestamo_activo:
                conn.execute(
                    "UPDATE prestamos SET estado = 'DEVUELTO', fecha_devolucion = ?, observaciones_devolucion = ? WHERE id = ?",
                    (now_str, "Marcado sin responsable en Supervisión de Inventario", prestamo_activo["id"]),
                )
            conn.execute("UPDATE equipos SET estado = 'EN ALMACEN' WHERE id = ?", (equipo_id,))

        conn.commit()

        items_actualizados, resumen_denominaciones, resumen_pisos, totales = (
            _consultar_supervision_inventario(conn, equipo["categoria"])
        )
        item_actualizado = next(
            item for item in items_actualizados if item["equipo_id"] == equipo_id
        )
        return jsonify(
            ok=True,
            item=item_actualizado,
            resumen_denominaciones=resumen_denominaciones,
            resumen_pisos=resumen_pisos,
            totales=totales,
        )
    finally:
        conn.close()


@app.route("/supervision-inventario/exportar-excel")
@permiso_requerido("bienes_patrimoniales", "ver")
@login_required
def exportar_supervision_inventario_excel():
    categoria = (request.args.get("categoria") or "INFORMATICOS").strip().upper()
    conn = get_db()
    items, resumen_denominaciones, _, totales = _consultar_supervision_inventario(conn, categoria)
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Supervisión Detalle"
    ws.append([
        "N°", "CÓD. MARGESÍ", "DENOMINACIÓN", "MARCA", "MODELO", "SERIE",
        "EXISTENCIA", "PISO", "OFICINA / AMBIENTE", "EN CAD", "RESPONSABLE",
        "CARGO", "ESTADO FÍSICO", "SISTEMA OPERATIVO", "OFFICE", "IP", "HOST",
        "OBSERVACIONES", "FECHA SUPERVISIÓN"
    ])
    for idx, it in enumerate(items, start=1):
        es_laptop_cpu = _es_equipo_laptop_o_cpu(it["tipo_equipo"], it["denominacion"])
        ws.append([
            idx, it["codigo_margesi"], it["denominacion"], it["marca"], it["modelo"], it["serie"],
            it["estado_existencia"], f"Piso {it['piso']}", it["ambiente"] or "-",
            "SÍ" if it["en_plano_cad"] else "NO", it["responsable_nombre"], it["responsable_cargo"],
            it["estado_conservacion"],
            (it["sistema_operativo"] or "No verificado") if es_laptop_cpu else "-",
            (it["version_office"] or "No verificado") if es_laptop_cpu else "-",
            it["ip_address"] or "-" if es_laptop_cpu else "-",
            it["nombre_equipo"] or "-" if es_laptop_cpu else "-",
            it["observaciones"] or "-", it["fecha_supervision"] or "-"
        ])

    ws2 = wb.create_sheet("Resumen Denominaciones")
    ws2.append(["N°", "Denominación del bien", "Total", "Sí Existe", "No Existe", "Pendientes", "Reflejados en CAD"])
    for idx, r in enumerate(resumen_denominaciones, start=1):
        ws2.append([idx, r["denominacion"], r["total"], r["si_existe"], r["no_existe"], r["pendiente"], r["en_cad"]])
    ws2.append(["", "TOTAL GENERAL", totales["total"], totales["si_existe"], totales["no_existe"], totales["pendiente"], totales["en_cad"]])

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"Supervision_Inventario_{categoria}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ════════════════════════════════════════════════════════════
# MÓDULO: CPANEL DE PERSONALIZACIÓN TOTAL DEL SISTEMA
# ════════════════════════════════════════════════════════════

@app.route("/cpanel")
@login_required
def cpanel_personalizacion():
    conn = get_db()
    cfg = obtener_config_cpanel(conn, session.get("usuario_id"))
    conn.close()
    modulos_visibles = [m for m in cfg["modulos"] if modulo_cpanel_permitido(m)]
    return render_template(
        "cpanel.html",
        cpanel_actual=cfg,
        modulos_cpanel=modulos_visibles,
        iconos_cpanel=ICONOS_CPANEL,
        apariencia_defecto=APARIENCIA_DEFECTO,
    )


@app.route("/api/cpanel/guardar", methods=["POST"])
@login_required
def api_cpanel_guardar():
    payload = request.get_json(silent=True) or {}
    scope_req = str(payload.get("scope") or "USER").strip().upper()
    if scope_req == "GLOBAL":
        if session.get("rol") != "ADMIN":
            return jsonify(ok=False, error="Solo un administrador puede guardar la plantilla global."), 403
        scope = "GLOBAL"
    else:
        uid = session.get("usuario_id")
        if not uid:
            return jsonify(ok=False, error="Sesión de usuario inválida."), 401
        scope = f"USER_{uid}"

    conn = get_db()
    try:
        actual = obtener_config_cpanel(conn, session.get("usuario_id"))
        if "apariencia" not in payload:
            payload["apariencia"] = actual["apariencia"]
        if "modulos" not in payload:
            payload["modulos"] = actual["modulos"]
        else:
            # Conservar configuraciones de módulos que el usuario no ve por permisos
            enviados = {str(m.get("id")): m for m in (payload.get("modulos") or []) if isinstance(m, dict) and m.get("id")}
            combinados = []
            for m in actual["modulos"]:
                combinados.append(enviados.get(m["id"], m))
            payload["modulos"] = combinados

        guardado = guardar_config_cpanel(conn, scope, payload)
        if scope == "GLOBAL" and payload.get("aplicar_a_todos"):
            conn.execute("DELETE FROM configuracion_cpanel WHERE scope LIKE 'USER_%'")
            conn.commit()
        return jsonify(ok=True, config=guardado)
    finally:
        conn.close()


@app.route("/api/cpanel/restaurar", methods=["POST"])
@login_required
def api_cpanel_restaurar():
    payload = request.get_json(silent=True) or {}
    scope_req = str(payload.get("scope") or "USER").strip().upper()
    conn = get_db()
    try:
        if scope_req == "GLOBAL" and session.get("rol") == "ADMIN":
            restaurar_config_cpanel(conn, "GLOBAL")
        uid = session.get("usuario_id")
        if uid:
            restaurar_config_cpanel(conn, f"USER_{uid}")
        return jsonify(ok=True)
    finally:
        conn.close()


# ════════════════════════════════════════════════════════════
# MÓDULO: REGISTRO DE SISTEMAS OPERATIVOS Y VERSIÓN DE OFFICE
# ════════════════════════════════════════════════════════════

def _obtener_registros_so_filtrados(conn, f_so="", f_office="", f_modalidad="", q=""):
    ensure_so_schema(conn)
    sql = """
        SELECT r.*,
               t.apellido_paterno, t.apellido_materno, t.nombres AS tr_nombres,
               t.dni AS tr_dni, t.cargo AS tr_cargo
        FROM registro_sistemas_operativos r
        LEFT JOIN trabajadores t ON t.id = r.trabajador_id
        WHERE 1=1
    """
    params = []
    if f_so and f_so != "TODOS":
        sql += " AND r.sistema_operativo = ?"
        params.append(f_so)
    if f_office and f_office != "TODOS":
        sql += " AND r.version_office = ?"
        params.append(f_office)
    if f_modalidad and f_modalidad != "TODOS":
        sql += " AND r.modalidad_trabajo = ?"
        params.append(f_modalidad)
    if q:
        like = f"%{q}%"
        sql += """
            AND (
                UPPER(COALESCE(r.responsable_nombre, '')) LIKE UPPER(?)
                OR COALESCE(r.responsable_dni, '') LIKE ?
                OR UPPER(COALESCE(r.codigo_patrimonial, '')) LIKE UPPER(?)
                OR UPPER(COALESCE(r.numero_serie, '')) LIKE UPPER(?)
                OR UPPER(COALESCE(r.nombre_equipo, '')) LIKE UPPER(?)
                OR UPPER(COALESCE(r.ip_address, '')) LIKE UPPER(?)
                OR UPPER(COALESCE(r.marca, '')) LIKE UPPER(?)
                OR UPPER(COALESCE(r.modelo, '')) LIKE UPPER(?)
                OR UPPER(COALESCE(r.sede_ubicacion, '')) LIKE UPPER(?)
            )
        """
        params.extend([like] * 9)
    sql += " ORDER BY r.id DESC"
    return [dict(r) for r in conn.execute(sql, params).fetchall()]


@app.route("/sistemas-operativos")
@permiso_requerido("sistemas_operativos", "ver")
@login_required
def sistemas_operativos():
    f_so = (request.args.get("so") or "TODOS").strip()
    f_office = (request.args.get("office") or "TODOS").strip()
    f_modalidad = (request.args.get("modalidad") or "TODOS").strip()
    q = (request.args.get("q") or "").strip()

    conn = get_db()
    ensure_so_schema(conn)
    asegurar_tarea_mensual_backup_nas(conn, session.get("usuario_id"))
    registros = _obtener_registros_so_filtrados(conn, f_so, f_office, f_modalidad, q)
    todos = conn.execute(
        "SELECT sistema_operativo, version_office, modalidad_trabajo FROM registro_sistemas_operativos"
    ).fetchall()
    backups_nas = [
        dict(r)
        for r in conn.execute(
            "SELECT * FROM registro_backups_nas ORDER BY fecha_backup DESC, id DESC"
        ).fetchall()
    ]
    config_backup = obtener_config_backup_mensual(conn)
    maquinas_oficina = [
        dict(r)
        for r in conn.execute(
            """
            SELECT id, responsable_nombre, codigo_patrimonial, nombre_equipo, tipo_equipo, marca, modelo, modalidad_trabajo
            FROM registro_sistemas_operativos
            ORDER BY CASE WHEN modalidad_trabajo = 'EN OFICINA' THEN 0 ELSE 1 END, responsable_nombre ASC
            """
        ).fetchall()
    ]

    trabajadores = [
        dict(r)
        for r in conn.execute(
            """
            SELECT id, dni, cargo,
                   TRIM(COALESCE(nombres, '') || ' ' || COALESCE(apellido_paterno, '') || ' ' || COALESCE(apellido_materno, '')) AS nombre_completo
            FROM trabajadores
            WHERE activo = 1
            ORDER BY apellido_paterno ASC, apellido_materno ASC, nombres ASC
            """
        ).fetchall()
    ]
    equipos_ti = [
        dict(r)
        for r in conn.execute(
            """
            SELECT id,
                   COALESCE(NULLIF(TRIM(codigo_margesi), ''), codigo_interno, '') AS codigo_patrimonial,
                   COALESCE(NULLIF(TRIM(tipo_equipo), ''), descripcion, 'Equipo') AS tipo_equipo,
                   COALESCE(marca, '') AS marca,
                   COALESCE(modelo, '') AS modelo,
                   COALESCE(NULLIF(TRIM(numero_serie), ''), serie_medidas, '') AS numero_serie,
                   COALESCE(sede, '') AS sede
            FROM equipos
            WHERE UPPER(COALESCE(categoria, '')) LIKE '%INFORMAT%'
               OR UPPER(COALESCE(tipo_equipo, '')) LIKE '%LAPTOP%'
               OR UPPER(COALESCE(tipo_equipo, '')) LIKE '%CPU%'
               OR UPPER(COALESCE(tipo_equipo, '')) LIKE '%COMPUT%'
               OR UPPER(COALESCE(descripcion, '')) LIKE '%LAPTOP%'
               OR UPPER(COALESCE(descripcion, '')) LIKE '%CPU%'
            ORDER BY codigo_patrimonial ASC, tipo_equipo ASC
            """
        ).fetchall()
    ]
    conn.close()

    resumen = {
        "total": len(todos),
        "win11": sum(1 for r in todos if r["sistema_operativo"] == "Windows 11"),
        "win10": sum(1 for r in todos if r["sistema_operativo"] == "Windows 10"),
        "otros_so": sum(
            1 for r in todos
            if r["sistema_operativo"] not in ("Windows 11", "Windows 10", "No verificado")
        ),
        "no_verificado": sum(1 for r in todos if r["sistema_operativo"] == "No verificado"),
        "en_oficina": sum(1 for r in todos if r["modalidad_trabajo"] == "EN OFICINA"),
        "fuera_oficina": sum(1 for r in todos if r["modalidad_trabajo"] != "EN OFICINA"),
        "total_backups": len(backups_nas),
    }

    return render_template(
        "sistemas_operativos.html",
        registros=registros,
        resumen=resumen,
        backups_nas=backups_nas,
        config_backup=config_backup,
        maquinas_oficina=maquinas_oficina,
        trabajadores=trabajadores,
        equipos_ti=equipos_ti,
        sistemas_operativos=SISTEMAS_OPERATIVOS,
        ediciones_so=EDICIONES_SO,
        versiones_office=VERSIONES_OFFICE,
        modalidades_trabajo=MODALIDADES_TRABAJO,
        tipos_equipo_so=TIPOS_EQUIPO_SO,
        estados_licencia=ESTADOS_LICENCIA,
        tipos_backup=TIPOS_BACKUP,
        estados_backup=ESTADOS_BACKUP,
        f_so=f_so,
        f_office=f_office,
        f_modalidad=f_modalidad,
        q=q,
        tab_activo=(request.args.get("tab") or "so").strip(),
        hoy_iso=date.today().isoformat(),
        puede_modificar=usuario_tiene_permiso("sistemas_operativos", "modificar"),
        puede_eliminar=usuario_tiene_permiso("sistemas_operativos", "eliminar"),
    )


@app.route("/sistemas-operativos/guardar", methods=["POST"])
@permiso_requerido("sistemas_operativos", "modificar")
@login_required
def guardar_sistema_operativo():
    reg_id_raw = str(request.form.get("id") or "").strip()
    trabajador_id_raw = str(request.form.get("trabajador_id") or "").strip()
    trabajador_id = int(trabajador_id_raw) if trabajador_id_raw.isdigit() and int(trabajador_id_raw) > 0 else None

    equipo_id_raw = str(request.form.get("equipo_id") or "").strip()
    equipo_id = int(equipo_id_raw) if equipo_id_raw.isdigit() and int(equipo_id_raw) > 0 else None

    responsable_nombre = str(request.form.get("responsable_nombre") or "").strip()
    responsable_dni = str(request.form.get("responsable_dni") or "").strip()
    responsable_cargo = str(request.form.get("responsable_cargo") or "").strip()
    modalidad_trabajo = str(request.form.get("modalidad_trabajo") or "EN OFICINA").strip()
    sede_ubicacion = str(request.form.get("sede_ubicacion") or "").strip()
    origen_equipo = str(request.form.get("origen_equipo") or "INSTITUCIONAL").strip()
    tipo_equipo = str(request.form.get("tipo_equipo") or "LAPTOP").strip()
    codigo_patrimonial = str(request.form.get("codigo_patrimonial") or "").strip()
    marca = str(request.form.get("marca") or "").strip()
    modelo = str(request.form.get("modelo") or "").strip()
    numero_serie = str(request.form.get("numero_serie") or "").strip()
    nombre_equipo = str(request.form.get("nombre_equipo") or "").strip()
    ip_address = str(request.form.get("ip_address") or "").strip()
    sistema_operativo = str(request.form.get("sistema_operativo") or "").strip()
    edicion_so = str(request.form.get("edicion_so") or "").strip()
    version_compilacion = str(request.form.get("version_compilacion") or "").strip()
    arquitectura = str(request.form.get("arquitectura") or "64 bits").strip()
    estado_licencia_so = str(request.form.get("estado_licencia_so") or "ACTIVADO / LICENCIADO").strip()
    version_office = str(request.form.get("version_office") or "Microsoft 365").strip()
    estado_licencia_office = str(request.form.get("estado_licencia_office") or "ACTIVADO / LICENCIADO").strip()
    fecha_verificacion = str(request.form.get("fecha_verificacion") or date.today().isoformat()).strip()
    observaciones = str(request.form.get("observaciones") or "").strip()

    conn = get_db()
    ensure_so_schema(conn)

    if ip_address:
        try:
            ip_address = str(ipaddress.ip_address(ip_address))
        except ValueError:
            conn.close()
            flash("La dirección IP no es válida.", "warning")
            return redirect(url_for("sistemas_operativos"))

    if trabajador_id:
        tr = conn.execute("SELECT * FROM trabajadores WHERE id = ?", (trabajador_id,)).fetchone()
        if tr:
            if not responsable_nombre:
                responsable_nombre = f"{tr['nombres']} {tr['apellido_paterno']} {tr['apellido_materno']}".strip()
            if not responsable_dni:
                responsable_dni = str(tr["dni"] or "").strip()
            if not responsable_cargo:
                responsable_cargo = str(tr["cargo"] or "").strip()

    if not responsable_nombre or not sistema_operativo:
        conn.close()
        flash("Debe ingresar el responsable y el sistema operativo.", "warning")
        return redirect(url_for("sistemas_operativos"))

    if reg_id_raw.isdigit() and int(reg_id_raw) > 0:
        conn.execute(
            """
            UPDATE registro_sistemas_operativos SET
                trabajador_id=?, responsable_nombre=?, responsable_dni=?, responsable_cargo=?,
                modalidad_trabajo=?, sede_ubicacion=?, equipo_id=?, origen_equipo=?, tipo_equipo=?,
                codigo_patrimonial=?, marca=?, modelo=?, numero_serie=?, nombre_equipo=?, ip_address=?,
                sistema_operativo=?, edicion_so=?, version_compilacion=?, arquitectura=?,
                estado_licencia_so=?, version_office=?, estado_licencia_office=?,
                fecha_verificacion=?, observaciones=?, updated_at=CURRENT_TIMESTAMP
            WHERE id=?
            """,
            (
                trabajador_id, responsable_nombre, responsable_dni, responsable_cargo,
                modalidad_trabajo, sede_ubicacion, equipo_id, origen_equipo, tipo_equipo,
                codigo_patrimonial, marca, modelo, numero_serie, nombre_equipo, ip_address,
                sistema_operativo, edicion_so, version_compilacion, arquitectura,
                estado_licencia_so, version_office, estado_licencia_office,
                fecha_verificacion, observaciones, int(reg_id_raw),
            ),
        )
        flash("Registro de Sistema Operativo y Office actualizado correctamente.", "success")
    else:
        conn.execute(
            """
            INSERT INTO registro_sistemas_operativos (
                trabajador_id, responsable_nombre, responsable_dni, responsable_cargo,
                modalidad_trabajo, sede_ubicacion, equipo_id, origen_equipo, tipo_equipo,
                codigo_patrimonial, marca, modelo, numero_serie, nombre_equipo, ip_address,
                sistema_operativo, edicion_so, version_compilacion, arquitectura,
                estado_licencia_so, version_office, estado_licencia_office,
                fecha_verificacion, observaciones, usuario_registro_id
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                trabajador_id, responsable_nombre, responsable_dni, responsable_cargo,
                modalidad_trabajo, sede_ubicacion, equipo_id, origen_equipo, tipo_equipo,
                codigo_patrimonial, marca, modelo, numero_serie, nombre_equipo, ip_address,
                sistema_operativo, edicion_so, version_compilacion, arquitectura,
                estado_licencia_so, version_office, estado_licencia_office,
                fecha_verificacion, observaciones, session.get("usuario_id"),
            ),
        )
        flash("Registro de Sistema Operativo y Office guardado correctamente.", "success")

    conn.commit()
    conn.close()
    return redirect(url_for("sistemas_operativos"))


@app.route("/sistemas-operativos/eliminar/<int:reg_id>", methods=["POST"])
@permiso_requerido("sistemas_operativos", "eliminar")
@login_required
def eliminar_sistema_operativo(reg_id):
    conn = get_db()
    ensure_so_schema(conn)
    conn.execute("DELETE FROM registro_sistemas_operativos WHERE id = ?", (reg_id,))
    conn.commit()
    conn.close()
    flash("Registro eliminado.", "info")
    return redirect(url_for("sistemas_operativos"))


@app.route("/sistemas-operativos/backups/guardar", methods=["POST"])
@permiso_requerido("sistemas_operativos", "modificar")
@login_required
def guardar_backup_nas():
    bak_id_raw = str(request.form.get("id") or "").strip()
    so_id_raw = str(request.form.get("so_registro_id") or "").strip()
    so_registro_id = int(so_id_raw) if so_id_raw.isdigit() and int(so_id_raw) > 0 else None

    equipo_nombre = str(request.form.get("equipo_nombre") or "").strip()
    codigo_patrimonial = str(request.form.get("codigo_patrimonial") or "").strip()
    responsable_nombre = str(request.form.get("responsable_nombre") or "").strip()
    ruta_nas = str(request.form.get("ruta_nas") or "\\\\NAS-OFICINA\\Backups").strip()
    carpeta_destino = str(request.form.get("carpeta_destino") or "").strip()
    tipo_backup = str(request.form.get("tipo_backup") or "COMPLETO").strip()
    tamano_raw = str(request.form.get("tamano_gb") or "").strip().replace(",", ".")
    try:
        tamano_gb = float(tamano_raw) if tamano_raw else None
    except ValueError:
        tamano_gb = None
    fecha_backup = str(request.form.get("fecha_backup") or date.today().isoformat()).strip()
    proximo_backup = str(request.form.get("proximo_backup") or "").strip()
    if not proximo_backup:
        try:
            proximo_backup = (date.fromisoformat(fecha_backup[:10]) + timedelta(days=30)).isoformat()
        except ValueError:
            proximo_backup = (date.today() + timedelta(days=30)).isoformat()
    estado_backup = str(request.form.get("estado_backup") or "EXITOSO").strip()
    verificado_por = str(request.form.get("verificado_por") or session.get("nombre") or "").strip()
    observaciones = str(request.form.get("observaciones") or "").strip()

    if not equipo_nombre:
        flash("Debe indicar el nombre o identificador de la máquina respaldada.", "warning")
        return redirect(url_for("sistemas_operativos", tab="backups"))

    conn = get_db()
    ensure_so_schema(conn)
    if bak_id_raw.isdigit() and int(bak_id_raw) > 0:
        conn.execute(
            """
            UPDATE registro_backups_nas SET
                so_registro_id=?, equipo_nombre=?, codigo_patrimonial=?, responsable_nombre=?,
                ruta_nas=?, carpeta_destino=?, tipo_backup=?, tamano_gb=?,
                fecha_backup=?, proximo_backup=?, estado_backup=?, verificado_por=?, observaciones=?
            WHERE id=?
            """,
            (
                so_registro_id, equipo_nombre, codigo_patrimonial, responsable_nombre,
                ruta_nas, carpeta_destino, tipo_backup, tamano_gb,
                fecha_backup, proximo_backup, estado_backup, verificado_por, observaciones,
                int(bak_id_raw),
            ),
        )
        flash("Registro de Backup en NAS actualizado.", "success")
    else:
        conn.execute(
            """
            INSERT INTO registro_backups_nas (
                so_registro_id, equipo_nombre, codigo_patrimonial, responsable_nombre,
                ruta_nas, carpeta_destino, tipo_backup, tamano_gb,
                fecha_backup, proximo_backup, estado_backup, verificado_por, observaciones, usuario_registro_id
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                so_registro_id, equipo_nombre, codigo_patrimonial, responsable_nombre,
                ruta_nas, carpeta_destino, tipo_backup, tamano_gb,
                fecha_backup, proximo_backup, estado_backup, verificado_por, observaciones,
                session.get("usuario_id"),
            ),
        )
        flash("Backup en NAS registrado correctamente.", "success")

    conn.commit()
    conn.close()
    return redirect(url_for("sistemas_operativos", tab="backups"))


@app.route("/sistemas-operativos/backups/eliminar/<int:bak_id>", methods=["POST"])
@permiso_requerido("sistemas_operativos", "eliminar")
@login_required
def eliminar_backup_nas(bak_id):
    conn = get_db()
    ensure_so_schema(conn)
    conn.execute("DELETE FROM registro_backups_nas WHERE id = ?", (bak_id,))
    conn.commit()
    conn.close()
    flash("Registro de backup eliminado.", "info")
    return redirect(url_for("sistemas_operativos", tab="backups"))


@app.route("/sistemas-operativos/backups/config", methods=["POST"])
@permiso_requerido("sistemas_operativos", "modificar")
@login_required
def guardar_config_backup_nas():
    nas_nombre = str(request.form.get("nas_nombre") or "NAS OFICINA PAE").strip() or "NAS OFICINA PAE"
    nas_ruta = str(request.form.get("nas_ruta") or "\\\\NAS-OFICINA\\Backups").strip() or "\\\\NAS-OFICINA\\Backups"
    try:
        dia_del_mes = max(1, min(28, int(request.form.get("dia_del_mes") or 25)))
    except ValueError:
        dia_del_mes = 25
    try:
        dias_recordatorio = max(1, min(15, int(request.form.get("dias_recordatorio") or 2)))
    except ValueError:
        dias_recordatorio = 2
    hora_programada = str(request.form.get("hora_programada") or "16:00").strip() or "16:00"
    activo = 1 if request.form.get("activo") == "1" else 0

    conn = get_db()
    ensure_so_schema(conn)
    conn.execute(
        """
        UPDATE config_backup_mensual
        SET nas_nombre=?, nas_ruta=?, dia_del_mes=?, dias_recordatorio=?, hora_programada=?, activo=?
        WHERE id = 1
        """,
        (nas_nombre, nas_ruta, dia_del_mes, dias_recordatorio, hora_programada, activo),
    )
    conn.commit()
    if activo:
        asegurar_tarea_mensual_backup_nas(conn, session.get("usuario_id"), forzar=True)
    conn.close()
    flash(
        f"Programación mensual del Backup NAS guardada (día {dia_del_mes} de cada mes, recordatorio {dias_recordatorio} días antes en Tareas TI).",
        "success",
    )
    return redirect(url_for("sistemas_operativos", tab="backups"))


@app.route("/sistemas-operativos/excel")
@permiso_requerido("sistemas_operativos", "ver")
@login_required
def exportar_sistemas_operativos_excel():
    f_so = (request.args.get("so") or "TODOS").strip()
    f_office = (request.args.get("office") or "TODOS").strip()
    f_modalidad = (request.args.get("modalidad") or "TODOS").strip()
    q = (request.args.get("q") or "").strip()

    conn = get_db()
    registros = _obtener_registros_so_filtrados(conn, f_so, f_office, f_modalidad, q)
    conn.close()

    titulo = "REGISTRO DE SISTEMAS OPERATIVOS Y VERSIONES DE OFFICE - SISGEMOSI UT APURÍMAC"
    prefijo = "Registro_Sistemas_Operativos"

    headers = [
        "N°", "Responsable", "DNI", "Cargo", "Modalidad", "Sede / Ubicación",
        "Origen Equipo", "Tipo", "Cód. Patrimonial", "Marca / Modelo", "Serie", "Host", "IP",
        "Sistema Operativo", "Edición / Ver.", "Arquitectura", "Licencia SO",
        "Versión Office", "Licencia Office", "Fecha Verif.", "Observaciones",
    ]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sistemas Operativos"
    row_offset = agregar_encabezado_pae_excel(ws, len(headers))
    r_title = row_offset + 1
    r_sub = row_offset + 2
    r_head = row_offset + 3

    ws.merge_cells(start_row=r_title, start_column=1, end_row=r_title, end_column=len(headers))
    ws.cell(row=r_title, column=1, value=titulo)
    ws.cell(row=r_title, column=1).font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    ws.cell(row=r_title, column=1).fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    ws.cell(row=r_title, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[r_title].height = 26

    ws.merge_cells(start_row=r_sub, start_column=1, end_row=r_sub, end_column=len(headers))
    ws.cell(
        row=r_sub,
        column=1,
        value=f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  Total registros: {len(registros)}",
    )
    ws.cell(row=r_sub, column=1).font = Font(name="Calibri", size=10, italic=True, color="1F4E79")
    ws.cell(row=r_sub, column=1).alignment = Alignment(horizontal="center", vertical="center")

    for c_num, h_txt in enumerate(headers, start=1):
        cell = ws.cell(row=r_head, column=c_num, value=h_txt)
        cell.fill = PatternFill(start_color="244062", end_color="244062", fill_type="solid")
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    cur_row = r_head + 1
    for idx, r in enumerate(registros, start=1):
        marca_mod = f"{r.get('marca') or ''} {r.get('modelo') or ''}".strip() or "-"
        ed_ver = f"{r.get('edicion_so') or ''} {r.get('version_compilacion') or ''}".strip() or "-"
        fila = [
            idx,
            r.get("responsable_nombre") or "-",
            r.get("responsable_dni") or "-",
            r.get("responsable_cargo") or "-",
            r.get("modalidad_trabajo") or "-",
            r.get("sede_ubicacion") or "-",
            r.get("origen_equipo") or "-",
            r.get("tipo_equipo") or "-",
            r.get("codigo_patrimonial") or "-",
            marca_mod,
            r.get("numero_serie") or "-",
            r.get("nombre_equipo") or "-",
            r.get("ip_address") or "-",
            r.get("sistema_operativo") or "-",
            ed_ver,
            r.get("arquitectura") or "-",
            r.get("estado_licencia_so") or "-",
            r.get("version_office") or "-",
            r.get("estado_licencia_office") or "-",
            r.get("fecha_verificacion") or "-",
            r.get("observaciones") or "-",
        ]
        for c_num, val in enumerate(fila, start=1):
            ws.cell(row=cur_row, column=c_num, value=val)
        cur_row += 1

    for col in ws.columns:
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        max_len = max(len(str(cell.value or "")) for cell in col[r_head - 1:cur_row]) if cur_row >= r_head else 12
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 40)

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name=f"{prefijo}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ════════════════════════════════════════════════════════════
# MÓDULO: ACCESOS DEL PERSONAL (SGD / OTROS) Y 4 COMITÉS DE COMPRA
# ════════════════════════════════════════════════════════════

def _obtener_accesos_personal_lista(conn):
    ensure_accesos_schema(conn)
    rows = conn.execute(
        """
        SELECT t.id AS trabajador_id,
               t.dni,
               t.cargo,
               TRIM(COALESCE(t.nombres, '') || ' ' || COALESCE(t.apellido_paterno, '') || ' ' || COALESCE(t.apellido_materno, '')) AS nombre_completo,
               t.correo_institucional,
               t.correo_personal,
               a.id AS acceso_id,
               a.correo_electronico AS correo_guardado,
               a.acceso_sgd AS sgd_guardado,
               a.otros_clave
        FROM trabajadores t
        LEFT JOIN accesos_personal a ON a.trabajador_id = t.id
        WHERE t.activo = 1
        ORDER BY t.apellido_paterno ASC, t.apellido_materno ASC, t.nombres ASC
        """
    ).fetchall()
    resultado = []
    for r in rows:
        item = dict(r)
        correo = (
            (item.get("correo_guardado") or "").strip()
            or (item.get("correo_institucional") or "").strip()
            or (item.get("correo_personal") or "").strip()
        )
        acceso_sgd = (item.get("sgd_guardado") or "").strip() or calcular_acceso_sgd(correo)
        item["correo_efectivo"] = correo
        item["acceso_sgd_efectivo"] = acceso_sgd
        item["otros_clave"] = item.get("otros_clave") or ""
        resultado.append(item)
    return resultado


@app.route("/accesos-personal")
@permiso_requerido("accesos_personal", "ver")
@login_required
def accesos_personal():
    conn = get_db()
    ensure_accesos_schema(conn)
    personal_accesos = _obtener_accesos_personal_lista(conn)
    miembros_raw = [
        dict(r)
        for r in conn.execute(
            "SELECT * FROM comites_compra_miembros ORDER BY comite ASC, id ASC"
        ).fetchall()
    ]
    conn.close()

    comites_agrupados = {c: [] for c in COMITES_COMPRA}
    for m in miembros_raw:
        com = m.get("comite") or "COMITE 1"
        if com not in comites_agrupados:
            comites_agrupados[com] = []
        comites_agrupados[com].append(m)

    return render_template(
        "accesos_personal.html",
        personal_accesos=personal_accesos,
        comites_compra=COMITES_COMPRA,
        comites_agrupados=comites_agrupados,
        total_miembros_comites=len(miembros_raw),
        tab_activo=(request.args.get("tab") or "personal").strip(),
        puede_modificar=usuario_tiene_permiso("accesos_personal", "modificar"),
        puede_eliminar=usuario_tiene_permiso("accesos_personal", "eliminar"),
    )


@app.route("/accesos-personal/guardar", methods=["POST"])
@permiso_requerido("accesos_personal", "modificar")
@login_required
def guardar_acceso_personal():
    payload = request.get_json(silent=True)
    es_json = isinstance(payload, dict)
    src = payload if es_json else request.form

    tid_raw = str(src.get("trabajador_id") or "").strip()
    if not tid_raw.isdigit() or int(tid_raw) <= 0:
        if es_json:
            return jsonify(ok=False, error="Trabajador inválido."), 400
        flash("Trabajador inválido.", "warning")
        return redirect(url_for("accesos_personal"))

    trabajador_id = int(tid_raw)
    correo = str(src.get("correo_electronico") or "").strip()
    acceso_sgd = str(src.get("acceso_sgd") or "").strip().upper() or calcular_acceso_sgd(correo)
    otros_clave = str(src.get("otros_clave") or "").strip()

    conn = get_db()
    ensure_accesos_schema(conn)
    conn.execute(
        """
        INSERT INTO accesos_personal (trabajador_id, correo_electronico, acceso_sgd, otros_clave, updated_at)
        VALUES (?, ?, ?, ?, CURRENT_TIMESTAMP)
        ON CONFLICT(trabajador_id) DO UPDATE SET
            correo_electronico = excluded.correo_electronico,
            acceso_sgd = excluded.acceso_sgd,
            otros_clave = excluded.otros_clave,
            updated_at = CURRENT_TIMESTAMP
        """,
        (trabajador_id, correo, acceso_sgd, otros_clave),
    )
    conn.commit()
    conn.close()

    if es_json:
        return jsonify(ok=True, correo_electronico=correo, acceso_sgd=acceso_sgd, otros_clave=otros_clave)
    flash("Acceso del personal guardado correctamente.", "success")
    return redirect(url_for("accesos_personal"))


@app.route("/accesos-personal/comites/guardar", methods=["POST"])
@permiso_requerido("accesos_personal", "modificar")
@login_required
def guardar_miembro_comite():
    miembro_id_raw = str(request.form.get("id") or "").strip()
    comite = str(request.form.get("comite") or "COMITE 1").strip().upper()
    if comite not in COMITES_COMPRA:
        comite = "COMITE 1"
    nombres_apellidos = str(request.form.get("nombres_apellidos") or "").strip()
    dni = str(request.form.get("dni") or "").strip()
    cargo = str(request.form.get("cargo") or "").strip()
    resolucion = str(request.form.get("resolucion") or "").strip()
    observaciones = str(request.form.get("observaciones") or "").strip()

    if not nombres_apellidos or not dni or not cargo:
        flash("Nombres y apellidos, DNI y cargo son obligatorios.", "warning")
        return redirect(url_for("accesos_personal", tab="comites"))

    archivo = request.files.get("archivo_resolucion")
    nombre_archivo = None
    ruta_relativa = None
    if archivo and archivo.filename:
        try:
            ruta_abs, nombre_original = guardar_archivo_subido(
                archivo, RESOLUCIONES_COMITES_FOLDER, {".pdf", ".doc", ".docx", ".jpg", ".jpeg", ".png"}
            )
            nombre_archivo = nombre_original
            ruta_relativa = os.path.relpath(ruta_abs, UPLOAD_FOLDER)
        except ValueError as err:
            flash(str(err), "danger")
            return redirect(url_for("accesos_personal", tab="comites"))

    conn = get_db()
    ensure_accesos_schema(conn)
    if miembro_id_raw.isdigit() and int(miembro_id_raw) > 0:
        miembro_id = int(miembro_id_raw)
        if ruta_relativa:
            conn.execute(
                """
                UPDATE comites_compra_miembros
                SET comite=?, nombres_apellidos=?, dni=?, cargo=?, resolucion=?,
                    nombre_archivo=?, ruta_archivo=?, observaciones=?, updated_at=CURRENT_TIMESTAMP
                WHERE id=?
                """,
                (comite, nombres_apellidos, dni, cargo, resolucion, nombre_archivo, ruta_relativa, observaciones, miembro_id),
            )
        else:
            conn.execute(
                """
                UPDATE comites_compra_miembros
                SET comite=?, nombres_apellidos=?, dni=?, cargo=?, resolucion=?,
                    observaciones=?, updated_at=CURRENT_TIMESTAMP
                WHERE id=?
                """,
                (comite, nombres_apellidos, dni, cargo, resolucion, observaciones, miembro_id),
            )
        flash(f"Integrante de {comite} actualizado correctamente.", "success")
    else:
        conn.execute(
            """
            INSERT INTO comites_compra_miembros (
                comite, nombres_apellidos, dni, cargo, resolucion, nombre_archivo, ruta_archivo, observaciones
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (comite, nombres_apellidos, dni, cargo, resolucion, nombre_archivo, ruta_relativa, observaciones),
        )
        flash(f"Integrante registrado en {comite}.", "success")

    conn.commit()
    conn.close()
    return redirect(url_for("accesos_personal", tab="comites"))


@app.route("/accesos-personal/comites/resolucion/<int:miembro_id>")
@permiso_requerido("accesos_personal", "ver")
@login_required
def descargar_resolucion_comite(miembro_id):
    conn = get_db()
    ensure_accesos_schema(conn)
    row = conn.execute(
        "SELECT nombre_archivo, ruta_archivo FROM comites_compra_miembros WHERE id = ?",
        (miembro_id,),
    ).fetchone()
    conn.close()
    if not row or not row["ruta_archivo"]:
        flash("No hay resolución adjunta para este integrante.", "warning")
        return redirect(url_for("accesos_personal", tab="comites"))
    ruta = os.path.join(UPLOAD_FOLDER, row["ruta_archivo"])
    if not os.path.isfile(ruta):
        flash("El archivo de resolución no se encuentra en el servidor.", "warning")
        return redirect(url_for("accesos_personal", tab="comites"))
    return send_file(ruta, as_attachment=True, download_name=row["nombre_archivo"] or "Resolucion.pdf")


@app.route("/accesos-personal/comites/eliminar/<int:miembro_id>", methods=["POST"])
@permiso_requerido("accesos_personal", "eliminar")
@login_required
def eliminar_miembro_comite(miembro_id):
    conn = get_db()
    ensure_accesos_schema(conn)
    row = conn.execute("SELECT ruta_archivo FROM comites_compra_miembros WHERE id = ?", (miembro_id,)).fetchone()
    if row and row["ruta_archivo"]:
        ruta = os.path.join(UPLOAD_FOLDER, row["ruta_archivo"])
        if os.path.isfile(ruta):
            try:
                os.remove(ruta)
            except OSError:
                pass
    conn.execute("DELETE FROM comites_compra_miembros WHERE id = ?", (miembro_id,))
    conn.commit()
    conn.close()
    flash("Integrante eliminado del comité.", "info")
    return redirect(url_for("accesos_personal", tab="comites"))


@app.route("/accesos-personal/excel")
@permiso_requerido("accesos_personal", "ver")
@login_required
def exportar_accesos_personal_excel():
    conn = get_db()
    personal_accesos = _obtener_accesos_personal_lista(conn)
    miembros_comites = [
        dict(r)
        for r in conn.execute("SELECT * FROM comites_compra_miembros ORDER BY comite ASC, id ASC").fetchall()
    ]
    conn.close()

    titulo = "REGISTRO DE ACCESOS DEL PERSONAL Y COMITÉS DE COMPRA - SISGEMOSI UT APURÍMAC"
    prefijo = "Accesos_Personal_Comites"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Accesos Personal"
    headers = ["N°", "Nombre del Personal", "DNI", "Cargo", "Correo Electrónico", "Acceso SGD", "OTROS / CLAVE"]
    row_offset = agregar_encabezado_pae_excel(ws, len(headers))
    r_title = row_offset + 1
    r_sub = row_offset + 2
    r_head = row_offset + 3

    ws.merge_cells(start_row=r_title, start_column=1, end_row=r_title, end_column=len(headers))
    ws.cell(row=r_title, column=1, value=titulo)
    ws.cell(row=r_title, column=1).font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    ws.cell(row=r_title, column=1).fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    ws.cell(row=r_title, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[r_title].height = 26

    ws.merge_cells(start_row=r_sub, start_column=1, end_row=r_sub, end_column=len(headers))
    ws.cell(row=r_sub, column=1, value=f"Generado: {datetime.now().strftime('%d/%m/%Y %H:%M')}  |  Total personal: {len(personal_accesos)}")
    ws.cell(row=r_sub, column=1).font = Font(name="Calibri", size=10, italic=True, color="1F4E79")
    ws.cell(row=r_sub, column=1).alignment = Alignment(horizontal="center", vertical="center")

    for c_num, h_txt in enumerate(headers, start=1):
        cell = ws.cell(row=r_head, column=c_num, value=h_txt)
        cell.fill = PatternFill(start_color="244062", end_color="244062", fill_type="solid")
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    cur_row = r_head + 1
    for idx, p in enumerate(personal_accesos, start=1):
        fila = [
            idx,
            p.get("nombre_completo") or "-",
            p.get("dni") or "-",
            p.get("cargo") or "-",
            p.get("correo_efectivo") or "-",
            p.get("acceso_sgd_efectivo") or "-",
            p.get("otros_clave") or "-",
        ]
        for c_num, val in enumerate(fila, start=1):
            ws.cell(row=cur_row, column=c_num, value=val)
        cur_row += 1

    for col in ws.columns:
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        max_len = max(len(str(cell.value or "")) for cell in col[r_head - 1:cur_row]) if cur_row >= r_head else 12
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 42)

    ws2 = wb.create_sheet("Comités de Compra")
    h2 = ["N°", "Comité", "Nombres y Apellidos", "DNI", "Cargo", "Resolución de Designación", "Archivo Adjunto"]
    ro2 = agregar_encabezado_pae_excel(ws2, len(h2))
    rt2, rh2 = ro2 + 1, ro2 + 2
    ws2.merge_cells(start_row=rt2, start_column=1, end_row=rt2, end_column=len(h2))
    ws2.cell(row=rt2, column=1, value=f"{titulo} - MIEMBROS DE LOS 4 COMITÉS DE COMPRA")
    ws2.cell(row=rt2, column=1).font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    ws2.cell(row=rt2, column=1).fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    ws2.cell(row=rt2, column=1).alignment = Alignment(horizontal="center", vertical="center")
    for c_num, h_txt in enumerate(h2, start=1):
        cell = ws2.cell(row=rh2, column=c_num, value=h_txt)
        cell.fill = PatternFill(start_color="244062", end_color="244062", fill_type="solid")
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    cr2 = rh2 + 1
    for idx, m in enumerate(miembros_comites, start=1):
        for c_num, val in enumerate([
            idx, m.get("comite") or "-", m.get("nombres_apellidos") or "-",
            m.get("dni") or "-", m.get("cargo") or "-",
            m.get("resolucion") or "-", m.get("nombre_archivo") or "Sin archivo",
        ], start=1):
            ws2.cell(row=cr2, column=c_num, value=val)
        cr2 += 1
    for col in ws2.columns:
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        max_len = max(len(str(cell.value or "")) for cell in col[rh2 - 1:cr2]) if cr2 >= rh2 else 12
        ws2.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 42)

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name=f"{prefijo}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    init_db()
    init_biblioteca_db()
    certificado = os.path.join("certificados", "sisgemosi-cert.pem")
    clave = os.path.join("certificados", "sisgemosi-key.pem")
    usar_https = os.getenv("SISGEMOSI_HTTPS", "1").strip().lower() in ("1", "true", "si", "yes")
    ssl_config = None
    if usar_https:
        certificados_disponibles = os.path.exists(certificado) and os.path.exists(clave)
        if PRODUCTION_MODE and not certificados_disponibles:
            raise RuntimeError("Producción requiere un certificado HTTPS real en certificados/.")
        ssl_config = (certificado, clave) if certificados_disponibles else "adhoc"
    host = "127.0.0.1" if PRODUCTION_MODE else "0.0.0.0"
    app.run(host=host, port=5000, debug=False, ssl_context=ssl_config)
