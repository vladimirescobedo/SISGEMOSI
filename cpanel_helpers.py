"""Utilidades de personalización total (CPanel) para SISGEMOSI.

Permite a cada usuario (y al administrador a nivel global) personalizar el orden,
anclaje al principio, visibilidad, etiquetas, descripciones, colores, íconos,
vista tipo escritorio/tarjetas y apariencia general del sistema.
"""

import copy
import json
import re

HEX_COLOR_RE = re.compile(r"^#[0-9a-fA-F]{6}$")
ICON_CLASS_RE = re.compile(r"^bi-[a-z0-9-]+$")

MODULOS_DEFECTO = [
    {
        "id": "prestamos",
        "href": "/prestamos",
        "permiso_modulo": "prestamos",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Préstamos",
        "titulo_inicio": "PRÉSTAMO DE EQUIPOS",
        "descripcion": "Control patrimonial de Móviles, Tokens, Informáticos y Mobiliario con actas automáticas.",
        "tooltip": "Gestión de préstamos de bienes",
        "icono": "bi-laptop",
        "color": "#0d6efd",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 1,
    },
    {
        "id": "bienes_patrimoniales",
        "href": "/bienes-patrimoniales",
        "permiso_modulo": "bienes_patrimoniales",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Bienes Patrimoniales CAD",
        "titulo_inicio": "BIENES PATRIMONIALES CAD",
        "descripcion": "Ubicación gráfica de bienes y ambientes en los pisos operativos de la UT Apurímac.",
        "tooltip": "Ubicación física de los bienes patrimoniales",
        "icono": "bi-geo-alt-fill",
        "color": "#d99b00",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 2,
    },
    {
        "id": "supervision_inventario",
        "href": "/supervision-inventario",
        "permiso_modulo": "bienes_patrimoniales",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Supervisión Inventario",
        "titulo_inicio": "SUPERVISIÓN INVENTARIO",
        "descripcion": "Checklist móvil oficina por oficina (Sí Existe / No Existe), responsable y sincronización con CAD.",
        "tooltip": "Checklist móvil de supervisión de inventario en oficina",
        "icono": "bi-clipboard2-check-fill",
        "color": "#198754",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 3,
    },
    {
        "id": "tokens",
        "href": "/tokens",
        "permiso_modulo": "tokens",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Gestión de Tokens",
        "titulo_inicio": "GESTIÓN DE TOKENS",
        "descripcion": "Control de certificados digitales, participantes externos y fechas de vigencia.",
        "tooltip": "Certificados y tokens digitales",
        "icono": "bi-key-fill",
        "color": "#087f9b",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 4,
    },
    {
        "id": "trabajadores",
        "href": "/trabajadores",
        "permiso_modulo": "personal",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Personal",
        "titulo_inicio": "PADRÓN DE PERSONAL",
        "descripcion": "Registro y padrón de servidores de la UT Apurímac con exportación a Excel, PDF y JPG.",
        "tooltip": "Padrón de personal",
        "icono": "bi-people-fill",
        "color": "#0dcaf0",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 5,
    },
    {
        "id": "cargos_asignaciones",
        "href": "/cargos-asignaciones",
        "permiso_modulo": "cargos_asignaciones",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Cargos y Sistemas Asignados",
        "titulo_inicio": "CARGOS Y SISTEMAS ASIGNADOS",
        "descripcion": "Matriz de accesos requeridos y reporte de sistemas por trabajador.",
        "tooltip": "Perfiles y accesos requeridos por cargo",
        "icono": "bi-person-lock",
        "color": "#0d6efd",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 6,
    },
    {
        "id": "actividades",
        "href": "/actividades",
        "permiso_modulo": "actividades",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Actividades TI",
        "titulo_inicio": "ACTIVIDADES TI (TASKS)",
        "descripcion": "Bitácora diaria, sincronización con Google Calendar y reportes mensuales.",
        "tooltip": "Bitácora de soporte TI",
        "icono": "bi-calendar-check-fill",
        "color": "#d99b00",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 7,
    },
    {
        "id": "gestion_documentaria",
        "href": "/gestion-documentaria",
        "permiso_modulo": "documentaria",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Gestión Documentaria",
        "titulo_inicio": "GESTIÓN DOCUMENTARIA",
        "descripcion": "Registro de cartas, informes, memorandos y análisis con numeración única y revisión con Gemini.",
        "tooltip": "Registro de documentos oficiales",
        "icono": "bi-folder-check",
        "color": "#198754",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 8,
    },
    {
        "id": "analista_documental",
        "href": "/analista-documental",
        "permiso_modulo": "documentaria",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Analista Documental",
        "titulo_inicio": "ANALISTA DOCUMENTAL",
        "descripcion": "Conecta documentos del SGD con análisis local, muestra relaciones con evidencias y seguimiento.",
        "tooltip": "Conexiones, referencias y análisis local de documentos SGD",
        "icono": "bi-diagram-3-fill",
        "color": "#157347",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 9,
    },
    {
        "id": "sgd",
        "href": "/sgd",
        "permiso_modulo": "sgd",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Monitor SGD",
        "titulo_inicio": "MONITOR DE SGD",
        "descripcion": "Matrices de documentos No Leídos y Recibidos con ranking y diagnóstico inteligente.",
        "tooltip": "Monitor del Sistema de Gestión Documental",
        "icono": "bi-file-earmark-bar-graph-fill",
        "color": "#dc3545",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 10,
    },
    {
        "id": "reportes",
        "href": "/reportes",
        "permiso_modulo": "reportes",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Reportes",
        "titulo_inicio": "REPORTES Y TRAZABILIDAD",
        "descripcion": "Historial de movimientos, estadísticas y exportación consolidada del sistema.",
        "tooltip": "Reportes y trazabilidad",
        "icono": "bi-bar-chart-fill",
        "color": "#6c757d",
        "anclado": False,
        "visible_inicio": False,
        "visible_nav": True,
        "orden": 11,
    },
    {
        "id": "biblioteca",
        "href": "/biblioteca",
        "permiso_modulo": "biblioteca",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Biblioteca PAE",
        "titulo_inicio": "BIBLIOTECA VIRTUAL PAE",
        "descripcion": "Ponencias, cursos, sesiones informativas y capacitaciones con reproducción directa de videos.",
        "tooltip": "Biblioteca virtual PAE",
        "icono": "bi-collection-play-fill",
        "color": "#e0a800",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 12,
    },
    {
        "id": "red",
        "href": "/red",
        "permiso_modulo": None,
        "permiso_accion": None,
        "solo_admin": True,
        "etiqueta_nav": "Monitor de Red",
        "titulo_inicio": "MONITOR DE RED",
        "descripcion": "Rastreo de equipos conectados (laptops, celulares, PCs), velocidad de internet, asignación y reportes.",
        "tooltip": "Monitor de red local, velocidad y asignación de equipos",
        "icono": "bi-hdd-network-fill",
        "color": "#087f9b",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 13,
    },
    {
        "id": "sistemas_operativos",
        "href": "/sistemas-operativos",
        "permiso_modulo": "sistemas_operativos",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Sistemas Operativos",
        "titulo_inicio": "SISTEMAS OPERATIVOS Y OFFICE",
        "descripcion": "Registro de versiones de Windows 10/11, Office y licencias (en oficina y fuera de oficina).",
        "tooltip": "Registro de Sistemas Operativos (Win 10/11) y versiones de Office",
        "icono": "bi-windows",
        "color": "#0284c7",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 14,
    },
    {
        "id": "accesos_personal",
        "href": "/accesos-personal",
        "permiso_modulo": "accesos_personal",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Accesos y Comités",
        "titulo_inicio": "ACCESOS DEL PERSONAL Y COMITÉS",
        "descripcion": "Correos, acceso SGD, claves/otros del personal y miembros de los 4 Comités de Compra.",
        "tooltip": "Accesos del personal (SGD / Otros) y 4 Comités de Compra",
        "icono": "bi-person-vcard-fill",
        "color": "#6f42c1",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 15,
    },
    {
        "id": "pausa_activa",
        "href": "/pausa-activa",
        "permiso_modulo": "pausa_activa",
        "permiso_accion": "ver",
        "solo_admin": False,
        "etiqueta_nav": "Pausa Activa",
        "titulo_inicio": "PAUSA ACTIVA",
        "descripcion": "Juegos breves y silenciosos para despejarte y volver al trabajo.",
        "tooltip": "Pausas breves con juegos tranquilos",
        "icono": "bi-universal-access-circle",
        "color": "#0f766e",
        "anclado": False,
        "visible_inicio": True,
        "visible_nav": True,
        "orden": 16,
    },
]

APARIENCIA_DEFECTO = {
    "nombre_sistema": "SISGEMOSI - UT - PAE",
    "titulo_banner": "SISTEMA DE GESTIÓN DE MÓDULOS DE SOPORTE INFORMÁTICO UT APURÍMAC",
    "badge_1": "PROGRAMA NACIONAL DE ALIMENTACIÓN ESCOLAR - PAE",
    "badge_2": "UT APURÍMAC",
    "subtitulo_banner": "Portal institucional unificado para el control patrimonial, padrón de personal, bitácora TI y monitoreo de expedientes SGD.",
    "navbar_color": "#102a43",
    "navbar_color_2": "#075985",
    "accent_color": "#f59e0b",
    "fondo_estilo": "grid",
    "fondo_color": "#bdc7ca",
    "vista_inicio": "tarjetas",
    "columnas_inicio": 6,
    "mostrar_banner": True,
}

ICONOS_CPANEL = [
    ("bi-laptop", "Laptop"),
    ("bi-pc-display", "Computadora"),
    ("bi-phone", "Celular"),
    ("bi-key-fill", "Token / Llave"),
    ("bi-geo-alt-fill", "Ubicación / CAD"),
    ("bi-clipboard2-check-fill", "Checklist"),
    ("bi-people-fill", "Personal"),
    ("bi-person-lock", "Accesos / Cargos"),
    ("bi-calendar-check-fill", "Calendario / Tareas"),
    ("bi-folder-check", "Documentos"),
    ("bi-diagram-3-fill", "Conexiones"),
    ("bi-file-earmark-bar-graph-fill", "Monitor SGD"),
    ("bi-bar-chart-fill", "Reportes"),
    ("bi-collection-play-fill", "Biblioteca Video"),
    ("bi-hdd-network-fill", "Red / Servidor"),
    ("bi-shield-check", "Seguridad"),
    ("bi-gear-fill", "Configuración"),
    ("bi-sliders", "Controles"),
    ("bi-box-seam", "Inventario / Caja"),
    ("bi-cpu-fill", "Procesador / TI"),
    ("bi-router-fill", "Router / Red"),
    ("bi-database-fill", "Base de Datos"),
    ("bi-file-earmark-text-fill", "Archivo / Acta"),
    ("bi-journal-bookmark-fill", "Bitácora"),
    ("bi-award-fill", "Certificado"),
    ("bi-bell-fill", "Alertas"),
    ("bi-bookmark-star-fill", "Destacado"),
    ("bi-briefcase-fill", "Gestión"),
    ("bi-building", "Sede / Oficina"),
    ("bi-camera-video-fill", "Video"),
    ("bi-card-checklist", "Lista"),
    ("bi-check2-square", "Verificación"),
    ("bi-cloud-check-fill", "Nube"),
    ("bi-compass-fill", "Explorar"),
    ("bi-display", "Monitor"),
    ("bi-envelope-fill", "Correo"),
    ("bi-file-earmark-pdf-fill", "PDF"),
    ("bi-graph-up-arrow", "Estadísticas"),
    ("bi-house-door-fill", "Inicio"),
    ("bi-lightning-charge-fill", "Rápido"),
    ("bi-lock-fill", "Candado"),
    ("bi-pin-angle-fill", "Anclado"),
    ("bi-qr-code-scan", "Escáner QR"),
    ("bi-speedometer2", "Tablero"),
    ("bi-star-fill", "Favorito"),
    ("bi-tags-fill", "Etiquetas"),
    ("bi-tools", "Soporte TI"),
    ("bi-truck", "Logística"),
    ("bi-windows", "Windows / SO"),
    ("bi-person-vcard-fill", "Accesos / Credenciales"),
    ("bi-universal-access-circle", "Pausa activa"),
]


def ensure_cpanel_schema(conn):
    """Crea la tabla de configuración CPanel si aún no existe."""
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS configuracion_cpanel (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            scope TEXT UNIQUE NOT NULL,
            config_json TEXT NOT NULL,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    conn.commit()


def _limpiar_color(valor, defecto):
    val = str(valor or "").strip()
    return val if HEX_COLOR_RE.match(val) else defecto


def _limpiar_icono(valor, defecto):
    val = str(valor or "").strip()
    return val if ICON_CLASS_RE.match(val) else defecto


def _limpiar_texto(valor, defecto, max_len=160):
    val = str(valor if valor is not None else "").strip()
    return val[:max_len] if val else defecto


def _fusionar_config(raw_dict):
    """Fusiona un diccionario guardado con los valores por defecto del sistema."""
    raw = raw_dict if isinstance(raw_dict, dict) else {}
    ap_raw = raw.get("apariencia") if isinstance(raw.get("apariencia"), dict) else {}

    apariencia = {
        "nombre_sistema": _limpiar_texto(ap_raw.get("nombre_sistema"), APARIENCIA_DEFECTO["nombre_sistema"], 80),
        "titulo_banner": _limpiar_texto(ap_raw.get("titulo_banner"), APARIENCIA_DEFECTO["titulo_banner"], 180),
        "badge_1": _limpiar_texto(ap_raw.get("badge_1"), APARIENCIA_DEFECTO["badge_1"], 100),
        "badge_2": _limpiar_texto(ap_raw.get("badge_2"), APARIENCIA_DEFECTO["badge_2"], 60),
        "subtitulo_banner": _limpiar_texto(ap_raw.get("subtitulo_banner"), APARIENCIA_DEFECTO["subtitulo_banner"], 260),
        "navbar_color": _limpiar_color(ap_raw.get("navbar_color"), APARIENCIA_DEFECTO["navbar_color"]),
        "navbar_color_2": _limpiar_color(ap_raw.get("navbar_color_2"), APARIENCIA_DEFECTO["navbar_color_2"]),
        "accent_color": _limpiar_color(ap_raw.get("accent_color"), APARIENCIA_DEFECTO["accent_color"]),
        "fondo_estilo": ap_raw.get("fondo_estilo") if ap_raw.get("fondo_estilo") in ("grid", "solid", "gradient") else APARIENCIA_DEFECTO["fondo_estilo"],
        "fondo_color": _limpiar_color(ap_raw.get("fondo_color"), APARIENCIA_DEFECTO["fondo_color"]),
        "vista_inicio": ap_raw.get("vista_inicio") if ap_raw.get("vista_inicio") in ("tarjetas", "iconos", "compacto") else APARIENCIA_DEFECTO["vista_inicio"],
        "columnas_inicio": int(ap_raw.get("columnas_inicio")) if str(ap_raw.get("columnas_inicio") or "") in ("2", "3", "4", "6") else APARIENCIA_DEFECTO["columnas_inicio"],
        "mostrar_banner": bool(ap_raw.get("mostrar_banner")) if "mostrar_banner" in ap_raw else APARIENCIA_DEFECTO["mostrar_banner"],
    }

    modulos_guardados = {}
    for item in (raw.get("modulos") or []):
        if isinstance(item, dict) and item.get("id"):
            modulos_guardados[str(item["id"])] = item

    modulos = []
    for base in MODULOS_DEFECTO:
        m = copy.deepcopy(base)
        g = modulos_guardados.get(m["id"])
        if g:
            m["etiqueta_nav"] = _limpiar_texto(g.get("etiqueta_nav"), m["etiqueta_nav"], 60)
            m["titulo_inicio"] = _limpiar_texto(g.get("titulo_inicio"), m["titulo_inicio"], 80)
            m["descripcion"] = _limpiar_texto(g.get("descripcion"), m["descripcion"], 220)
            m["icono"] = _limpiar_icono(g.get("icono"), m["icono"])
            m["color"] = _limpiar_color(g.get("color"), m["color"])
            m["anclado"] = bool(g.get("anclado", m["anclado"]))
            m["visible_inicio"] = bool(g.get("visible_inicio", m["visible_inicio"]))
            m["visible_nav"] = bool(g.get("visible_nav", m["visible_nav"]))
            try:
                m["orden"] = int(g.get("orden", m["orden"]))
            except (TypeError, ValueError):
                pass
        modulos.append(m)

    modulos.sort(key=lambda x: (0 if x["anclado"] else 1, x["orden"], x["id"]))
    for idx, m in enumerate(modulos, start=1):
        m["orden"] = idx

    return {"apariencia": apariencia, "modulos": modulos}


def obtener_config_cpanel(conn, usuario_id=None):
    """Obtiene la configuración CPanel del usuario o la plantilla global/por defecto."""
    ensure_cpanel_schema(conn)
    scopes = [f"USER_{usuario_id}", "GLOBAL"] if usuario_id else ["GLOBAL"]
    for scope in scopes:
        row = conn.execute(
            "SELECT config_json FROM configuracion_cpanel WHERE scope = ?",
            (scope,),
        ).fetchone()
        if row and row["config_json"]:
            try:
                parsed = json.loads(row["config_json"])
                cfg = _fusionar_config(parsed)
                cfg["scope_activo"] = scope
                return cfg
            except (TypeError, ValueError):
                pass
    cfg = _fusionar_config({})
    cfg["scope_activo"] = "DEFAULT"
    return cfg


def guardar_config_cpanel(conn, scope, payload):
    """Valida, fusiona y guarda la configuración CPanel en SQLite."""
    ensure_cpanel_schema(conn)
    normalizado = _fusionar_config(payload)
    json_txt = json.dumps(
        {"apariencia": normalizado["apariencia"], "modulos": normalizado["modulos"]},
        ensure_ascii=False,
    )
    conn.execute(
        """
        INSERT INTO configuracion_cpanel (scope, config_json, updated_at)
        VALUES (?, ?, CURRENT_TIMESTAMP)
        ON CONFLICT(scope) DO UPDATE SET
            config_json = excluded.config_json,
            updated_at = CURRENT_TIMESTAMP
        """,
        (scope, json_txt),
    )
    conn.commit()
    normalizado["scope_activo"] = scope
    return normalizado


def restaurar_config_cpanel(conn, scope):
    """Elimina la configuración personalizada de un scope para restaurar el defecto."""
    ensure_cpanel_schema(conn)
    conn.execute("DELETE FROM configuracion_cpanel WHERE scope = ?", (scope,))
    conn.commit()
