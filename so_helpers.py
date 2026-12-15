"""Utilidades y esquema de base de datos para el Registro de Sistemas Operativos, Office y Backups NAS."""

import calendar
from datetime import date, datetime, timedelta

SISTEMAS_OPERATIVOS = [
    "Windows 11",
    "Windows 10",
    "Windows 8.1",
    "Windows 7",
    "Linux / Ubuntu",
    "macOS",
    "Otro",
    "No verificado",
]

EDICIONES_SO = [
    "Pro",
    "Home",
    "Home Single Language",
    "Enterprise",
    "Education",
    "LTSC",
    "Otra",
]

VERSIONES_OFFICE = [
    "Microsoft 365",
    "Office 2024",
    "Office 2021",
    "Office 2019",
    "Office 2016",
    "Office 2013",
    "Office 2010",
    "LibreOffice",
    "Sin Office",
    "Otro",
    "No verificado",
]

MODALIDADES_TRABAJO = [
    "EN OFICINA",
    "FUERA DE OFICINA / REMOTO",
    "MIXTO / CAMPO",
]

TIPOS_EQUIPO_SO = [
    "LAPTOP",
    "PC ESCRITORIO",
    "ALL-IN-ONE",
    "WORKSTATION",
    "OTRO",
]

ESTADOS_LICENCIA = [
    "ACTIVADO / LICENCIADO",
    "PENDIENTE DE ACTIVACIÓN",
    "SIN LICENCIA",
    "NO APLICA",
    "No verificado",
]

TIPOS_BACKUP = [
    "COMPLETO",
    "INCREMENTAL",
    "IMAGEN SISTEMA",
    "CARPETAS USUARIO",
]

ESTADOS_BACKUP = [
    "EXITOSO",
    "CON OBSERVACIONES",
    "PENDIENTE",
    "FALLIDO",
]

MESES_ES = (
    "", "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
)


def ensure_so_schema(conn):
    """Crea las tablas de sistemas operativos, backups en NAS y programación mensual."""
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS registro_sistemas_operativos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            trabajador_id INTEGER,
            responsable_nombre TEXT NOT NULL,
            responsable_dni TEXT,
            responsable_cargo TEXT,
            modalidad_trabajo TEXT NOT NULL DEFAULT 'EN OFICINA',
            sede_ubicacion TEXT,
            equipo_id INTEGER,
            origen_equipo TEXT NOT NULL DEFAULT 'INSTITUCIONAL',
            tipo_equipo TEXT NOT NULL DEFAULT 'LAPTOP',
            codigo_patrimonial TEXT,
            marca TEXT,
            modelo TEXT,
            numero_serie TEXT,
            nombre_equipo TEXT,
            ip_address TEXT,
            sistema_operativo TEXT NOT NULL,
            edicion_so TEXT,
            version_compilacion TEXT,
            arquitectura TEXT DEFAULT '64 bits',
            estado_licencia_so TEXT DEFAULT 'ACTIVADO / LICENCIADO',
            version_office TEXT NOT NULL DEFAULT 'Microsoft 365',
            estado_licencia_office TEXT DEFAULT 'ACTIVADO / LICENCIADO',
            fecha_verificacion TEXT,
            observaciones TEXT,
            usuario_registro_id INTEGER,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    columnas_so = {
        row[1] for row in conn.execute("PRAGMA table_info(registro_sistemas_operativos)").fetchall()
    }
    if "ip_address" not in columnas_so:
        conn.execute("ALTER TABLE registro_sistemas_operativos ADD COLUMN ip_address TEXT")

    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS registro_backups_nas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            so_registro_id INTEGER,
            equipo_nombre TEXT NOT NULL,
            codigo_patrimonial TEXT,
            responsable_nombre TEXT,
            ruta_nas TEXT NOT NULL DEFAULT '\\\\NAS-OFICINA\\Backups',
            carpeta_destino TEXT,
            tipo_backup TEXT NOT NULL DEFAULT 'COMPLETO',
            tamano_gb REAL,
            fecha_backup TEXT NOT NULL,
            proximo_backup TEXT,
            estado_backup TEXT NOT NULL DEFAULT 'EXITOSO',
            verificado_por TEXT,
            observaciones TEXT,
            usuario_registro_id INTEGER,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS config_backup_mensual (
            id INTEGER PRIMARY KEY CHECK (id = 1),
            nas_nombre TEXT NOT NULL DEFAULT 'NAS OFICINA PAE',
            nas_ruta TEXT NOT NULL DEFAULT '\\\\NAS-OFICINA\\Backups',
            dia_del_mes INTEGER NOT NULL DEFAULT 25,
            dias_recordatorio INTEGER NOT NULL DEFAULT 2,
            hora_programada TEXT NOT NULL DEFAULT '16:00',
            activo INTEGER NOT NULL DEFAULT 1,
            ultimo_mes_generado TEXT
        )
        """
    )
    conn.execute(
        """
        INSERT OR IGNORE INTO config_backup_mensual (id, nas_nombre, nas_ruta, dia_del_mes, dias_recordatorio, hora_programada, activo)
        VALUES (1, 'NAS OFICINA PAE', '\\\\NAS-OFICINA\\Backups', 25, 2, '16:00', 1)
        """
    )
    conn.commit()


def obtener_config_backup_mensual(conn):
    """Retorna la configuración de programación mensual de backup en NAS."""
    ensure_so_schema(conn)
    row = conn.execute("SELECT * FROM config_backup_mensual WHERE id = 1").fetchone()
    return dict(row) if row else {
        "id": 1,
        "nas_nombre": "NAS OFICINA PAE",
        "nas_ruta": "\\\\NAS-OFICINA\\Backups",
        "dia_del_mes": 25,
        "dias_recordatorio": 2,
        "hora_programada": "16:00",
        "activo": 1,
        "ultimo_mes_generado": "",
    }


def _fecha_programada_mes(anio, mes, dia_deseado):
    ultimo_dia = calendar.monthrange(anio, mes)[1]
    dia_real = max(1, min(int(dia_deseado or 25), ultimo_dia))
    return date(anio, mes, dia_real)


def asegurar_tarea_mensual_backup_nas(conn, usuario_id=None, forzar=False):
    """Genera automáticamente la tarea mensual de Backup NAS en actividades_soporte (Tareas TI)."""
    cfg = obtener_config_backup_mensual(conn)
    if not cfg.get("activo") and not forzar:
        return None

    hoy = date.today()
    mes_key = hoy.strftime("%Y-%m")
    fecha_prog = _fecha_programada_mes(hoy.year, hoy.month, cfg.get("dia_del_mes", 25))
    fecha_iso = fecha_prog.isoformat()
    mes_nombre = MESES_ES[hoy.month]
    dias_rec = int(cfg.get("dias_recordatorio") or 2)
    nas_nombre = cfg.get("nas_nombre") or "NAS OFICINA PAE"
    nas_ruta = cfg.get("nas_ruta") or "\\\\NAS-OFICINA\\Backups"
    hora_ini = cfg.get("hora_programada") or "16:00"
    try:
        h_dt = datetime.strptime(hora_ini, "%H:%M") + timedelta(hours=1, minutes=30)
        hora_fin = h_dt.strftime("%H:%M")
    except ValueError:
        hora_ini = "16:00"
        hora_fin = "17:30"

    titulo_esperado = f"Backup Mensual en NAS ({nas_nombre}) - {mes_nombre} {hoy.year}"
    descripcion_esperada = (
        f"Efectuar respaldo mensual en el NAS de oficina ({nas_nombre} | Ruta: {nas_ruta}) "
        f"de las máquinas que trabajan en oficina. Recordatorio configurado: {dias_rec} días antes."
    )

    existe = conn.execute(
        """
        SELECT id FROM actividades_soporte
        WHERE titulo LIKE 'Backup Mensual en NAS%'
          AND strftime('%Y-%m', fecha_programada) = ?
        LIMIT 1
        """,
        (mes_key,),
    ).fetchone()

    if existe:
        if forzar:
            conn.execute(
                """
                UPDATE actividades_soporte
                SET titulo = ?, descripcion = ?, fecha_programada = ?, hora_inicio = ?, hora_fin = ?
                WHERE id = ? AND estado != 'COMPLETADA'
                """,
                (titulo_esperado, descripcion_esperada, fecha_iso, hora_ini, hora_fin, existe["id"]),
            )
            conn.execute(
                "UPDATE config_backup_mensual SET ultimo_mes_generado = ? WHERE id = 1",
                (mes_key,),
            )
            conn.commit()
        return existe["id"]

    # Buscar un usuario administrador si no se pasó usuario_id
    uid = usuario_id
    if not uid:
        adm = conn.execute("SELECT id FROM usuarios_sistema ORDER BY id ASC LIMIT 1").fetchone()
        uid = adm["id"] if adm else 1

    cur = conn.execute(
        """
        INSERT INTO actividades_soporte (
            titulo, descripcion, categoria, area_solicitante, prioridad, estado,
            fecha_programada, hora_inicio, hora_fin, usuario_id
        ) VALUES (?, ?, 'SOPORTE TECNICO', 'UTI - Oficina (NAS)', 'ALTA', 'PENDIENTE', ?, ?, ?, ?)
        """,
        (titulo_esperado, descripcion_esperada, fecha_iso, hora_ini, hora_fin, uid),
    )
    conn.execute(
        "UPDATE config_backup_mensual SET ultimo_mes_generado = ? WHERE id = 1",
        (mes_key,),
    )
    conn.commit()
    return cur.lastrowid


def obtener_alerta_backup_nas(conn):
    """Retorna alerta activa si falta <= dias_recordatorio (2 días) o si ya venció la tarea mensual de Backup NAS."""
    try:
        cfg = obtener_config_backup_mensual(conn)
        if not cfg.get("activo"):
            return None
        dias_rec = int(cfg.get("dias_recordatorio") or 2)
        hoy = date.today()
        limite = (hoy + timedelta(days=dias_rec)).isoformat()
        row = conn.execute(
            """
            SELECT id, titulo, fecha_programada, estado
            FROM actividades_soporte
            WHERE titulo LIKE 'Backup Mensual en NAS%'
              AND estado IN ('PENDIENTE', 'EN PROGRESO')
              AND fecha_programada <= ?
            ORDER BY fecha_programada ASC
            LIMIT 1
            """,
            (limite,),
        ).fetchone()
        if not row:
            return None
        f_prog = date.fromisoformat(str(row["fecha_programada"])[:10])
        dias_restantes = (f_prog - hoy).days
        return {
            "tarea_id": row["id"],
            "titulo": row["titulo"],
            "fecha_programada": row["fecha_programada"],
            "estado": row["estado"],
            "dias_restantes": dias_restantes,
            "dias_recordatorio": dias_rec,
            "vencida": dias_restantes < 0,
            "nas_nombre": cfg.get("nas_nombre") or "NAS OFICINA PAE",
            "nas_ruta": cfg.get("nas_ruta") or "\\\\NAS-OFICINA\\Backups",
        }
    except Exception:
        return None
