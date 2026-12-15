"""Utilidades y esquema de base de datos para Accesos del Personal y Comités de Compra."""

COMITES_COMPRA = [
    "COMITE 1",
    "COMITE 2",
    "COMITE 3",
    "COMITE 4",
]


def calcular_acceso_sgd(correo):
    """Extrae el usuario SGD quitando el '@' y todo lo que le sigue."""
    texto = str(correo or "").strip()
    if not texto:
        return ""
    if "@" in texto:
        return texto.split("@", 1)[0].strip().upper()
    return texto.upper()


def ensure_accesos_schema(conn):
    """Crea las tablas accesos_personal y comites_compra_miembros si no existen."""
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS accesos_personal (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            trabajador_id INTEGER UNIQUE NOT NULL,
            correo_electronico TEXT,
            acceso_sgd TEXT,
            otros_clave TEXT,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS comites_compra_miembros (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            comite TEXT NOT NULL,
            nombres_apellidos TEXT NOT NULL,
            dni TEXT NOT NULL,
            cargo TEXT NOT NULL,
            resolucion TEXT,
            nombre_archivo TEXT,
            ruta_archivo TEXT,
            observaciones TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
        """
    )
    conn.commit()
