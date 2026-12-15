"""Servicio de análisis documental con Gemini y persistencia local en SQLite.

Escanea los archivos PDF ubicados en la carpeta temporal configurada
(por defecto ``C:\\Users\\QALIWARMA\\Documents\\TDOCUMENTOS\\TEMP``), extrae su
texto y solicita a Gemini identificar qué informa, qué pide/solicita, su
encabezado y las referencias a documentos anteriores o temas comunes.

Toda la información se guarda en ``analista_documentos`` y ``analista_conexiones``
para conservar el historial incluso cuando la carpeta TEMP se limpia.
"""

import base64
import hashlib
import json
import os
import re
import unicodedata
import urllib.error
import urllib.request
from pathlib import Path

from pypdf import PdfReader

from database import normalizar_texto_busqueda


DEFAULT_TEMP_DIR = os.environ.get(
    "ANALISTA_TEMP_DIR",
    r"C:\Users\QALIWARMA\Documents\TDOCUMENTOS\TEMP",
)
GEMINI_MODEL = os.environ.get("ANALISTA_GEMINI_MODEL", "gemini-2.5-flash")
_GEMINI_CANDIDATE_MODELS = (
    "gemini-2.5-flash",
    "gemini-2.5-flash-lite",
    "gemini-2.0-flash",
)
_MODEL_CACHE = {}
MAX_EXTRACTED_CHARS = 40_000
MAX_GEMINI_INLINE_PDF_BYTES = 18 * 1024 * 1024

_DOC_NUMBER_REGEX = re.compile(
    r"\b("
    r"(?:MEMORANDO|MEMORANDUM|INFORME|CARTA|OFICIO|RESOLUCION|RESOLUCIÓN|PROVEIDO|PROVEÍDO)"
    r"(?:\s+(?:MULTIPLE|MÚLTIPLE|CIRCULAR|TECNICO|TÉCNICO))?"
    r"\s*(?:N[.º°o]\s*)?\d{1,5}(?:[-/][A-Z0-9.]+){1,6}"
    r"|"
    r"\d{3,5}[-/]\d{4}[-/][A-Z0-9./-]{2,}"
    r")\b",
    re.IGNORECASE,
)

_STOPWORDS_ES = {
    "de", "la", "el", "en", "y", "a", "los", "las", "del", "al", "por", "para",
    "con", "sin", "sobre", "entre", "ante", "se", "su", "sus", "un", "una",
    "unos", "unas", "que", "como", "mas", "pero", "o", "u", "e", "es", "son",
    "fue", "ha", "han", "ser", "estar", "este", "esta", "estos", "estas",
    "medio", "presente", "mediante", "asunto", "referencia", "memorando",
    "informe", "carta", "oficio", "proveido", "documento", "solicitud", "atencion",
    "unidad", "territorial", "apurimac", "abancay", "programa", "alimentacion",
    "escolar", "midis", "pnaeqw", "utapur", "pae", "jrqc", "ano", "2024", "2025", "2026",
}


class AnalistaDocumentalError(Exception):
    """Error controlado del servicio de análisis documental."""


def obtener_configuracion_analista(conn):
    """Obtiene la carpeta origen y la API key de Gemini desde BD o entorno."""
    carpeta = DEFAULT_TEMP_DIR
    api_key = (os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY") or "").strip()

    filas = conn.execute(
        "SELECT clave, valor FROM configuraciones_sistema WHERE clave IN (?, ?)",
        ("analista_temp_dir", "gemini_api_key"),
    ).fetchall()
    config_map = {fila["clave"]: (fila["valor"] or "").strip() for fila in filas}

    if config_map.get("analista_temp_dir"):
        carpeta = config_map["analista_temp_dir"]
    if not api_key and config_map.get("gemini_api_key"):
        api_key = config_map["gemini_api_key"]

    return {
        "temp_dir": carpeta,
        "gemini_api_key": api_key,
        "gemini_ready": bool(api_key),
        "gemini_model": GEMINI_MODEL,
    }


def guardar_configuracion_analista(conn, temp_dir=None, gemini_api_key=None):
    """Guarda la configuración de carpeta TEMP y clave API de Gemini en BD."""
    if temp_dir is not None:
        valor_dir = str(temp_dir).strip() or DEFAULT_TEMP_DIR
        conn.execute(
            """
            INSERT INTO configuraciones_sistema (clave, valor)
            VALUES (?, ?)
            ON CONFLICT(clave) DO UPDATE SET valor = excluded.valor
            """,
            ("analista_temp_dir", valor_dir),
        )
    if gemini_api_key is not None and str(gemini_api_key).strip():
        conn.execute(
            """
            INSERT INTO configuraciones_sistema (clave, valor)
            VALUES (?, ?)
            ON CONFLICT(clave) DO UPDATE SET valor = excluded.valor
            """,
            ("gemini_api_key", str(gemini_api_key).strip()),
        )
    conn.commit()


def calcular_sha256(ruta_archivo):
    """Calcula el hash SHA-256 de un archivo para evitar duplicados."""
    hasher = hashlib.sha256()
    with open(ruta_archivo, "rb") as fh:
        for bloque in iter(lambda: fh.read(65536), b""):
            hasher.update(bloque)
    return hasher.hexdigest()


def normalizar_numero_documento(valor):
    """Normaliza un número de documento para comparar referencias con precisión."""
    texto = unicodedata.normalize("NFKD", str(valor or ""))
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch)).upper()
    texto = re.sub(r"\bN[.º°O]?\s*", "", texto)
    texto = re.sub(r"[^A-Z0-9/-]+", " ", texto)
    return re.sub(r"\s+", " ", texto).strip()


def _extraer_codigo_corto(valor):
    """Extrae la parte numérica/código (ej. '045-2026-MIDIS/...') de un documento."""
    norm = normalizar_numero_documento(valor)
    m = re.search(r"(\d{2,5}[-/][A-Z0-9./-]{3,})", norm)
    return m.group(1) if m else norm


def extraer_texto_pdf(ruta_pdf):
    """Extrae texto plano de todas las páginas legibles de un PDF."""
    try:
        reader = PdfReader(str(ruta_pdf))
    except Exception:
        return ""

    partes = []
    acumulado = 0
    for page in reader.pages:
        try:
            txt = page.extract_text() or ""
        except Exception:
            txt = ""
        txt = txt.strip()
        if txt:
            partes.append(txt)
            acumulado += len(txt)
            if acumulado >= MAX_EXTRACTED_CHARS:
                break
    return "\n\n".join(partes)[:MAX_EXTRACTED_CHARS]


def _extraer_campo_encabezado(texto, etiquetas):
    """Extrae el valor de un campo de encabezado (DE, PARA, ASUNTO, REFERENCIA, FECHA)."""
    patron = r"(?:^|\n)\s*(?:" + "|".join(etiquetas) + r")\s*:\s*(.+?)(?=\n\s*(?:A|DE|PARA|ASUNTO|REFERENCIA|REF\.?|FECHA)\s*:|\n\s*\n|$)"
    m = re.search(patron, texto, re.IGNORECASE | re.DOTALL)
    if not m:
        return ""
    valor = re.sub(r"\s+", " ", m.group(1)).strip()
    return valor[:400]


def extraer_metadatos_locales(texto, nombre_archivo):
    """Extrae metadatos institucionales y referencias mediante reglas locales."""
    encabezado = (texto or "")[:3500]
    numeros = [m.group(1).strip() for m in _DOC_NUMBER_REGEX.finditer(encabezado)]
    numero_propio = numeros[0] if numeros else Path(nombre_archivo).stem

    tipo_doc = "DOCUMENTO"
    fuente_tipo = (numero_propio + " " + encabezado[:500]).upper()
    for candidato in ("MEMORANDO", "INFORME", "CARTA", "OFICIO", "RESOLUCION", "RESOLUCIÓN", "PROVEIDO", "PROVEÍDO"):
        if candidato in fuente_tipo:
            tipo_doc = normalizar_texto_busqueda(candidato).upper()
            break

    remitente = _extraer_campo_encabezado(encabezado, [r"DE"])
    destinatario = _extraer_campo_encabezado(encabezado, [r"PARA", r"A"])
    asunto = _extraer_campo_encabezado(encabezado, [r"ASUNTO"])
    referencia_enc = _extraer_campo_encabezado(encabezado, [r"REFERENCIA", r"REF\.?"])
    fecha_doc = _extraer_campo_encabezado(encabezado, [r"FECHA"])

    if not fecha_doc:
        m_fecha = re.search(r"\b(\d{1,2}\s+de\s+[a-zA-Z]+\s+de(?:l)?\s+\d{4}|\d{2}/\d{2}/\d{4})\b", encabezado, re.IGNORECASE)
        if m_fecha:
            fecha_doc = m_fecha.group(1)

    refs = []
    seen_refs = set()
    propio_norm = _extraer_codigo_corto(numero_propio)
    for fuente in (referencia_enc, texto or ""):
        for m in _DOC_NUMBER_REGEX.finditer(fuente):
            cand = m.group(1).strip()
            cand_norm = _extraer_codigo_corto(cand)
            if cand_norm and cand_norm != propio_norm and cand_norm not in seen_refs:
                seen_refs.add(cand_norm)
                refs.append(cand)

    # Heurística básica para qué informa / qué solicita cuando no hay Gemini
    lineas_informa = []
    lineas_pide = []
    for linea in (texto or "").splitlines():
        l_clean = linea.strip()
        if len(l_clean) < 15:
            continue
        l_low = normalizar_texto_busqueda(l_clean)
        if any(v in l_low for v in ("solicito", "solicita", "requiero", "requiere", "pido", "pide", "autorice", "sirvase", "disponga", "remitir")):
            if len(lineas_pide) < 3:
                lineas_pide.append(l_clean)
        elif any(v in l_low for v in ("informo", "informa", "comunico", "comunica", "remito", "remite", "cumplo con", "hago de conocimiento")):
            if len(lineas_informa) < 3:
                lineas_informa.append(l_clean)

    tema_central = asunto or Path(nombre_archivo).stem
    palabras_clave = _extraer_terminos_tema(f"{tema_central} {referencia_enc}")[:8]

    return {
        "tipo_documento": tipo_doc,
        "numero_documento": numero_propio,
        "fecha_documento": fecha_doc,
        "remitente": remitente,
        "destinatario": destinatario,
        "asunto": asunto,
        "referencia_encabezado": referencia_enc,
        "referencias_detectadas": refs,
        "que_informa": " ".join(lineas_informa) if lineas_informa else (asunto or "Contenido extraído localmente; configure Gemini para resumen detallado."),
        "que_pide_solicita": " ".join(lineas_pide) if lineas_pide else "No se detectó solicitud explícita en análisis local.",
        "tema_central": tema_central,
        "palabras_clave": palabras_clave,
        "resumen": asunto or "Documento indexado localmente.",
    }


def _extraer_json_de_respuesta(texto_respuesta):
    """Limpia bloques markdown y parsea el JSON devuelto por Gemini."""
    limpio = (texto_respuesta or "").strip()
    if limpio.startswith("```"):
        limpio = re.sub(r"^```(?:json)?\s*", "", limpio)
        limpio = re.sub(r"\s*```$", "", limpio)
    return json.loads(limpio)


def _descubrir_modelos_gemini(api_key):
    """Consulta modelos disponibles para generateContent y los ordena por prioridad."""
    if api_key in _MODEL_CACHE:
        return _MODEL_CACHE[api_key]

    modelos = list(_GEMINI_CANDIDATE_MODELS)
    try:
        req = urllib.request.Request(
            "https://generativelanguage.googleapis.com/v1beta/models",
            headers={"x-goog-api-key": api_key},
            method="GET",
        )
        with urllib.request.urlopen(req, timeout=12) as resp:
            info = json.loads(resp.read().decode("utf-8"))
        disponibles = []
        for m in info.get("models") or []:
            methods = m.get("supportedGenerationMethods") or []
            name = (m.get("name") or "").replace("models/", "")
            if "generateContent" in methods and "flash" in name.lower():
                disponibles.append(name)
        if disponibles:
            prioridad = [c for c in _GEMINI_CANDIDATE_MODELS if c in disponibles]
            otros = [d for d in disponibles if d not in prioridad]
            modelos = prioridad + otros
    except Exception:
        pass

    _MODEL_CACHE[api_key] = modelos
    return modelos


def _llamar_gemini_generate_content(api_key, body, timeout=25):
    """Invoca generateContent probando modelos activos y devolviendo detalle en errores."""
    modelos = _descubrir_modelos_gemini(api_key)
    ultimo_error = "Sin respuesta de Gemini"
    for modelo in modelos:
        endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/{modelo}:generateContent"
        req = urllib.request.Request(
            endpoint,
            data=json.dumps(body).encode("utf-8"),
            headers={
                "Content-Type": "application/json",
                "x-goog-api-key": api_key,
            },
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return json.loads(resp.read().decode("utf-8")), modelo
        except urllib.error.HTTPError as exc:
            detalle = ""
            try:
                detalle = exc.read().decode("utf-8", errors="ignore")[:220]
            except Exception:
                pass
            ultimo_error = f"HTTP {exc.code} ({modelo}): {detalle or exc.reason}"
            if exc.code == 404:
                continue
            raise AnalistaDocumentalError(ultimo_error) from exc
        except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as exc:
            ultimo_error = f"{modelo}: {exc}"
    raise AnalistaDocumentalError(ultimo_error)


def analizar_pdf_con_gemini(ruta_pdf, texto_extraido, api_key, nombre_archivo):
    """Envía el texto (o el PDF inline si es escaneado) a Gemini para análisis estructurado.

    Retorna una tupla ``(datos_dict, metodo_analisis, advertencia)``.
    """
    local_fallback = extraer_metadatos_locales(texto_extraido, nombre_archivo)
    if not api_key:
        return local_fallback, "LOCAL", "Sin clave API de Gemini; se usó análisis local."

    prompt = (
        "Analiza este documento administrativo oficial peruano y responde ÚNICAMENTE "
        "con un objeto JSON válido con las siguientes claves exactas:\n"
        "- tipo_documento: (ej. MEMORANDO, INFORME, CARTA, OFICIO, RESOLUCION, PROVEIDO)\n"
        "- numero_documento: (número completo del documento actual, ej. MEMORANDO N° 045-2026-MIDIS/PNAEQW-UTAPUR)\n"
        "- fecha_documento: (fecha de emisión)\n"
        "- remitente: (quién firma o envía / campo DE)\n"
        "- destinatario: (a quién va dirigido / campo PARA)\n"
        "- asunto: (asunto textual o resumido)\n"
        "- referencia_encabezado: (texto exacto de la línea REFERENCIA del encabezado si existe, indicando el documento anterior citado; cadena vacía si no hay)\n"
        "- referencias_detectadas: (lista JSON de números o códigos de otros documentos citados en el encabezado o en el cuerpo)\n"
        "- que_informa: (explicación clara y concreta de qué informa o reporta este documento)\n"
        "- que_pide_solicita: (explicación clara de qué pide, solicita, requiere o dispone este documento; si no solicita nada, indicarlo brevemente)\n"
        "- tema_central: (frase corta de 4 a 10 palabras con el tema principal para agrupar documentos relacionados)\n"
        "- palabras_clave: (lista de 5 a 8 palabras clave en minúsculas)\n"
        "- resumen: (resumen ejecutivo en 2-3 líneas)\n"
    )

    parts = [{"text": prompt}]
    usar_pdf_inline = len((texto_extraido or "").strip()) < 250
    metodo = "GEMINI_TEXTO"

    if usar_pdf_inline:
        try:
            pdf_bytes = Path(ruta_pdf).read_bytes()
            if len(pdf_bytes) <= MAX_GEMINI_INLINE_PDF_BYTES:
                parts.append({
                    "inlineData": {
                        "mimeType": "application/pdf",
                        "data": base64.b64encode(pdf_bytes).decode("ascii"),
                    }
                })
                metodo = "GEMINI_PDF"
        except OSError:
            pass

    if metodo == "GEMINI_TEXTO":
        parts.append({"text": f"Archivo: {nombre_archivo}\n\nContenido del documento:\n{(texto_extraido or '')[:28000]}"})

    body = {
        "contents": [{"parts": parts}],
        "generationConfig": {
            "temperature": 0.1,
            "responseMimeType": "application/json",
        },
    }

    try:
        data, _modelo_usado = _llamar_gemini_generate_content(api_key, body, timeout=25)
        cand = (data.get("candidates") or [])[0]
        raw_text = cand["content"]["parts"][0]["text"]
        parsed = _extraer_json_de_respuesta(raw_text)
        if not isinstance(parsed, dict):
            raise ValueError("Respuesta JSON no es un objeto.")
    except (AnalistaDocumentalError, KeyError, IndexError, ValueError, json.JSONDecodeError) as exc:
        return local_fallback, "LOCAL", f"Gemini no respondió ({exc}); se aplicó análisis local."

    # Combinar con referencias locales para no perder ningún código citado
    refs_gem = parsed.get("referencias_detectadas") or []
    if not isinstance(refs_gem, list):
        refs_gem = [str(refs_gem)]
    todas_refs = []
    vistos = set()
    for r in list(refs_gem) + list(local_fallback["referencias_detectadas"]):
        r_str = str(r).strip()
        r_cod = _extraer_codigo_corto(r_str)
        if r_cod and r_cod not in vistos:
            vistos.add(r_cod)
            todas_refs.append(r_str)

    kw = parsed.get("palabras_clave") or local_fallback["palabras_clave"]
    if not isinstance(kw, list):
        kw = _extraer_terminos_tema(str(kw))

    resultado = {
        "tipo_documento": str(parsed.get("tipo_documento") or local_fallback["tipo_documento"]).strip().upper(),
        "numero_documento": str(parsed.get("numero_documento") or local_fallback["numero_documento"]).strip(),
        "fecha_documento": str(parsed.get("fecha_documento") or local_fallback["fecha_documento"]).strip(),
        "remitente": str(parsed.get("remitente") or local_fallback["remitente"]).strip(),
        "destinatario": str(parsed.get("destinatario") or local_fallback["destinatario"]).strip(),
        "asunto": str(parsed.get("asunto") or local_fallback["asunto"]).strip(),
        "referencia_encabezado": str(parsed.get("referencia_encabezado") or local_fallback["referencia_encabezado"]).strip(),
        "referencias_detectadas": todas_refs,
        "que_informa": str(parsed.get("que_informa") or local_fallback["que_informa"]).strip(),
        "que_pide_solicita": str(parsed.get("que_pide_solicita") or local_fallback["que_pide_solicita"]).strip(),
        "tema_central": str(parsed.get("tema_central") or local_fallback["tema_central"]).strip(),
        "palabras_clave": [str(k).strip() for k in kw if str(k).strip()][:10],
        "resumen": str(parsed.get("resumen") or parsed.get("que_informa") or local_fallback["resumen"]).strip(),
    }
    return resultado, metodo, None


def _extraer_terminos_tema(texto):
    """Tokeniza un tema o asunto eliminando tildes, códigos numéricos y palabras vacías."""
    norm = normalizar_texto_busqueda(texto)
    tokens = re.findall(r"[a-z]{4,}", norm)
    return [t for t in tokens if t not in _STOPWORDS_ES]


def reconstruir_conexiones_documentos(conn):
    """Recalcula las conexiones entre todos los documentos guardados en SQLite.

    Conecta documentos por:
    1. ``REFERENCIA_ENCABEZADO``: cuando la referencia del encabezado cita otro documento.
    2. ``REFERENCIA_TEXTO``: cuando el cuerpo del documento cita otro documento.
    3. ``TEMA_COMUN``: cuando dos documentos comparten tema central / asunto / palabras clave.
    """
    docs = conn.execute("SELECT * FROM analista_documentos ORDER BY id ASC").fetchall()
    conn.execute("DELETE FROM analista_conexiones")

    # Índice de códigos de documento -> id
    indice_codigos = {}
    terminos_por_doc = {}
    for doc in docs:
        cod_full = normalizar_numero_documento(doc["numero_documento"])
        cod_short = _extraer_codigo_corto(doc["numero_documento"])
        for cod in (cod_full, cod_short):
            if cod and len(cod) >= 4:
                indice_codigos.setdefault(cod, []).append(doc["id"])

        try:
            kws = json.loads(doc["palabras_clave_json"] or "[]")
        except (TypeError, ValueError):
            kws = []
        texto_tema = f"{doc['tema_central']} {doc['asunto']} {' '.join(kws)}"
        terminos_por_doc[doc["id"]] = set(_extraer_terminos_tema(texto_tema))

    for doc in docs:
        origen_id = doc["id"]
        propio_short = _extraer_codigo_corto(doc["numero_documento"])

        # 1. Referencia directa en encabezado
        ref_enc = doc["referencia_encabezado"] or ""
        if ref_enc:
            for cod, ids_dest in indice_codigos.items():
                if cod != propio_short and cod in normalizar_numero_documento(ref_enc):
                    for dest_id in ids_dest:
                        if dest_id != origen_id:
                            conn.execute(
                                """
                                INSERT OR IGNORE INTO analista_conexiones
                                (origen_id, destino_id, tipo_conexion, detalle, peso)
                                VALUES (?, ?, 'REFERENCIA_ENCABEZADO', ?, 1.0)
                                """,
                                (origen_id, dest_id, f"Referencia en encabezado: {ref_enc[:120]}"),
                            )

        # 2. Referencias detectadas en el cuerpo/encabezado
        try:
            refs_list = json.loads(doc["referencias_detectadas_json"] or "[]")
        except (TypeError, ValueError):
            refs_list = []

        for ref_str in refs_list:
            ref_cod = _extraer_codigo_corto(ref_str)
            if not ref_cod or ref_cod == propio_short:
                continue
            for dest_id in indice_codigos.get(ref_cod, []):
                if dest_id != origen_id:
                    conn.execute(
                        """
                        INSERT OR IGNORE INTO analista_conexiones
                        (origen_id, destino_id, tipo_conexion, detalle, peso)
                        VALUES (?, ?, 'REFERENCIA_TEXTO', ?, 0.9)
                        """,
                        (origen_id, dest_id, f"Cita a documento: {ref_str}"),
                    )

    # 3. Conexión por tema común entre pares de documentos
    for i, doc_a in enumerate(docs):
        terms_a = terminos_por_doc.get(doc_a["id"], set())
        if len(terms_a) < 2:
            continue
        for doc_b in docs[i + 1:]:
            terms_b = terminos_por_doc.get(doc_b["id"], set())
            comunes = sorted(terms_a & terms_b)
            if len(comunes) >= 2:
                union_len = len(terms_a | terms_b) or 1
                jaccard = round(len(comunes) / union_len, 2)
                if len(comunes) >= 3 or jaccard >= 0.25:
                    conn.execute(
                        """
                        INSERT OR IGNORE INTO analista_conexiones
                        (origen_id, destino_id, tipo_conexion, detalle, peso)
                        VALUES (?, ?, 'TEMA_COMUN', ?, ?)
                        """,
                        (
                            doc_a["id"],
                            doc_b["id"],
                            f"Tema en común: {', '.join(comunes[:5])}",
                            max(0.4, jaccard),
                        ),
                    )


def sincronizar_y_analizar_carpeta(conn, usuario_id, max_lote=15):
    """Escanea la carpeta TEMP, analiza PDFs nuevos con Gemini y conserva historial.

    Los documentos que ya no existan en la carpeta TEMP se marcan como
    ``ARCHIVO_BORRADO_TEMP`` pero permanecen guardados en la base de datos.
    """
    cfg = obtener_configuracion_analista(conn)
    carpeta = Path(cfg["temp_dir"])
    api_key = cfg["gemini_api_key"]

    if not carpeta.exists():
        raise AnalistaDocumentalError(
            f"La carpeta configurada no existe o no es accesible: {carpeta}"
        )

    pdfs_en_disco = sorted(carpeta.glob("*.pdf"), key=lambda p: p.stat().st_mtime, reverse=True)
    rutas_activas = {str(p) for p in pdfs_en_disco}

    # Marcar como archivados los que fueron borrados de TEMP (sin eliminar sus datos de BD)
    guardados = conn.execute("SELECT id, sha256, ruta_origen, metodo_analisis, estado_archivo FROM analista_documentos").fetchall()
    por_sha = {row["sha256"]: row for row in guardados}
    for row in guardados:
        if row["ruta_origen"] not in rutas_activas and row["estado_archivo"] != "ARCHIVO_BORRADO_TEMP":
            conn.execute(
                "UPDATE analista_documentos SET estado_archivo = 'ARCHIVO_BORRADO_TEMP' WHERE id = ?",
                (row["id"],),
            )

    procesados = []
    omitidos = 0
    advertencias = []
    errores = []
    sha_procesados_en_lote = set()

    for pdf_path in pdfs_en_disco:
        try:
            sha = calcular_sha256(pdf_path)
            tamano = pdf_path.stat().st_size
        except OSError as exc:
            errores.append({"nombre": pdf_path.name, "error": str(exc)})
            continue

        if sha in sha_procesados_en_lote:
            omitidos += 1
            continue

        existente = por_sha.get(sha)
        # Reanalizar solo si no existe, o si antes se guardó LOCAL y ahora sí hay API key de Gemini
        debe_analizar = (
            existente is None
            or (existente["metodo_analisis"] == "LOCAL" and bool(api_key))
        )

        if not debe_analizar:
            if existente["estado_archivo"] != "EN_TEMP" or existente["ruta_origen"] != str(pdf_path):
                conn.execute(
                    "UPDATE analista_documentos SET estado_archivo = 'EN_TEMP', ruta_origen = ? WHERE id = ?",
                    (str(pdf_path), existente["id"]),
                )
            omitidos += 1
            sha_procesados_en_lote.add(sha)
            continue

        if len(procesados) >= max_lote:
            continue

        texto_pdf = extraer_texto_pdf(pdf_path)
        analisis, metodo, warn = analizar_pdf_con_gemini(pdf_path, texto_pdf, api_key, pdf_path.name)
        if warn:
            advertencias.append(f"{pdf_path.name}: {warn}")

        refs_json = json.dumps(analisis["referencias_detectadas"], ensure_ascii=False)
        kw_json = json.dumps(analisis["palabras_clave"], ensure_ascii=False)

        if existente is None:
            conn.execute(
                """
                INSERT INTO analista_documentos (
                    sha256, nombre_archivo, ruta_origen, tamano_bytes,
                    tipo_documento, numero_documento, fecha_documento,
                    remitente, destinatario, asunto, referencia_encabezado,
                    referencias_detectadas_json, que_informa, que_pide_solicita,
                    tema_central, palabras_clave_json, resumen_gemini,
                    texto_extraido, metodo_analisis, estado_archivo, usuario_id
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'EN_TEMP', ?)
                """,
                (
                    sha, pdf_path.name, str(pdf_path), tamano,
                    analisis["tipo_documento"], analisis["numero_documento"], analisis["fecha_documento"],
                    analisis["remitente"], analisis["destinatario"], analisis["asunto"], analisis["referencia_encabezado"],
                    refs_json, analisis["que_informa"], analisis["que_pide_solicita"],
                    analisis["tema_central"], kw_json, analisis["resumen"],
                    texto_pdf, metodo, usuario_id,
                ),
            )
        else:
            conn.execute(
                """
                UPDATE analista_documentos
                SET nombre_archivo = ?, ruta_origen = ?, tamano_bytes = ?,
                    tipo_documento = ?, numero_documento = ?, fecha_documento = ?,
                    remitente = ?, destinatario = ?, asunto = ?, referencia_encabezado = ?,
                    referencias_detectadas_json = ?, que_informa = ?, que_pide_solicita = ?,
                    tema_central = ?, palabras_clave_json = ?, resumen_gemini = ?,
                    texto_extraido = CASE WHEN ? != '' THEN ? ELSE texto_extraido END,
                    metodo_analisis = ?, estado_archivo = 'EN_TEMP'
                WHERE id = ?
                """,
                (
                    pdf_path.name, str(pdf_path), tamano,
                    analisis["tipo_documento"], analisis["numero_documento"], analisis["fecha_documento"],
                    analisis["remitente"], analisis["destinatario"], analisis["asunto"], analisis["referencia_encabezado"],
                    refs_json, analisis["que_informa"], analisis["que_pide_solicita"],
                    analisis["tema_central"], kw_json, analisis["resumen"],
                    texto_pdf, texto_pdf,
                    metodo, existente["id"],
                ),
            )
        sha_procesados_en_lote.add(sha)
        procesados.append({"nombre": pdf_path.name, "metodo": metodo})

    if procesados:
        reconstruir_conexiones_documentos(conn)
    conn.commit()

    pendientes = max(0, len(pdfs_en_disco) - omitidos - len(procesados))
    return {
        "total_en_temp": len(pdfs_en_disco),
        "procesados": procesados,
        "omitidos": omitidos,
        "pendientes": pendientes,
        "advertencias": advertencias,
        "errores": errores,
    }


def listar_mapa_documental(conn):
    """Devuelve los documentos persistidos y sus conexiones para la vista del módulo."""
    rows_docs = conn.execute(
        """
        SELECT id, sha256, nombre_archivo, ruta_origen, tamano_bytes,
               tipo_documento, numero_documento, fecha_documento,
               remitente, destinatario, asunto, referencia_encabezado,
               referencias_detectadas_json, que_informa, que_pide_solicita,
               tema_central, palabras_clave_json, resumen_gemini,
               metodo_analisis, estado_archivo, analizado_el, actualizado_el, usuario_id
        FROM analista_documentos
        ORDER BY id DESC
        """
    ).fetchall()
    rows_edges = conn.execute(
        """
        SELECT c.*,
               o.numero_documento AS origen_numero, o.nombre_archivo AS origen_nombre,
               d.numero_documento AS destino_numero, d.nombre_archivo AS destino_nombre
        FROM analista_conexiones c
        JOIN analista_documentos o ON o.id = c.origen_id
        JOIN analista_documentos d ON d.id = c.destino_id
        ORDER BY c.peso DESC, c.id ASC
        """
    ).fetchall()

    conectados = set()
    relaciones = []
    for e in rows_edges:
        conectados.add(e["origen_id"])
        conectados.add(e["destino_id"])
        relaciones.append({
            "id": e["id"],
            "source_id": str(e["origen_id"]),
            "target_id": str(e["destino_id"]),
            "source_label": e["origen_numero"] or e["origen_nombre"],
            "target_label": e["destino_numero"] or e["destino_nombre"],
            "relation_type": e["tipo_conexion"],
            "evidence": e["detalle"],
            "weight": e["peso"],
        })

    documentos = []
    for d in rows_docs:
        item = dict(d)
        item["isolated"] = d["id"] not in conectados
        try:
            item["referencias_detectadas"] = json.loads(d["referencias_detectadas_json"] or "[]")
        except (TypeError, ValueError):
            item["referencias_detectadas"] = []
        try:
            item["palabras_clave"] = json.loads(d["palabras_clave_json"] or "[]")
        except (TypeError, ValueError):
            item["palabras_clave"] = []
        documentos.append(item)

    return documentos, relaciones


def responder_pregunta_documentos(conn, pregunta):
    """Responde consultas sobre los documentos guardados usando Gemini o búsqueda local."""
    pregunta = (pregunta or "").strip()
    if not pregunta:
        raise AnalistaDocumentalError("Escriba una pregunta para consultar los documentos.")

    cfg = obtener_configuracion_analista(conn)
    docs, rels = listar_mapa_documental(conn)
    if not docs:
        raise AnalistaDocumentalError("Aún no hay documentos analizados en la base de datos.")

    terminos = set(_extraer_terminos_tema(pregunta))
    puntuados = []
    for d in docs:
        blob = normalizar_texto_busqueda(
            f"{d['numero_documento']} {d['asunto']} {d['referencia_encabezado']} "
            f"{d['que_informa']} {d['que_pide_solicita']} {d['tema_central']} {d['texto_extraido'][:3000]}"
        )
        score = sum(1 for t in terminos if t in blob)
        puntuados.append((score, d))

    puntuados.sort(key=lambda item: (item[0], item[1]["id"]), reverse=True)
    relevantes = [d for _, d in puntuados[:10]]

    if not cfg["gemini_api_key"]:
        citas = []
        for d in relevantes[:5]:
            citas.append(
                f"• {d['numero_documento'] or d['nombre_archivo']}: "
                f"Informa: {d['que_informa']} | Pide/Solicita: {d['que_pide_solicita']}"
            )
        return {
            "respuesta": "Resultados locales encontrados (configure GEMINI_API_KEY para respuesta redactada por Gemini):\n" + "\n".join(citas),
            "fuentes": [d["numero_documento"] or d["nombre_archivo"] for d in relevantes[:5]],
        }

    contexto = "\n\n".join(
        f"[{d['numero_documento'] or d['nombre_archivo']}] ({d['tipo_documento']}, {d['fecha_documento']})\n"
        f"DE: {d['remitente']} | PARA: {d['destinatario']}\n"
        f"ASUNTO: {d['asunto']}\n"
        f"REFERENCIA ENCABEZADO: {d['referencia_encabezado']}\n"
        f"QUÉ INFORMA: {d['que_informa']}\n"
        f"QUÉ PIDE/SOLICITA: {d['que_pide_solicita']}\n"
        f"TEMA CENTRAL: {d['tema_central']}"
        for d in relevantes
    )
    conexiones_txt = "\n".join(
        f"- {r['source_label']} -> {r['target_label']} ({r['relation_type']}: {r['evidence']})"
        for r in rels[:20]
    )

    prompt = (
        "Eres el asistente de análisis documental de SISGEMOSI (UT Apurímac - PAE). "
        "Responde la pregunta del usuario basándote ÚNICAMENTE en los documentos y conexiones "
        "proporcionados, citando siempre los números de documento exactos.\n\n"
        f"DOCUMENTOS:\n{contexto}\n\n"
        f"CONEXIONES DETECTADAS:\n{conexiones_txt}\n\n"
        f"PREGUNTA: {pregunta}"
    )

    try:
        data, _modelo_usado = _llamar_gemini_generate_content(
            cfg["gemini_api_key"],
            {"contents": [{"parts": [{"text": prompt}]}]},
            timeout=45,
        )
        respuesta = data["candidates"][0]["content"]["parts"][0]["text"].strip()
    except Exception as exc:
        raise AnalistaDocumentalError(f"No se pudo consultar a Gemini: {exc}") from exc

    return {
        "respuesta": respuesta,
        "fuentes": [d["numero_documento"] or d["nombre_archivo"] for d in relevantes[:6]],
    }
