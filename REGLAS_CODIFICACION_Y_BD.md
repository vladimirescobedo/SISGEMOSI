# Reglas de Codificación y Base de Datos — SISGEMOSI (UT Apurímac - PAE)

Este documento define los estándares obligatorios de programación, estructura, documentación y diseño de base de datos para todo código nuevo o modificado en **SISGEMOSI**.

---

## 1. Principios Generales de Código (Python / Flask)
1. **Estilo y alineación (PEP 8):**
   - Indentación fija de **4 espacios** (prohibido mezclar tabuladores y espacios).
   - Longitud máxima recomendada de línea: **100-110 caracteres**; dividir llamadas largas en múltiples líneas alineadas.
   - Separar bloques de funciones de nivel superior con 2 líneas en blanco y métodos/secciones internas con 1 línea en blanco.
2. **Nomenclatura clara y consistente:**
   - Funciones, variables y parámetros: `snake_case` descriptivo en español técnico (ej. `obtener_dispositivos_red`, `trabajador_id`, `fecha_emision`).
   - Constantes de módulo: `MAYUSCULAS_CON_GUIONES` (ej. `MAX_SCAN_ADDRESSES`, `DEVICE_TYPES`).
   - Clases y excepciones: `PascalCase` (ej. `GraphRAGError`).
   - Prohibido usar nombres ambiguos (`x`, `tmp`, `data1`, `aux`) fuera de comprensiones triviales.
3. **Documentación y comentarios:**
   - Toda función pública o helper complejo debe incluir un **docstring** conciso explicando **propósito, parámetros esperados y valor de retorno**.
   - Comentar el **porqué** de decisiones no obvias (reglas de negocio, validaciones, excepciones, compatibilidad), nunca repetir literalmente lo que ya dice el código.
4. **Modularidad y cero duplicación:**
   - Mantener funciones pequeñas, de responsabilidad única y con retornos tempranos (*early returns*) para evitar anidamientos profundos.
   - Extraer lógica repetida a helpers compartidos (ej. `_validar_datos_dispositivo_red`, `_consultar_dispositivos_red`, `normalizar_texto_busqueda`).
   - Separar la lógica de negocio/motor en módulos dedicados (`network_inventory.py`, `sgd_processor.py`, `docx_generator.py`, `graph_rag.py`) y dejar `app.py` enfocado en enrutamiento, validación de entrada y respuestas HTTP.

---

## 2. Seguridad y Rutas Flask
1. **Control de acceso obligatorio:**
   - Toda ruta HTML debe llevar `@login_required`, `@admin_required` o `@permiso_requerido(modulo, accion)`.
   - Toda ruta API JSON para administradores debe validar sesión y rol devolviendo JSON `403` (ej. `_api_admin_guard()`).
2. **Protección CSRF:**
   - Todo formulario `POST` y toda petición `fetch(..., { method: 'POST' })` debe incluir el token CSRF (`csrf_token` en formulario o cabecera `X-CSRFToken`).
3. **Validación de entradas:**
   - Validar y sanitizar todo dato recibido (`request.form`, `request.get_json()`, `request.args`) antes de persistir en SQLite.
   - Escapar textos de usuario al generar PDFs (`escape_xml`) y al renderizar HTML dinámico en JS (`escapeHtml`).

---

## 3. Estándares de Base de Datos (SQLite)
1. **Esquema e idempotencia (`database.py`):**
   - Toda nueva tabla o módulo debe definirse en una función `ensure_<modulo>_schema(conn)` llamada desde `init_db()`.
   - Usar siempre `CREATE TABLE IF NOT EXISTS`, `CREATE INDEX IF NOT EXISTS`, `CREATE TRIGGER IF NOT EXISTS` y `CREATE VIEW IF NOT EXISTS`.
   - Verificar columnas existentes con `PRAGMA table_info(tabla)` antes de ejecutar `ALTER TABLE ... ADD COLUMN`.
2. **Integridad referencial y restricciones:**
   - Definir `PRIMARY KEY`, `NOT NULL`, `DEFAULT`, `UNIQUE` y `FOREIGN KEY ... ON DELETE ...` explícitos (`PRAGMA foreign_keys = ON` activo en `get_db()`).
   - Crear índices sobre columnas usadas en `JOIN`, `WHERE` y `ORDER BY` frecuentes.
3. **Triggers y Vistas:**
   - Usar **triggers `BEFORE INSERT` / `BEFORE UPDATE`** para garantizar invariantes críticas de negocio e integridad (formatos, valores permitidos, campos obligatorios).
   - Usar **triggers `AFTER UPDATE`** (con condición `WHEN NEW.updated_at IS OLD.updated_at`) para mantener marcas de auditoría temporal.
   - Usar **vistas (`CREATE VIEW IF NOT EXISTS`)** para consultas consolidadas recurrentes entre tablas relacionadas.
4. **Consultas SQL seguras y bien escritas:**
   - **Prohibido concatenar valores de usuario en strings SQL.** Usar siempre parámetros `?` (`cursor.execute(sql, params)`).
   - En búsquedas de texto sobre SQLite, usar `NORMALIZAR_BUSQUEDA(columna) LIKE ?` con `normalizar_texto_busqueda(termino)` para que las búsquedas ignoren tildes y mayúsculas.
   - Cerrar siempre las conexiones (`conn.close()`) al finalizar cada operación.

---

## 4. Estándares de Frontend (HTML / Jinja2 / JavaScript)
1. **Plantillas:**
   - Extender `base.html` y respetar el soporte de tema claro/oscuro de Bootstrap 5.3.
2. **Tablas y buscadores ([table-utils.js](file:///c:/sistema_prestamos/static/js/table-utils.js)):**
   - Toda tabla de módulo debe mantener la numeración automática (`N°`) y soportar exportación filtrada en **PDF** y **JPG**.
   - Todo buscador o filtro de texto en JavaScript debe usar `normalizarTextoBusqueda(...)` para ignorar tildes y mayúsculas.
   - Al leer celdas por posición en tablas con numeración automática, excluir `td.sisgemosi-rownum-cell` o usar `cellIndex` dinámico.
