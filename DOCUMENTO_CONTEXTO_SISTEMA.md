# Documento de Contexto del Sistema — SISGEMOSI (UT Apurímac - PAE)

## 1. Identidad y Propósito del Sistema
- **Nombre:** SISGEMOSI — Sistema de Gestión de Módulos de Soporte Informático.
- **Entidad:** Programa Nacional de Alimentación Escolar (PAE) — Unidad Territorial Apurímac (UT Apurímac).
- **Propósito:** Plataforma web institucional unificada para centralizar el control patrimonial de equipos TI, el padrón de personal y contratos, los accesos por cargo, la bitácora de soporte TI, la gestión documentaria, el análisis documental con GraphRAG, el monitoreo del SGD, la biblioteca audiovisual PAE y el monitoreo e inventario de red local.

---

## 2. Arquitectura y Stack Tecnológico
- **Backend:** Python + Flask (`Flask==3.1.3`), ejecutado en desarrollo con servidor embebido HTTPS (`certificados/sisgemosi-cert.pem`, `certificados/sisgemosi-key.pem` o `adhoc`) en el puerto `5000` y en producción con Gunicorn (`Procfile`, `render.yaml`).
- **Frontend:** Plantillas Jinja2 (`templates/`), Bootstrap 5.3, Bootstrap Icons 1.11, FullCalendar 6.1.10 (`actividades.html`), Chart.js (`sgd_dashboard.html`), modo claro/oscuro persistido en `localStorage` (`sisgemosi_theme`).
- **Bases de datos SQLite:**
  1. `sistema_prestamos.db`: Base principal (`database.py -> init_db()`).
  2. `biblioteca_pae.db`: Base auxiliar para Biblioteca Virtual PAE (`database.py -> init_biblioteca_db()`).
- **Generación de reportes y documentos:**
  - `openpyxl` (exportación a Excel `.xlsx`)
  - `reportlab` (exportación a PDF `.pdf`)
  - `python-docx` (actas e informes en Word `.docx` usando plantillas en `plantillas/`)
  - `Pillow` (reportes gráficos en `.jpg`)
- **Integraciones externas y locales:**
  - **Google Drive API (`google-api-python-client`, `google-auth-oauthlib`):** Respaldo y subida de grabaciones/documentos vía OAuth 2.0.
  - **Gemini API:** Análisis automático de documentos registrados (`app.py`) y chat opcional en GraphRAG (`graph_rag.py`).
  - **GraphRAG local (`graph_rag.py`):** Ollama + Neo4j (o Gemini según `GRAPHRAG_CHAT_PROVIDER`) sobre los archivos de `uploads_documentos/`.
  - **ApowerREC (`sincronizar_apowerrec.py`):** Sincronización automática de grabaciones desde `D:\GRABACIONES` hacia Drive y registro vía `/api/apowerrec/recordings`.
- **Seguridad:**
  - Contraseñas con PBKDF2 (`werkzeug.security`), compatibilidad heredada SHA-256.
  - Cookies `HttpOnly`, `SameSite=Lax`, `Secure` en producción.
  - Protección CSRF global en `app.py -> proteger_formularios()` para peticiones `POST` (campo `csrf_token` o cabecera `X-CSRFToken`).
  - Cabeceras de seguridad (`X-Content-Type-Options`, `X-Frame-Options: DENY`, `Referrer-Policy`, `Permissions-Policy`).
  - Control de acceso por rol (`ADMIN` / `USUARIO`) y matriz granular por módulo y acción (`ver`, `modificar`, `eliminar`, `reportar`) definida en `PERMISSION_MODULES` y `PERMISSION_ACTIONS`.

---

## 3. Estructura de Archivos Principales
- `app.py`: Aplicación Flask principal, autenticación, permisos, lógica de negocio y rutas de todos los módulos.
- `config.py`: Rutas de bases de datos, carpetas de almacenamiento (`uploads/`, `actas_generadas/`, `plantillas/`, `uploads_sgd/`, `uploads_documentos/`, `uploads/contratos/`, `uploads/biblioteca/`, `backups/`) y categorías de equipos.
- `database.py`: Inicialización idempotente de tablas, migraciones de columnas, índices y validación de esquemas.
- `excel_loader.py`: Importación masiva de trabajadores desde Excel.
- `equipos_loader.py`: Importación masiva de equipos/bienes desde Excel.
- `docx_generator.py`: Generación de actas de entrega/devolución, informes mensuales y reportes de actividades en Word.
- `sgd_processor.py`: Procesamiento de reportes Excel del Sistema de Gestión Documental (SGD), cálculo de antigüedad, matrices de pendientes y exportación.
- `graph_rag.py`: Indexación, extracción de texto, grafo de referencias documentales y consultas Q&A.
- `network_inventory.py`: Detección de red Windows, escaneo ARP/Ping, detección de IPs duplicadas, inferencia de fabricante/tipo de equipo y test de velocidad.
- `sincronizar_apowerrec.py`: Cliente de sincronización de grabaciones locales.

---

## 4. Descripción Módulo por Módulo

### Módulo 1: Autenticación, Usuarios y Permisos
- **Rutas:** `/login`, `/logout`, `/cambiar-clave`, `/usuarios`, `/usuarios/nuevo`, `/usuarios/editar`, `/usuarios/eliminar/<user_id>`.
- **Plantillas:** `login.html`, `usuarios.html`, `base.html`, `inicio.html`.
- **Tabla:** `usuarios_sistema`.
- **Funcionalidad:** Inicio y cierre de sesión, cambio de contraseña, administración de cuentas (solo `ADMIN`) y asignación granular de permisos por módulo (`personal`, `prestamos`, `bienes_patrimoniales`, `tokens`, `actividades`, `documentaria`, `sgd`, `reportes`, `biblioteca`, `cargos_asignaciones`) y acción (`ver`, `modificar`, `eliminar`, `reportar`).

### Módulo 2: Padrón de Personal (`personal`)
- **Rutas:** `/trabajadores`, `/trabajadores/nuevo`, `/trabajadores/editar`, `/trabajadores/eliminar/<id>`, `/trabajadores/cambiar-estado/<id>`, `/trabajadores/<id>/contrato`, `/trabajadores/contrato/<contrato_id>`, `/trabajadores/<id>/ficha-accesos`, `/trabajadores/importar-excel`, `/trabajadores/exportar-excel`, `/trabajadores/exportar-pdf`.
- **Plantilla:** `trabajadores.html`.
- **Tablas:** `trabajadores`, `contratos_trabajadores`.
- **Funcionalidad:** Registro de personal (DNI único, nombres, apellidos, cargo, correo institucional/personal, tipo de contrato CAS/OS, teléfono, celular institucional normalizado, estado activo/cesado). Permite adjuntar contratos en PDF, importar masivamente desde Excel (`excel_loader.py`), generar ficha de accesos y exportar el padrón a Excel y PDF.

### Módulo 3: Cargos y Sistemas Asignados (`cargos_asignaciones`)
- **Rutas:** `/cargos-asignaciones`, `/cargos-asignaciones/catalogo`, `/cargos-asignaciones/sistemas/<sistema_id>`, `/cargos-asignaciones/modulos/nuevo|editar|eliminar|estado`, `/cargos-asignaciones/perfiles/nuevo`, `/cargos-asignaciones/perfiles/<perfil_id>/guardar`, `/cargos-asignaciones/exportar-excel`.
- **Plantillas:** `cargos_asignaciones.html`, `catalogo_sistemas.html`, `sistema_detalle.html`.
- **Tablas:** `sistemas_modulos_ut`, `perfiles_cargo_ut`, `accesos_perfil_cargo_ut`, `historial_perfiles_cargo_ut`, `solicitudes_acceso_trabajador_ut`, `modulos_solicitud_acceso_trabajador_ut`.
- **Funcionalidad:** Catálogo jerárquico de sistemas, módulos y submódulos institucionales de la UT; definición de perfiles de acceso requeridos por cargo; trazabilidad de cambios y exportación de la matriz a Excel.

### Módulo 4: Préstamo de Equipos e Inventario Patrimonial (`prestamos`)
- **Rutas:** `/prestamos`, `/prestamos/<categoria>`, `/api/prestamos/resumen`, `/api/prestamos/<categoria>`, `/api/equipos/buscar-codigo/<codigo>`, `/api/equipos/verificar-codigo`, `/api/historial-equipo/<equipo_id>`, `/equipos/nuevo`, `/equipos/editar`, `/equipos/eliminar/<equipo_id>`, `/importar-equipos-excel`, `/prestar`, `/prestamos/nuevo`, `/devolver`, `/prestamos/devolver`, `/descargar-acta/<nombre_archivo>`, `/prestamos/exportar-excel/<categoria>`.
- **Plantillas:** `prestamos_hub.html`, `dashboard.html`, `dashboard_categoria.html`.
- **Tablas:** `equipos`, `prestamos`.
- **Funcionalidad:** Control de bienes agrupados por categorías (Móviles, Tokens, Informáticos, Mobiliario, etc.), registro de préstamos y devoluciones con verificación por código margesí/serie, historial por equipo, importación desde Excel (`equipos_loader.py`) y generación automática de actas de entrega/devolución en Word (`.docx`) en `actas_generadas/`.

### Módulo 5: Bienes Patrimoniales CAD (`bienes_patrimoniales`)
- **Rutas:** `/bienes-patrimoniales`, `/api/bienes-patrimoniales/estado` (`GET`/`POST`), `/api/bienes-patrimoniales/inicializar`.
- **Plantilla:** `bienes_patrimoniales.html`.
- **Tablas:** `bienes_patrimoniales_estado`, `bienes_patrimoniales_ubicaciones`.
- **Funcionalidad:** Mapa gráfico interactivo de pisos y ambientes de la UT Apurímac para ubicar físicamente los bienes patrimoniales registrados.

### Módulo 6: Gestión de Tokens y Certificados Digitales (`tokens`)
- **Rutas:** `/tokens`, `/tokens/nuevo`, `/tokens/editar/<certificado_id>`, `/tokens/<certificado_id>/acta-entrega`, `/tokens/retirar/<certificado_id>`, `/tokens/importar-excel`, `/tokens/exportar-excel`.
- **Plantilla:** `tokens.html`.
- **Tabla:** `certificados_digitales`.
- **Funcionalidad:** Control de certificados digitales y tokens criptográficos asignados al personal, alertas de caducidad, retiro/baja, importación/exportación Excel y generación de acta de entrega.

### Módulo 7: Bitácora de Actividades TI (`actividades`)
- **Rutas:** `/actividades`, `/actividades/nueva`, `/actividades/editar`, `/actividades/estado/<id>/<nuevo_estado>`, `/actividades/acciones-realizadas`, `/actividades/eliminar/<id>`, `/api/actividades-calendario`, `/api/actividades-alertas`, `/actividades/exportar-excel`, `/actividades/exportar-docx`.
- **Plantilla:** `actividades.html`.
- **Tabla:** `actividades_soporte`.
- **Funcionalidad:** Agenda y bitácora de soporte técnico TI con vista calendario (FullCalendar), categorías alineadas a TDR (`HARDWARE`, `SOFTWARE`, `EQUIPOS MOVILES`, `TOKENS`, `CAPACITACION`, `GRABAR SESION`, `TRAMITE UTI`), alertas programadas, registro de acciones realizadas y exportación a Excel y Word (`generar_reporte_actividades_docx`).

### Módulo 8: Gestión Documentaria (`documentaria`)
- **Rutas:** `/gestion-documentaria`, `/gestion-documentaria/guardar`, `/gestion-documentaria/eliminar/<doc_id>`, `/gestion-documentaria/generar-informe-docx`, `/gestion-documentaria/configuracion`, `/gestion-documentaria/drive`, `/gestion-documentaria/drive/oauth`, `/gestion-documentaria/drive/oauth/callback`, `/gestion-documentaria/exportar-pdf`, `/gestion-documentaria/exportar-excel`, `/api/apowerrec/status`, `/api/apowerrec/recordings`.
- **Plantilla:** `gestion_documentaria.html`.
- **Tablas:** `documentos_registrados`, `configuraciones_sistema`, `grabaciones_apowerrec`.
- **Funcionalidad:** Registro de cartas, informes, memorandos y oficios con numeración correlativa configurable, almacenamiento de PDFs (`uploads_documentos/`), análisis opcional con Gemini, generación de informe mensual Word (`generar_informe_mensual_docx`), integración OAuth con Google Drive y recepción de grabaciones sincronizadas desde ApowerREC.

### Módulo 9: Analista Documental (`documentaria`)
- **Rutas:** `/analista-documental`, `/analista-documental/procesar`, `/analista-documental/consultar`, `/analista-documental/grafo`, `/analista-documental/documento`.
- **Plantilla:** `analista_documental.html`.
- **Motor:** `graph_rag.py` (sobre `uploads_documentos/`).
- **Funcionalidad:** Indexación local de documentos (`.pdf`, `.docx`, `.odt`, `.rtf`, `.xlsx`, `.txt`, `.md`), extracción de números de documento y relaciones entre expedientes, visualización de grafo y consultas en lenguaje natural con citas/evidencias.

### Módulo 10: Monitor SGD (`sgd`)
- **Rutas:** `/sgd`, `/sgd/analisis`, `/sgd/procesar/<tipo>`, `/sgd/configurar-antiguedad`, `/sgd/ocultar-destinatario/<corte_id>`, `/sgd/exportar-excel/<tipo>`, `/sgd/eliminar-corte/<corte_id>`.
- **Plantillas:** `sgd.html`, `sgd_dashboard.html`.
- **Tabla:** `reportes_sgd_cortes`.
- **Funcionalidad:** Carga de archivos Excel exportados del Sistema de Gestión Documental (SGD), cálculo de cortes históricos, matriz de documentos pendientes por destinatario y fecha, ranking Top 10, umbral de antigüedad, ocultamiento de destinatarios en vista y exportación a Excel con formato condicional.

### Módulo 11: Reportes Generales (`reportes`)
- **Rutas:** `/reportes`, `/reportes/exportar-excel`.
- **Plantilla:** `reportes.html`.
- **Funcionalidad:** Panel consolidado de trazabilidad de equipos y préstamos con filtros y exportación a Excel.

### Módulo 12: Biblioteca Virtual PAE (`biblioteca`)
- **Rutas:** `/biblioteca`, `/biblioteca/nuevo`, `/biblioteca/importar`, `/biblioteca/eliminar/<registro_id>`, `/biblioteca/exportar-excel`.
- **Plantilla:** `biblioteca.html`.
- **Tabla:** `biblioteca_pae` (en `biblioteca_pae.db`).
- **Funcionalidad:** Repositorio de ponencias, cursos, sesiones informativas y capacitaciones con reproducción/enlaces audiovisuales, importación masiva y exportación a Excel.

### Módulo 13: Monitor e Inventario de Red Local (Solo `ADMIN`)
- **Rutas:** `/red`, `/api/red/info`, `/api/red/escanear`, `/api/red/speedtest`, `/api/red/dispositivos` (`GET`/`POST`), `/api/red/dispositivos/<id>/editar`, `/api/red/dispositivos/<id>/eliminar`, `/red/reporte/excel`, `/red/reporte/pdf`, `/red/reporte/jpg`.
- **Plantilla:** `red.html`.
- **Motor:** `network_inventory.py`.
- **Tablas:** `dispositivos_red`, `pruebas_velocidad_red`.
- **Funcionalidad:**
  - Detección de red local en Windows (`ipconfig`, IP, máscara, CIDR, gateway) y prueba de velocidad de internet + latencia (descarga, subida, ping a `8.8.8.8` y red local).
  - Rastreo de dispositivos conectados en la LAN (ping + ARP + detección opcional de IP duplicada con Scapy), identificando fabricante por MAC (OUI) y tipo de equipo (`Laptop`, `Celular`, `PC`, `Tablet`, `Impresora`, `Router / AP`, `Otro`).
  - Registro persistente por MAC/IP con asignación a trabajadores activos (`trabajadores`), modificación, eliminación y exportación de reportes filtrados en **PDF**, **Excel** y **JPG**.
