# SISGEMOSI

Sistema web de gestión de soporte informático de la Unidad Territorial Apurímac del Programa de Alimentación Escolar. Centraliza inventario y préstamos de equipos, personal, actividades de soporte, gestión documentaria, reportes y otros módulos operativos.

## Requisitos

- Python **3.11.12** (versión declarada en `.python-version` y `render.yaml`).
- Windows para el arranque con los scripts `.bat`. En producción, Render ejecuta Gunicorn.
- Las integraciones de Google, Gemini, Neo4j y Ollama son opcionales y solo se necesitan para sus módulos correspondientes.

## Instalación y ejecución local (Windows)

Desde PowerShell, en la carpeta del proyecto:

```powershell
py -3.11 -m venv venv
.\venv\Scripts\python.exe -m pip install -r requirements.txt
.\INICIAR_SISTEMA.bat
```

El script inicializa las bases de datos locales e inicia Flask en el puerto `5000`. Abre `https://localhost:5000`; si no hay certificados locales, el servidor usa un certificado de desarrollo autofirmado y el navegador puede mostrar una advertencia.

Las bases SQLite y los archivos operativos se crean o guardan localmente y están excluidos de Git. Antes de probar cambios que afecten datos o esquema, respalda las bases de datos.

## Configuración

La configuración principal está en `config.py`. Se pueden definir estas variables de entorno según las integraciones que se habiliten:

| Variable | Uso |
| --- | --- |
| `SISGEMOSI_SECRET_KEY` | Clave de sesiones. Obligatoria cuando `SISGEMOSI_ENV=production`; usa un secreto seguro y privado. |
| `SISGEMOSI_ENV` | Define `production` para el modo de producción. |
| `SISGEMOSI_HTTPS` | Controla HTTPS en el arranque directo de Flask; por defecto está activado. En Render se desactiva porque TLS termina en el proxy. |
| `PORT` | Puerto asignado por la plataforma de despliegue. |
| `GEMINI_API_KEY` | Habilita análisis documental con Gemini y el chat GraphRAG cuando se selecciona ese proveedor. |
| `GOOGLE_API_KEY` | Alternativa aceptada por algunas rutas de análisis documental. GraphRAG usa `GEMINI_API_KEY`. |
| `GRAPHRAG_CHAT_PROVIDER` | Proveedor de chat: `gemini` (predeterminado) u `ollama`. |
| `GRAPHRAG_GEMINI_MODEL` | Modelo Gemini para GraphRAG. |
| `GRAPHRAG_OLLAMA_URL`, `GRAPHRAG_CHAT_MODEL`, `GRAPHRAG_EMBED_MODEL` | URL y modelos de Ollama cuando se usa el proveedor local. |
| `GRAPHRAG_NEO4J_URI`, `GRAPHRAG_NEO4J_DATABASE`, `GRAPHRAG_NEO4J_USERNAME`, `GRAPHRAG_NEO4J_PASSWORD` | Conexión de GraphRAG a Neo4j. |
| `GRAPHRAG_SOURCE_DIR` | Carpeta de documentos que procesa GraphRAG; por defecto es `uploads_documentos`. |
| `GOOGLE_DRIVE_CLIENT_ID`, `GOOGLE_DRIVE_CLIENT_SECRET`, `GOOGLE_DRIVE_REDIRECT_URI` | OAuth de Google Drive para la gestión documentaria. |
| `APOWERREC_RECORDINGS_DIR`, `APOWERREC_SYNC_TOKEN` | Carpeta de grabaciones y token para la integración de sincronización ApowerREC. |

No guardes claves ni credenciales en el repositorio. En Render, `render.yaml` configura el modo de producción, genera la clave de sesión y ejecuta Gunicorn.

### GraphRAG local

Para usar Ollama, configura `GRAPHRAG_CHAT_PROVIDER=ollama` y ejecuta Ollama y Neo4j localmente. Los valores predeterminados esperan Ollama en `http://127.0.0.1:11434` y Neo4j en `bolt://127.0.0.1:7687`. Descarga en Ollama los modelos definidos por `GRAPHRAG_CHAT_MODEL` y `GRAPHRAG_EMBED_MODEL`.

## Pruebas

Las pruebas usan la biblioteca estándar `unittest`; no se necesita instalar pytest:

```powershell
.\venv\Scripts\python.exe -m unittest test_graph_rag test_report_helpers
```

Estas pruebas no requieren conectarse a Gemini, Ollama ni Neo4j y no inicializan las bases SQLite del sistema.

## Estructura actual

- `app.py`: aplicación Flask y rutas de los módulos. Todavía concentra una parte importante de la lógica del sistema.
- `database.py`: conexiones, inicialización de esquemas y migraciones SQLite.
- `config.py`: rutas locales, carpetas de datos y configuración.
- `templates/`, `static/`: interfaz Jinja y recursos del navegador.
- `graph_rag.py`: indexación y consulta GraphRAG.
- `analista_documental_service.py`, `report_helpers.py`, `accesos_helpers.py`, `cpanel_helpers.py`, `so_helpers.py`: lógica extraída en módulos de servicio y utilidades.
- `excel_loader.py`, `equipos_loader.py`, `sgd_processor.py`, `docx_generator.py`: importación y procesamiento de archivos y generación de documentos.

Para más contexto funcional y convenciones del proyecto, consulta `DOCUMENTO_CONTEXTO_SISTEMA.md` y `REGLAS_CODIFICACION_Y_BD.md`.

## Despliegue

El despliegue en Render está descrito por `render.yaml`; el comando de inicio aplica las migraciones configuradas y levanta Gunicorn. `Procfile` contiene el comando equivalente para plataformas compatibles.
