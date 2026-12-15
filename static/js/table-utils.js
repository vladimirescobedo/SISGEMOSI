/**
 * SISGEMOSI - Utilidades de Tabla y Sistema
 * Funciones compartidas para ordenamiento, filtrado, búsqueda y Modo Diurno/Nocturno.
 */

// ===== MODO DIURNO Y NOCTURNO =====
function toggleTheme() {
    const currentTheme = document.documentElement.getAttribute('data-bs-theme') || 'light';
    const newTheme = currentTheme === 'dark' ? 'light' : 'dark';
    document.documentElement.setAttribute('data-bs-theme', newTheme);
    localStorage.setItem('sisgemosi_theme', newTheme);
    actualizarIconoTema(newTheme);
}

function actualizarIconoTema(theme) {
    const icon = document.getElementById('themeIcon');
    const btn = document.getElementById('btnThemeToggle');
    if (!icon) return;
    if (theme === 'dark') {
        icon.className = 'bi bi-sun-fill text-warning';
        if (btn) {
            btn.setAttribute('title', 'Cambiar a Modo Diurno (Claro)');
            btn.classList.remove('btn-outline-light');
            btn.classList.add('btn-outline-warning');
        }
    } else {
        icon.className = 'bi bi-moon-stars-fill text-white';
        if (btn) {
            btn.setAttribute('title', 'Cambiar a Modo Nocturno (Oscuro)');
            btn.classList.remove('btn-outline-warning');
            btn.classList.add('btn-outline-light');
        }
    }
}

// ===== ORDENAMIENTO DE TABLAS =====
function ordenarTabla(tableId, colIndex, tipo) {
    const tabla = document.getElementById(tableId);
    if (!tabla) return;
    const tbody = tabla.querySelector('tbody');
    if (!tbody) return;
    
    const filas = Array.from(tbody.querySelectorAll('tr'));
    const th = tabla.querySelectorAll('thead th')[colIndex];
    
    // Determinar dirección
    let ascendente = true;
    if (th && th.dataset.sortDir === 'asc') {
        ascendente = false;
        th.dataset.sortDir = 'desc';
    } else if (th) {
        th.dataset.sortDir = 'asc';
    }
    
    // Limpiar indicadores de otras columnas
    tabla.querySelectorAll('thead th').forEach(h => {
        if (h !== th) delete h.dataset.sortDir;
        const arrow = h.querySelector('.sort-arrow');
        if (arrow && h !== th) arrow.textContent = '';
    });
    
    // Actualizar flecha visual
    if (th) {
        let arrow = th.querySelector('.sort-arrow');
        if (!arrow) {
            arrow = document.createElement('span');
            arrow.className = 'sort-arrow ms-1';
            th.appendChild(arrow);
        }
        arrow.textContent = ascendente ? '▲' : '▼';
    }
    
    filas.sort((a, b) => {
        let valA = a.cells[colIndex]?.textContent?.trim() || '';
        let valB = b.cells[colIndex]?.textContent?.trim() || '';
        
        if (tipo === 'numero') {
            valA = parseFloat(valA.replace(/[^\d.-]/g, '')) || 0;
            valB = parseFloat(valB.replace(/[^\d.-]/g, '')) || 0;
        } else if (tipo === 'fecha') {
            // DD/MM/YYYY
            const pA = valA.split('/'); const pB = valB.split('/');
            valA = pA.length === 3 ? new Date(pA[2], pA[1]-1, pA[0]).getTime() : 0;
            valB = pB.length === 3 ? new Date(pB[2], pB[1]-1, pB[0]).getTime() : 0;
        } else {
            valA = valA.toLowerCase();
            valB = valB.toLowerCase();
        }
        
        if (valA < valB) return ascendente ? -1 : 1;
        if (valA > valB) return ascendente ? 1 : -1;
        return 0;
    });
    
    filas.forEach(fila => tbody.appendChild(fila));
}

// ===== NORMALIZACIÓN SIN TILDES PARA BÚSQUEDAS =====
function normalizarTextoBusqueda(valor) {
    return String(valor || '')
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '');
}

// ===== FILTRADO DE TABLAS =====
function filtrarTabla(tableId, inputId, columnas) {
    const input = document.getElementById(inputId);
    const tabla = document.getElementById(tableId);
    if (!input || !tabla) return;
    
    const texto = normalizarTextoBusqueda(input.value).trim();
    const filas = tabla.querySelectorAll('tbody tr');
    let visibles = 0;
    
    filas.forEach(fila => {
        let coincide = false;
        const cols = columnas || Array.from({length: fila.cells.length}, (_, i) => i);
        
        for (const col of cols) {
            const celda = fila.cells[col];
            if (celda) {
                const contenido = normalizarTextoBusqueda(celda.textContent);
                if (contenido.includes(texto)) {
                    coincide = true;
                    break;
                }
            }
        }
        
        fila.style.display = coincide ? '' : 'none';
        if (coincide) visibles++;
    });
    
    // Actualizar contador si existe
    const counter = document.getElementById(tableId + '-count');
    if (counter) counter.textContent = visibles;
}

// ===== FILTRADO POR SELECT =====
function filtrarPorSelect(tableId, selectId, colIndex) {
    const select = document.getElementById(selectId);
    const tabla = document.getElementById(tableId);
    if (!select || !tabla) return;
    
    const valor = normalizarTextoBusqueda(select.value).trim();
    const filas = tabla.querySelectorAll('tbody tr');
    
    filas.forEach(fila => {
        if (!valor) {
            fila.style.display = '';
            return;
        }
        const celda = fila.cells[colIndex];
        const contenido = celda ? normalizarTextoBusqueda(celda.textContent).trim() : '';
        fila.style.display = contenido.includes(valor) ? '' : 'none';
    });
}

// ===== NUMERACIÓN AUTOMÁTICA DE FILAS EN TODOS LOS MÓDULOS =====
function _tieneColumnaNumero(tabla) {
    const primerTh = tabla.querySelector('thead tr th');
    if (!primerTh) return false;
    const texto = primerTh.textContent.trim().toLowerCase();
    return texto === 'n°' || texto === 'nº' || texto === '#' || texto === 'pos.' || texto.startsWith('n° ') || texto.startsWith('nº ');
}

function renumerarTabla(tabla) {
    if (!tabla || tabla.dataset.noRowNumbers === '1') return;
    if (tabla.dataset.renumbering === '1') return;
    tabla.dataset.renumbering = '1';
    try {
        const thead = tabla.querySelector('thead');
        const tbody = tabla.querySelector('tbody');
        if (!thead || !tbody) return;

        let esAuto = tabla.dataset.autoRowNumbers === '1';
        if (!esAuto && !_tieneColumnaNumero(tabla)) {
            const headRows = thead.querySelectorAll('tr');
            if (headRows.length > 0) {
                const th = document.createElement('th');
                th.className = 'text-center align-middle sisgemosi-rownum-th';
                th.style.width = '52px';
                th.textContent = 'N°';
                if (headRows.length > 1) {
                    th.rowSpan = headRows.length;
                }
                headRows[0].insertBefore(th, headRows[0].firstElementChild);
            }
            const tfoot = tabla.querySelector('tfoot');
            if (tfoot) {
                tfoot.querySelectorAll('tr').forEach(tr => {
                    if (!tr.querySelector('.sisgemosi-rownum-foot')) {
                        const firstCell = tr.firstElementChild;
                        const cell = document.createElement(firstCell && firstCell.tagName === 'TH' ? 'th' : 'td');
                        cell.className = 'sisgemosi-rownum-foot';
                        tr.insertBefore(cell, firstCell);
                    }
                });
            }
            tabla.dataset.autoRowNumbers = '1';
            esAuto = true;
        }

        if (!esAuto) return;

        let contador = 1;
        tbody.querySelectorAll('tr').forEach(fila => {
            // Fila vacía / mensaje de carga con colspan
            if (fila.cells.length === 1 && fila.cells[0].colSpan > 1) {
                if (fila.cells[0].dataset.colspanAdjusted !== '1') {
                    fila.cells[0].colSpan = fila.cells[0].colSpan + 1;
                    fila.cells[0].dataset.colspanAdjusted = '1';
                }
                return;
            }

            let numCell = fila.querySelector(':scope > td.sisgemosi-rownum-cell');
            if (!numCell) {
                numCell = document.createElement('td');
                numCell.className = 'text-center fw-bold text-muted align-middle sisgemosi-rownum-cell';
                fila.insertBefore(numCell, fila.firstElementChild);
            }

            const oculta = fila.style.display === 'none' || fila.classList.contains('d-none');
            if (oculta) {
                numCell.textContent = '';
            } else {
                numCell.textContent = contador++;
            }
        });
    } finally {
        tabla.dataset.renumbering = '0';
    }
}

function observarTabla(tabla) {
    if (!tabla || tabla.dataset.rowObserverAttached === '1') return;
    const tbody = tabla.querySelector('tbody');
    if (!tbody) return;
    tabla.dataset.rowObserverAttached = '1';

    let pending = false;
    const observer = new MutationObserver(() => {
        if (tabla.dataset.renumbering === '1' || pending) return;
        pending = true;
        requestAnimationFrame(() => {
            pending = false;
            renumerarTabla(tabla);
        });
    });
    observer.observe(tbody, {
        childList: true,
        subtree: true,
        attributes: true,
        attributeFilter: ['style', 'class']
    });
}

function inicializarNumeracionTablas() {
    document.querySelectorAll('table').forEach(tabla => {
        renumerarTabla(tabla);
        observarTabla(tabla);
    });
}

// ===== EXPORTACIÓN GLOBAL DE RESULTADOS FILTRADOS (PDF / JPG / EXCEL) =====
async function exportarTablaFiltrada(tabla, formato, tituloPersonalizado) {
    if (!tabla) return;
    const ths = Array.from(tabla.querySelectorAll('thead tr:first-child th'));
    const indicesValidos = [];
    const headers = [];

    ths.forEach((th, idx) => {
        const texto = th.textContent.replace(/[↕▲▼]/g, '').replace(/\s+/g, ' ').trim();
        const lower = texto.toLowerCase();
        if (lower === 'acciones' || lower === 'acción' || lower === 'accion') return;
        indicesValidos.push(idx);
        headers.push(texto || `Col ${idx + 1}`);
    });

    const rows = [];
    tabla.querySelectorAll('tbody tr').forEach(tr => {
        if (tr.style.display === 'none' || tr.hidden || tr.classList.contains('d-none')) return;
        if (tr.cells.length === 1 && tr.cells[0].colSpan > 1) return;
        const rowVals = indicesValidos.map(idx => {
            const cell = tr.cells[idx];
            return cell ? cell.innerText.replace(/\s+/g, ' ').trim() : '';
        });
        if (rowVals.some(v => v !== '')) rows.push(rowVals);
    });

    if (!rows.length) {
        alert('No hay filas visibles para exportar con el filtro actual.');
        return;
    }

    const hTitulo = document.querySelector('h1, h2, h3, h4, h5');
    const titulo = tituloPersonalizado || (hTitulo ? hTitulo.textContent.replace(/\s+/g, ' ').trim() : 'REPORTE SISGEMOSI');
    const filtrosActivos = [];
    document.querySelectorAll('input[type="text"], input[type="search"], input[type="date"], select').forEach(el => {
        if (el.closest('.modal')) return;
        const val = (el.value || '').trim();
        if (val && val !== 'TODOS') {
            const etiqueta = el.options && el.selectedIndex >= 0 ? el.options[el.selectedIndex].text.trim() : val;
            if (etiqueta && !etiqueta.startsWith('--')) filtrosActivos.push(etiqueta);
        }
    });

    const metaToken = document.querySelector('meta[name="csrf-token"]');
    const csrfToken = metaToken ? metaToken.content : '';

    try {
        const res = await fetch(`/api/exportar-tabla/${formato}`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'X-CSRFToken': csrfToken,
            },
            body: JSON.stringify({
                titulo: titulo,
                subtitulo: filtrosActivos.length ? `Filtro: ${filtrosActivos.join(' | ')}` : 'Vista actual',
                headers: headers,
                rows: rows,
            }),
        });
        if (!res.ok) {
            const raw = await res.text().catch(() => '');
            let errMsg = '';
            try {
                const parsed = JSON.parse(raw);
                errMsg = parsed.error || '';
            } catch (_) {}
            if (!errMsg) {
                errMsg = res.status === 404
                    ? 'Ruta no encontrada (HTTP 404). Reinicia el servidor Python para cargar las nuevas rutas.'
                    : `No se pudo generar el reporte (HTTP ${res.status}).`;
            }
            throw new Error(errMsg);
        }
        const blob = await res.blob();
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        const extension = formato === 'excel' ? 'xlsx' : formato;
        a.download = `Reporte_Filtrado.${extension}`;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
    } catch (e) {
        alert(e.message || 'Error al exportar.');
    }
}

// ===== POST-FIRMAS PARA REPORTES DE BIENES =====
let _callbackFirmantesExport = null;

function _cargarFirmantesGuardados() {
    try {
        const raw = localStorage.getItem('sisgemosi_firmantes_v2');
        if (raw) {
            const arr = JSON.parse(raw);
            return Array.isArray(arr) ? arr : [];
        }
        const legacyRaw = localStorage.getItem('sisgemosi_firmantes_v1');
        const legacy = legacyRaw ? JSON.parse(legacyRaw) : [];
        return Array.isArray(legacy)
            ? [legacy[0] || {}, legacy[1] || {}, {}, {}]
            : [];
    } catch (_) {
        return [];
    }
}

function _guardarFirmantesLocal(firmantes) {
    try {
        localStorage.setItem('sisgemosi_firmantes_v2', JSON.stringify(firmantes));
    } catch (_) {}
}

function _leerFirmantesDelModal() {
    const res = [];
    for (let i = 1; i <= 4; i++) {
        const sel = document.querySelector(`.sisgemosi-firma-select[data-slot="${i}"]`);
        const nombre = (document.getElementById(`firmaNombre_${i}`)?.value || '').trim();
        const dni = (document.getElementById(`firmaDni_${i}`)?.value || '').trim();
        res.push({
            trabajador_id: sel ? sel.value : '',
            nombre: nombre,
            dni: dni,
        });
    }
    return res;
}

function configurarDestinatarioFirma(destinatario) {
    const sel = document.querySelector('.sisgemosi-firma-select[data-slot="3"]');
    const nombre = document.getElementById('firmaNombre_3');
    const dni = document.getElementById('firmaDni_3');
    const aviso = document.getElementById('destinatarioFirmaReporte');
    const fijar = Boolean(destinatario);

    if (sel) {
        sel.disabled = fijar;
        if (fijar) sel.value = destinatario.id || '';
    }
    if (nombre) {
        nombre.readOnly = fijar;
        if (fijar) nombre.value = destinatario.nombre || '';
    }
    if (dni) {
        dni.readOnly = fijar;
        if (fijar) dni.value = destinatario.dni || '';
    }
    if (aviso) {
        aviso.textContent = fijar
            ? `La persona destinataria de este reporte es ${destinatario.nombre} (DNI: ${destinatario.dni}); sus datos se fijan automáticamente.`
            : '';
        aviso.classList.toggle('d-none', !fijar);
    }
}

function solicitarFirmantesParaExportar(callback, destinatario = null) {
    const modalEl = document.getElementById('modalFirmantesReporte');
    if (!modalEl || !window.bootstrap) {
        callback(_cargarFirmantesGuardados(), 'entrega');
        return;
    }

    document.querySelectorAll('input[name="tipoActaReporte"]').forEach(r => { r.checked = false; });
    const errTipo = document.getElementById('tipoActaError');
    if (errTipo) errTipo.classList.add('d-none');

    const guardados = _cargarFirmantesGuardados();
    for (let i = 1; i <= 4; i++) {
        const item = guardados[i - 1] || {};
        const sel = document.querySelector(`.sisgemosi-firma-select[data-slot="${i}"]`);
        const nomInp = document.getElementById(`firmaNombre_${i}`);
        const dniInp = document.getElementById(`firmaDni_${i}`);
        if (sel) sel.value = item.trabajador_id || '';
        if (nomInp) nomInp.value = item.nombre || '';
        if (dniInp) dniInp.value = item.dni || '';
    }
    configurarDestinatarioFirma(destinatario);

    _callbackFirmantesExport = callback;
    bootstrap.Modal.getOrCreateInstance(modalEl).show();
}

function inicializarModalFirmantesReporte() {
    const modalEl = document.getElementById('modalFirmantesReporte');
    if (modalEl) {
        modalEl.addEventListener('hidden.bs.modal', () => configurarDestinatarioFirma(null));
    }

    document.querySelectorAll('input[name="tipoActaReporte"]').forEach(radio => {
        radio.addEventListener('change', () => {
            const errTipo = document.getElementById('tipoActaError');
            if (errTipo) errTipo.classList.add('d-none');
        });
    });

    document.querySelectorAll('.sisgemosi-firma-select').forEach(sel => {
        sel.addEventListener('change', () => {
            const slot = sel.dataset.slot;
            const opt = sel.options[sel.selectedIndex];
            const nomInp = document.getElementById(`firmaNombre_${slot}`);
            const dniInp = document.getElementById(`firmaDni_${slot}`);
            if (opt && opt.value) {
                if (nomInp) nomInp.value = opt.dataset.nombre || '';
                if (dniInp) dniInp.value = opt.dataset.dni || '';
            }
        });
    });

    const btnConfirmar = document.getElementById('btnConfirmarFirmantes');
    if (btnConfirmar) {
        btnConfirmar.addEventListener('click', () => {
            const tipoSel = document.querySelector('input[name="tipoActaReporte"]:checked');
            const errTipo = document.getElementById('tipoActaError');
            if (!tipoSel) {
                if (errTipo) errTipo.classList.remove('d-none');
                return;
            }
            if (errTipo) errTipo.classList.add('d-none');
            const tipoActa = tipoSel.value;

            const firmantes = _leerFirmantesDelModal();
            _guardarFirmantesLocal(firmantes);
            const modalEl = document.getElementById('modalFirmantesReporte');
            if (modalEl && window.bootstrap) {
                bootstrap.Modal.getInstance(modalEl)?.hide();
            }
            if (typeof _callbackFirmantesExport === 'function') {
                const cb = _callbackFirmantesExport;
                _callbackFirmantesExport = null;
                cb(firmantes, tipoActa);
            }
        });
    }
}

function inicializarBotonesExportacionTablas() {
    document.querySelectorAll('table').forEach(tabla => {
        if (tabla.dataset.noExport === '1' || tabla.closest('.modal')) return;
        if (!tabla.querySelector('thead') || !tabla.querySelector('tbody')) return;
        const wrapper = tabla.closest('.table-responsive') || tabla;
        if (wrapper.previousElementSibling && wrapper.previousElementSibling.classList.contains('sisgemosi-export-bar')) return;

        const bar = document.createElement('div');
        bar.className = 'sisgemosi-export-bar d-flex justify-content-end align-items-center gap-2 mb-2 no-print';

        const label = document.createElement('span');
        label.className = 'small text-muted me-1';
        label.textContent = 'Exportar vista filtrada:';

        const btnPdf = document.createElement('button');
        btnPdf.type = 'button';
        btnPdf.className = 'btn btn-outline-danger btn-sm fw-bold';
        btnPdf.innerHTML = '<i class="bi bi-file-earmark-pdf-fill me-1"></i>PDF';
        btnPdf.addEventListener('click', () => exportarTablaFiltrada(tabla, 'pdf'));

        const btnJpg = document.createElement('button');
        btnJpg.type = 'button';
        btnJpg.className = 'btn btn-outline-warning text-dark btn-sm fw-bold';
        btnJpg.innerHTML = '<i class="bi bi-file-earmark-image-fill me-1"></i>JPG';
        btnJpg.addEventListener('click', () => exportarTablaFiltrada(tabla, 'jpg'));

        const btnExcel = document.createElement('button');
        btnExcel.type = 'button';
        btnExcel.className = 'btn btn-outline-success btn-sm fw-bold';
        btnExcel.innerHTML = '<i class="bi bi-file-earmark-excel-fill me-1"></i>Excel';
        btnExcel.addEventListener('click', () => exportarTablaFiltrada(tabla, 'excel'));

        bar.appendChild(label);
        bar.appendChild(btnPdf);
        bar.appendChild(btnJpg);
        bar.appendChild(btnExcel);
        wrapper.parentNode.insertBefore(bar, wrapper);
    });
}

// ===== INICIALIZACIÓN AL CARGAR =====
document.addEventListener('DOMContentLoaded', function() {
    // Sincronizar icono del tema
    const savedTheme = localStorage.getItem('sisgemosi_theme') || 'light';
    actualizarIconoTema(savedTheme);

    // Numerar filas de todas las tablas en todos los módulos y submódulos
    inicializarNumeracionTablas();

    // Agregar botones de exportación PDF / JPG del resultado filtrado
    inicializarBotonesExportacionTablas();

    // Control Office (Guardar / No guardar / Cancelar) ante cambios pendientes
    inicializarControlSalidaSinGuardar();

    // Inicializar el modal de firmas cuando está disponible en esta página.
    inicializarModalFirmantesReporte();

    // Advertencia previa de confirmación antes de guardar cambios en formularios POST
    document.addEventListener('submit', function(e) {
        const form = e.target;
        if (!form || form.tagName !== 'FORM') return;
        const method = (form.getAttribute('method') || form.method || 'GET').toUpperCase();
        if (method !== 'POST') return;
        if (form.dataset.noConfirm === '1' || form.getAttribute('onsubmit')) return;

        const action = (form.getAttribute('action') || '').toLowerCase();
        if (
            action.includes('/login') ||
            action.includes('/consultar') ||
            action.includes('/exportar')
        ) {
            return;
        }

        if (!confirm('Advertencia: Se guardarán o modificarán los datos en el sistema. ¿Deseas continuar?')) {
            e.preventDefault();
            e.stopImmediatePropagation();
        }
    }, true);

    // Inicializar tooltips de Bootstrap
    const tooltipTriggerList = document.querySelectorAll('[data-bs-toggle="tooltip"]');
    tooltipTriggerList.forEach(el => new bootstrap.Tooltip(el));
});

// ===== CONTROL GLOBAL DE CAMBIOS SIN GUARDAR (ESTILO OFFICE: GUARDAR / NO GUARDAR / CANCELAR) =====
window.sisgemosiDirty = false;
window._sisgemosiActiveForm = null;
window._sisgemosiPendingNavUrl = null;

function marcarCambiosSinGuardar(activo = true, formRef = null) {
    window.sisgemosiDirty = Boolean(activo);
    if (activo && formRef) {
        window._sisgemosiActiveForm = formRef;
    } else if (!activo) {
        window._sisgemosiActiveForm = null;
    }
}

function _esCampoDeFiltro(el) {
    if (!el) return true;
    if (el.closest('.sisgemosi-no-dirty')) return true;
    const idName = `${el.id || ''} ${el.name || ''} ${el.placeholder || ''}`.toLowerCase();
    return /busc|filtr|filter|search/.test(idName);
}

function inicializarControlSalidaSinGuardar() {
    document.addEventListener('input', (e) => {
        const el = e.target;
        if (!el || !['INPUT', 'TEXTAREA', 'SELECT'].includes(el.tagName)) return;
        if (_esCampoDeFiltro(el)) return;
        const form = el.closest('form');
        if (form) {
            const method = (form.getAttribute('method') || form.method || 'GET').toUpperCase();
            if (method === 'POST' && !(form.getAttribute('action') || '').toLowerCase().includes('/login')) {
                marcarCambiosSinGuardar(true, form);
            }
        }
    }, true);

    document.addEventListener('change', (e) => {
        const el = e.target;
        if (!el || el.tagName !== 'SELECT') return;
        if (_esCampoDeFiltro(el)) return;
        const form = el.closest('form');
        if (form) {
            const method = (form.getAttribute('method') || form.method || 'GET').toUpperCase();
            if (method === 'POST' && !(form.getAttribute('action') || '').toLowerCase().includes('/login')) {
                marcarCambiosSinGuardar(true, form);
            }
        }
    }, true);

    document.addEventListener('submit', () => {
        marcarCambiosSinGuardar(false);
    }, true);

    document.addEventListener('click', (e) => {
        if (!window.sisgemosiDirty) return;
        const enlace = e.target.closest('a[href]');
        if (!enlace) return;
        const href = enlace.getAttribute('href') || '';
        if (!href || href.startsWith('#') || href.startsWith('javascript:') || enlace.target === '_blank' || enlace.hasAttribute('download')) {
            return;
        }
        e.preventDefault();
        window._sisgemosiPendingNavUrl = enlace.href;
        const modalEl = document.getElementById('modalCambiosSinGuardar');
        if (modalEl && window.bootstrap) {
            bootstrap.Modal.getOrCreateInstance(modalEl).show();
        } else if (confirm('Tienes cambios sin guardar. ¿Salir sin guardar?')) {
            marcarCambiosSinGuardar(false);
            window.location.href = enlace.href;
        }
    }, true);

    const btnNoGuardar = document.getElementById('btnModalNoGuardarSalir');
    const btnGuardar = document.getElementById('btnModalGuardarSalir');
    const modalEl = document.getElementById('modalCambiosSinGuardar');

    if (btnNoGuardar) {
        btnNoGuardar.addEventListener('click', () => {
            const destino = window._sisgemosiPendingNavUrl;
            marcarCambiosSinGuardar(false);
            if (modalEl && window.bootstrap) bootstrap.Modal.getInstance(modalEl)?.hide();
            if (destino) window.location.href = destino;
        });
    }

    if (btnGuardar) {
        btnGuardar.addEventListener('click', async () => {
            const destino = window._sisgemosiPendingNavUrl;
            if (typeof window.sisgemosiGuardarCambios === 'function') {
                btnGuardar.disabled = true;
                try {
                    const ok = await window.sisgemosiGuardarCambios();
                    if (ok !== false) {
                        marcarCambiosSinGuardar(false);
                        if (modalEl && window.bootstrap) bootstrap.Modal.getInstance(modalEl)?.hide();
                        if (destino) window.location.href = destino;
                    }
                } finally {
                    btnGuardar.disabled = false;
                }
                return;
            }
            if (window._sisgemosiActiveForm) {
                if (modalEl && window.bootstrap) bootstrap.Modal.getInstance(modalEl)?.hide();
                if (typeof window._sisgemosiActiveForm.requestSubmit === 'function') {
                    window._sisgemosiActiveForm.requestSubmit();
                } else {
                    window._sisgemosiActiveForm.submit();
                }
                return;
            }
            marcarCambiosSinGuardar(false);
            if (modalEl && window.bootstrap) bootstrap.Modal.getInstance(modalEl)?.hide();
            if (destino) window.location.href = destino;
        });
    }

    window.addEventListener('beforeunload', (e) => {
        if (!window.sisgemosiDirty) return;
        e.preventDefault();
        e.returnValue = '';
    });
}
