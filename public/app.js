'use strict';

// ─── Tipo de Proyecto ─────────────────────────────────────────────────────────

const TIPO_CONFIG = {
  areas_verdes:  { label: 'Áreas Verdes y Plazas',                normas: 'RNE CE.030 · A.120 · IS.010 · EM.010 · NTP 900.058' },
  vial:          { label: 'Pavimentación y Vías',                  normas: 'DG-2018 · EG-2013 · CE.010 · Manual Carreteras MTC' },
  saneamiento:   { label: 'Saneamiento (Agua y Alcantarillado)',   normas: 'OS.010 · OS.050 · OS.070 · OS.090 · DS 031-2010-SA' },
  edificaciones: { label: 'Edificaciones (Colegios, Postas)',      normas: 'E.020 · E.030 · E.060 · A.040 · A.120' },
  electrico:     { label: 'Eléctrico (Redes MT/BT, Alumbrado)',   normas: 'CNE Utilización · CNE Suministro · DGE · R.M. 175-2008-MEM' },
  otro:          { label: 'Otro (Genérico)',                       normas: 'Directiva 007-2025-OECE-CD · Ley 32069 · RNE aplicable' },
};

// ─── State ────────────────────────────────────────────────────────────────────

const MAX_FILE_BYTES = 100 * 1024 * 1024; // 100MB
const WARN_FILE_BYTES = 20 * 1024 * 1024; // 20MB

const GROUPS = ['RESUMEN_ET', 'EETT', 'MEMORIA', 'PRESUPUESTO', 'METRADOS', 'ESTUDIOS', 'PLANOS', 'FORMULA', 'CALCULO', 'CRONOGRAMA', 'OTROS'];
const COMP_GROUPS = ['RESUMEN_ET', 'EETT', 'MEMORIA', 'PRESUPUESTO', 'METRADOS', 'ESTUDIOS', 'PLANOS', 'FORMULA', 'CALCULO', 'CRONOGRAMA', 'OTROS'];

const GROUP_LABELS = {
  RESUMEN_ET: 'Resumen del Expediente',
  EETT: 'Especificaciones Técnicas',
  MEMORIA: 'Memoria Descriptiva',
  PRESUPUESTO: 'Presupuesto y APUs',
  METRADOS: 'Metrados',
  ESTUDIOS: 'Estudios de Ingeniería',
  PLANOS: 'Planos',
  FORMULA: 'Fórmula Polinómica',
  CALCULO: 'Memorias de Cálculo',
  CRONOGRAMA: 'Cronogramas',
  OTROS: 'Documentos Complementarios',
};

const BASES_GROUPS = [
  'COMPL_BASES', 'MERCADO',
  'ET_RESUMEN', 'ET_EETT', 'ET_MEMORIA', 'ET_PRESUPUESTO', 'ET_METRADOS',
  'ET_ESTUDIOS', 'ET_PLANOS', 'ET_FORMULA', 'ET_CALCULO', 'ET_CRONOGRAMA',
  'ET_COMPL_ET',
];

const ET_GRUPOS_LIST = ['ET_RESUMEN','ET_EETT','ET_MEMORIA','ET_PRESUPUESTO','ET_METRADOS','ET_ESTUDIOS','ET_PLANOS','ET_FORMULA','ET_CALCULO','ET_CRONOGRAMA','ET_COMPL_ET'];
const BASES_PROC_LIST = ['MERCADO','COMPL_BASES'];

const BASES_GROUP_LABELS = {
  ET_RESUMEN:       'ET — Resumen del Expediente',
  ET_EETT:          'ET — Especificaciones Técnicas',
  ET_MEMORIA:       'ET — Memoria Descriptiva',
  ET_PRESUPUESTO:   'ET — Presupuesto y APUs',
  ET_METRADOS:      'ET — Metrados',
  ET_ESTUDIOS:      'ET — Estudios de Ingeniería',
  ET_PLANOS:        'ET — Planos',
  ET_FORMULA:       'ET — Fórmula Polinómica',
  ET_CALCULO:       'ET — Memorias de Cálculo',
  ET_CRONOGRAMA:    'ET — Cronogramas',
  ET_CRONOGRAMAS:   'ET — Cronogramas',
  ET_COMPL_ET:      'ET — Documentos Complementarios',
  MERCADO:          'Estudio de Mercado',
  COMPL_BASES:      'Bases del Proceso y Complementarios',
  ET_BASES:         'ET vs Bases — Dictamen de Consistencia',
};

const TIPO_LABEL_ES = {
  vial: 'Pavimentación y Vías', saneamiento: 'Saneamiento (Agua y Alcantarillado)',
  electrico: 'Eléctrico (Redes MT/BT, Alumbrado)', edificaciones: 'Edificaciones',
  areas_verdes: 'Áreas Verdes y Plazas', otro: 'Otro (Genérico)', desconocido: 'no identificado',
};

const BASES_TIPO_CONFIG = {
  areas_verdes:  { label: 'Áreas Verdes y Plazas',                normas: 'RNE CE.030 · A.120 · NTP 900.058' },
  vial:          { label: 'Pavimentación y Vías',                  normas: 'DG-2018 · EG-2013 · CE.010' },
  saneamiento:   { label: 'Saneamiento (Agua y Alcantarillado)',   normas: 'OS.010 · OS.050 · OS.070 · OS.090' },
  edificaciones: { label: 'Edificaciones (Colegios, Postas)',      normas: 'E.020 · E.030 · E.060 · A.040 · A.120' },
  electrico:     { label: 'Eléctrico (Redes MT/BT, Alumbrado)',   normas: 'CNE · DGE · R.M. 175-2008-MEM' },
  otro:          { label: 'Otro (Genérico)',                       normas: 'Directiva 003-2025-OECE-CD · Ley 32069' },
};

const groupFiles = {};
const compatibilidadFiles = {};
const basesFiles = {};
let projectType = null;
let compatibilidadProjectType = null;
let basesProjectType = null;
let analysisResults = [];
let compatibilidadResults = [];
let basesResults = [];
let isAnalyzing = false;
let isAnalyzingComp = false;
let isAnalyzingBases = false;
let fichaResult = null;
let consolidatedResult = null;
let consolidadoBases = null;
let soloBasesResult = null;

GROUPS.forEach(g => { groupFiles[g] = []; });
COMP_GROUPS.forEach(g => { compatibilidadFiles[g] = []; });
BASES_GROUPS.forEach(g => { basesFiles[g] = []; });


// ─── Boot ─────────────────────────────────────────────────────────────────────

document.addEventListener('DOMContentLoaded', () => {
  GROUPS.forEach(g => setupDropZone(g));
  BASES_GROUPS.forEach(g => setupBasesDropZone(g));
  COMP_GROUPS.forEach(g => setupCompDropZone(g));
  updateTipoRequired();
  updateBasesTipoRequired();
  updateCompTipoRequired();
});

// ─── Tab Navigation ──────────────────────────────────────────────────────────

function switchTab(tabId) {
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  document.querySelectorAll('.tab-panel').forEach(p => p.classList.add('hidden'));

  document.getElementById(`tab-${tabId}`).classList.add('active');
  document.getElementById(`panel-${tabId}`).classList.remove('hidden');
  
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

// ─── Tipo de obra requerido ───────────────────────────────────

function updateTipoRequired() {
  const msg = document.getElementById('tipo-required-msg');
  const btn = document.getElementById('btn-analyze');
  const ok = !!projectType;
  if (msg) msg.classList.toggle('visible', !ok);
  if (btn) btn.disabled = !ok || isAnalyzing;
}

function updateBasesTipoRequired() {
  const msg = document.getElementById('tipo-required-msg-bases');
  const btn = document.getElementById('btn-analyze-bases');
  const ok = !!basesProjectType;
  if (msg) msg.classList.toggle('visible', !ok);
  if (btn) btn.disabled = !ok || isAnalyzingBases;
}

function updateCompTipoRequired() {
  const msg = document.getElementById('tipo-required-msg-comp');
  const btn = document.getElementById('btn-analyze-comp');
  const ok = !!compatibilidadProjectType;
  if (msg) msg.classList.toggle('visible', !ok);
  if (btn) btn.disabled = !ok || isAnalyzingComp;
}

// ─── Detección de tipo de obra (Corrección 3) ────────────────────────────────

async function detectTipoFromFiles(filesArr) {
  const sample = filesArr.filter(f => /\.pdf$/i.test(f.name)).slice(0, 2);
  if (sample.length === 0) return { tipoDetectado: 'desconocido', counts: {} };
  const fd = new FormData();
  sample.forEach(f => fd.append('files', f));
  try {
    const resp = await fetch('/api/detect-tipo-obra', { method: 'POST', body: fd });
    if (!resp.ok) return { tipoDetectado: 'desconocido', counts: {} };
    return await resp.json();
  } catch (e) {
    console.warn('[detect-tipo-obra]', e);
    return { tipoDetectado: 'desconocido', counts: {} };
  }
}

async function checkTipoCoherence(selectedTipo, filesForDetection, scrollTipoSelector) {
  if (!filesForDetection.length) return true;
  const { tipoDetectado } = await detectTipoFromFiles(filesForDetection);
  if (tipoDetectado === 'desconocido' || tipoDetectado === selectedTipo || selectedTipo === 'otro') return true;
  const detLbl = TIPO_LABEL_ES[tipoDetectado] || tipoDetectado;
  const selLbl = TIPO_LABEL_ES[selectedTipo] || selectedTipo;
  const ok = confirm(`⚠️ El expediente parece ser de tipo ${detLbl} pero seleccionó ${selLbl}. \n\nAceptar = Continuar de todas formas\nCancelar = Cambiar tipo`);
  if (!ok && typeof scrollTipoSelector === 'function') scrollTipoSelector();
  return ok;
}

// ─── Tipo selector ────────────────────────────────────────────────────────────

function selectTipo(tipo) {
  projectType = tipo;
  document.querySelectorAll('#panel-et .tipo-btn').forEach(btn => {
    btn.classList.toggle('selected', btn.dataset.tipo === tipo);
  });
  const cfg = TIPO_CONFIG[tipo];
  if (cfg) {
    document.querySelector('.header-sub').textContent = `${cfg.label} — Región Ica, Perú`;
    document.querySelector('.header-norm').textContent = cfg.normas;
  }
  updateTipoRequired();
}

// ─── File handling ────────────────────────────────────────────────────────────

function isSupported(file, grupo) {
  if (grupo === 'PLANOS') return /\.(pdf|jpe?g|png)$/i.test(file.name);
  return /\.(pdf|docx?|xlsx?)$/i.test(file.name);
}

function setupDropZone(grupo) {
  const zone = document.getElementById(`zone-${grupo}`);

  zone.addEventListener('dragover', e => {
    e.preventDefault();
    zone.classList.add('drag-over');
  });

  zone.addEventListener('dragleave', e => {
    if (!zone.contains(e.relatedTarget)) zone.classList.remove('drag-over');
  });

  zone.addEventListener('drop', e => {
    e.preventDefault();
    zone.classList.remove('drag-over');
    const files = Array.from(e.dataTransfer.files).filter(f => isSupported(f, grupo));
    if (files.length) addFiles(grupo, files);
  });

  zone.addEventListener('click', () => {
    if (isAnalyzing) return;
    const input = document.createElement('input');
    input.type = 'file';
    input.multiple = true;
    input.accept = grupo === 'PLANOS'
      ? '.pdf,.jpg,.jpeg,.png'
      : '.pdf,.docx,.doc,.xlsx,.xls';
    input.onchange = () => {
      const files = Array.from(input.files).filter(f => isSupported(f, grupo));
      if (files.length) addFiles(grupo, files);
    };
    input.click();
  });
}

function addFiles(grupo, newFiles) {
  const oversized = newFiles.filter(f => f.size > MAX_FILE_BYTES);
  if (oversized.length > 0) {
    alert(
      `Los siguientes archivos superan el límite de 100MB:\n` +
      oversized.map(f => `• ${f.name} (${(f.size / 1024 / 1024).toFixed(1)}MB)`).join('\n') +
      `\n\nIntente comprimir el PDF antes de cargarlo.`
    );
    newFiles = newFiles.filter(f => f.size <= MAX_FILE_BYTES);
  }
  const existing = new Set(groupFiles[grupo].map(f => f.name + f.size));
  newFiles.forEach(f => {
    if (!existing.has(f.name + f.size)) groupFiles[grupo].push(f);
  });
  renderFileList(grupo);
}

function removeFile(grupo, idx) {
  groupFiles[grupo].splice(idx, 1);
  renderFileList(grupo);
}

function renderFileList(grupo, ocrSet, visionSet) {
  const list = document.getElementById(`files-${grupo}`);
  const badge = document.getElementById(`badge-${grupo}`);
  const files = groupFiles[grupo];

  badge.textContent = `${files.length} ${files.length === 1 ? 'archivo' : 'archivos'}`;
  list.innerHTML = '';

  files.forEach((f, i) => {
    const ext = f.name.split('.').pop().toLowerCase();
    const isOcr = ocrSet && ocrSet.has(f.name);
    const isVision = visionSet && visionSet.has(f.name);
    const li = document.createElement('li');
    li.className = 'file-item';
    li.innerHTML = `
      <span class="file-ext ${ext}">${ext.toUpperCase()}</span>
      <span class="file-name" title="${esc(f.name)}">${esc(f.name)}</span>
      ${isOcr ? '<span class="file-ocr-badge" title="Texto extraído por OCR">OCR</span>' : ''}
      ${isVision ? '<span class="file-vision-badge" title="Procesado con Claude Vision (OCR deficiente)">VISION</span>' : ''}
      <button class="file-remove" title="Quitar" onclick="removeFile('${grupo}', ${i})">&#x2715;</button>
    `;
    list.appendChild(li);
  });
}

// ─── Analysis ─────────────────────────────────────────────────────────────────

async function startAnalysis() {
  const proyecto = document.getElementById('proyecto').value.trim();
  const ubicacion = document.getElementById('ubicacion').value.trim();

  if (!projectType) {
    updateTipoRequired();
    document.getElementById('sec-tipo').scrollIntoView({ behavior: 'smooth' });
    return;
  }
  if (!proyecto) { alert('Ingresa el nombre del proyecto antes de analizar.'); return; }

  const hasFiles = GROUPS.some(g => groupFiles[g].length > 0);
  if (!hasFiles) { alert('Carga al menos un documento en cualquier grupo para iniciar el análisis.'); return; }

  setGlobalStatus('Detectando tipo de obra real del expediente...', true);
  const sample = [];
  for (const g of GROUPS) {
    if (groupFiles[g].length > 0) sample.push(...groupFiles[g].slice(0, 1));
    if (sample.length >= 2) break;
  }
  const ok = await checkTipoCoherence(projectType, sample, () => document.getElementById('sec-tipo').scrollIntoView({ behavior: 'smooth' }));
  if (!ok) { setGlobalStatus('', false); return; }

  isAnalyzing = true;
  analysisResults = [];
  fichaResult = null;
  consolidatedResult = null;

  document.getElementById('btn-analyze').disabled = true;
  document.getElementById('sec-results').classList.add('hidden');
  setGlobalStatus('Iniciando análisis secuencial...', true);

  // --- INICIO DEL BUCLE PRINCIPAL CORREGIDO ---
    for (const g of GROUPS) {
      if (!groupFiles[g] || groupFiles[g].length === 0) {
        setGroupStatus(g, 'skipped');
        continue;
      }
  
      setGroupStatus(g, 'analyzing');
  
      const allFiles = groupFiles[g];
      const CHUNK_SIZE = 10; 
      const totalChunks = Math.ceil(allFiles.length / CHUNK_SIZE);
      
      let combinedData = { grupo: g, hallazgos: [], resumen: '', archivos: allFiles.length, ocrFiles: [], visionFiles: [] };
  
      try {
          for (let c = 0; c < totalChunks; c++) {
            setGlobalStatus(`Analizando ${GROUP_LABELS[g]} (Lote ${c + 1}/${totalChunks})...`, true);
            const chunkFiles = allFiles.slice(c * CHUNK_SIZE, (c + 1) * CHUNK_SIZE);
            
            const fd = new FormData();
            fd.append('grupo', g);
            fd.append('proyecto', proyecto); 
            fd.append('ubicacion', ubicacion);
            fd.append('tipo', projectType);
            chunkFiles.forEach(f => fd.append('files', f));
  
            let resp;
            let retries = 3;
            let delay = 2000;
            
            for (let i = 0; i < retries; i++) {
              resp = await fetch('/api/analyze-group', { method: 'POST', body: fd });
              if (resp.status === 429 || resp.status >= 500) {
                await new Promise(r => setTimeout(r, delay));
                delay *= 2;
              } else { break; }
            }
  
            const data = await resp.json().catch(() => ({ hallazgos: [] }));
            if (!resp.ok) throw new Error(data.error || `HTTP ${resp.status}`);
  
            if (data.hallazgos) combinedData.hallazgos.push(...data.hallazgos);
            combinedData.resumen += (data.resumen || '') + ' ';
          } // Cierra el for de los lotes
  
          // Guardamos los datos combinados al terminar los lotes
          analysisResults.push(combinedData);
          if (g === 'RESUMEN_ET') fichaResult = combinedData;
          setGroupStatus(g, 'done-ok', combinedData.hallazgos.length);
          
      } catch (err) {
          setGroupStatus(g, 'error', 0, err.message);
          console.error(`Error en grupo ${g}:`, err);
      }
    } // Cierra el for principal
    // --- FIN DEL BUCLE PRINCIPAL CORREGIDO ---
    if (analysisResults.length > 0) {
    setGlobalStatus('Consolidando hallazgos y emitiendo dictamen...', true);
    try {
      const resp = await fetch('/api/consolidate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ proyecto, ubicacion, tipo: projectType, resultados: analysisResults }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || `HTTP ${resp.status}`);
      consolidatedResult = data;
    } catch (err) {
      console.error('[consolidate]', err);
      setGlobalStatus('Error en la consolidación: ' + err.message, false);
    }
  }

  isAnalyzing = false;
  document.getElementById('btn-analyze').disabled = false;
  setGlobalStatus('Análisis completado.', false);
  renderResults(proyecto, ubicacion);
}
// ─── Render results ───────────────────────────────────────────────────────────

function renderResults(proyecto, ubicacion) {
  console.log('[render] analysisResults:', analysisResults);
  console.log('[render] consolidatedResult:', consolidatedResult);
  document.getElementById('sec-results').classList.remove('hidden');

  // Ficha de Identificación (primera, antes del dictamen)
  renderFicha(fichaResult?.ficha || null);

  // Verdict
  if (consolidatedResult) renderVerdict(consolidatedResult);

  // Stats
  renderStats(consolidatedResult);

  // Executive summary
  renderResumenEjecutivo(proyecto, ubicacion);

  // Group results
  const container = document.getElementById('group-results');
  container.innerHTML = '';
  analysisResults.filter(r => r.grupo !== 'RESUMEN_ET').forEach(r => container.appendChild(buildGroupResult(r)));

  // Cross inconsistencies
  const cruzadas = consolidatedResult?.inconsistencias_cruzadas || [];
  const secCruzadas = document.getElementById('sec-cruzadas');
  const listCruzadas = document.getElementById('cruzadas-list');
  if (cruzadas.length > 0) {
    listCruzadas.innerHTML = '';
    cruzadas.forEach(c => {
      const div = document.createElement('div');
      div.className = 'cruzada-item';
      div.innerHTML = `
        <div class="cruzada-grupos">${esc((c.grupos_involucrados || []).join(' &nbsp;/&nbsp; '))}</div>
        <div class="cruzada-desc">${esc(c.descripcion)}</div>
        <div class="cruzada-rec">Recomendacion: ${esc(c.recomendacion)}</div>
      `;
      listCruzadas.appendChild(div);
    });
    secCruzadas.classList.remove('hidden');
  } else {
    secCruzadas.classList.add('hidden');
  }

  document.getElementById('sec-results').scrollIntoView({ behavior: 'smooth' });
}

function renderFicha(ficha) {
  const sec = document.getElementById('sec-ficha');
  const content = document.getElementById('ficha-content');
  if (!ficha || Object.keys(ficha).length === 0) {
    sec.classList.add('hidden');
    return;
  }
  const LABELS = {
    nombre:      'Nombre del Proyecto',
    entidad:     'Entidad Convocante',
    ubicacion:   'Ubicación',
    monto:       'Presupuesto Total',
    plazo:       'Plazo de Ejecución',
    modalidad:   'Modalidad de Ejecución',
    proyectista: 'Profesional Responsable',
    fecha:       'Fecha de Elaboración',
    codigo:      'Código SNIP / CUI',
    objetivo:    'Objetivo del Proyecto',
  };
  const rows = Object.entries(LABELS).map(([key, lbl]) => {
    const val = ficha[key] || '—';
    const full = (key === 'nombre' || key === 'objetivo') ? ' ficha-full' : '';
    return `<div class="ficha-row${full}"><span class="ficha-lbl">${lbl}</span><span class="ficha-val">${esc(val)}</span></div>`;
  }).join('');
  content.innerHTML = `<div class="ficha-grid">${rows}</div>`;
  sec.classList.remove('hidden');
}

function renderVerdict(data) {
  const box = document.getElementById('verdict-box');
  const text = document.getElementById('verdict-text');
  const justif = document.getElementById('verdict-justif');

  box.className = 'verdict-box';
  const d = data.dictamen || 'REQUIERE CORRECCIÓN';
  if (d === 'CONFORME') box.classList.add('conforme');
  else if (d === 'NO PROCEDE EL PROCESO') box.classList.add('no-procede');
  else box.classList.add('requiere');

  text.textContent = d;
  justif.textContent = data.justificacion_dictamen || '';
}

function renderStats(data) {
  const bar = document.getElementById('stats-bar');
  if (!data?.estadisticas) { bar.innerHTML = ''; return; }
  const s = data.estadisticas;
  bar.innerHTML = `
    <div class="stat-chip total">
      <div><div class="stat-num">${s.total_hallazgos}</div><div class="stat-lbl">TOTAL</div></div>
    </div>
    <div class="stat-chip error">
      <div><div class="stat-num">${s.errores_diseno}</div><div class="stat-lbl">ERRORES DE DISEÑO</div></div>
    </div>
    <div class="stat-chip warn">
      <div><div class="stat-num">${s.inconsistencias}</div><div class="stat-lbl">INCONSISTENCIAS</div></div>
    </div>
    <div class="stat-chip omit">
      <div><div class="stat-num">${s.omisiones}</div><div class="stat-lbl">OMISIONES</div></div>
    </div>
    <div class="stat-chip obs">
      <div><div class="stat-num">${s.observaciones}</div><div class="stat-lbl">OBSERVACIONES</div></div>
    </div>
  `;
}

function buildGroupResult(resultado) {
  const grupo = resultado.grupo;
  const label = GROUP_LABELS[grupo] || grupo;
  const hallazgos = resultado.hallazgos || [];
  const n = hallazgos.length;
  const hasError = hallazgos.some(h => h.tipo === 'ERROR DE DISEÑO');
  const hasInconsist = hallazgos.some(h => h.tipo === 'INCONSISTENCIA DOCUMENTAL');

  let countClass = 'count-zero';
  if (n > 0) countClass = hasError ? 'count-err' : hasInconsist ? 'count-warn' : 'count-ok';

  const id = `gr-${grupo}`;
  const wrap = document.createElement('div');
  wrap.className = 'group-result';
  wrap.innerHTML = `
    <div class="group-result-header" onclick="toggleGroup('${id}')">
      <div class="group-result-icon">${grupo.substring(0,2)}</div>
      <div class="group-result-name">${esc(label)}</div>
      <span class="group-result-count ${countClass}">${n} hallazgo${n !== 1 ? 's' : ''}</span>
      <span class="chevron" id="chev-${id}">&#9660;</span>
    </div>
    <div class="group-result-body" id="${id}">
      <div class="group-summary-text">${esc(resultado.resumen || '')}</div>
      ${buildFindingsTable(hallazgos)}
    </div>
  `;
  return wrap;
}

function buildFindingsTable(hallazgos) {
  if (!hallazgos.length) return '<p style="font-size:12px;color:#6b7280;font-style:italic;">Sin hallazgos identificados.</p>';
  const rows = hallazgos.map(h => {
    const cls = tipoCls(h.tipo);
    return `
      <tr>
        <td style="white-space:nowrap;font-weight:700;color:#374151;">${esc(h.id || '')}</td>
        <td><span class="tipo-badge ${cls}">${esc(h.tipo)}</span></td>
        <td style="color:#6b7280;">${esc(h.documento || '')}</td>
        <td>${esc(h.descripcion || '')}</td>
        <td style="color:#2563eb;white-space:nowrap;">${esc(h.articulo_normativo || '')}</td>
        <td style="color:#15803d;">${esc(h.recomendacion || '')}</td>
      </tr>
    `;
  }).join('');
  return `
    <div style="overflow-x:auto;">
      <table class="findings-table">
        <colgroup>
          <col style="width:5%">
          <col style="width:12%">
          <col style="width:10%">
          <col style="width:30%">
          <col style="width:18%">
          <col style="width:25%">
        </colgroup>
        <thead>
          <tr>
            <th>ID</th><th>Tipo</th><th>Documento</th>
            <th>Descripcion</th><th>Norma</th><th>Recomendacion</th>
          </tr>
        </thead>
        <tbody>${rows}</tbody>
      </table>
    </div>
  `;
}

function renderResumenEjecutivo(proyecto, ubicacion) {
  const container = document.getElementById('resumen-content');
  if (!container) return;

  const fecha = new Date().toLocaleDateString('es-PE', { year: 'numeric', month: 'long', day: 'numeric' });

  let totalDocs = 0;
  let cntErr = 0, cntInc = 0, cntOmi = 0, cntObs = 0;

  // Corrección 2 — consolidar por grupo: una sola fila por grupo aunque haya múltiples archivos/resultados
  const grouped = new Map();
  analysisResults.filter(r => r.grupo !== 'RESUMEN_ET').forEach(r => {
    const key = r.grupo;
    if (!grouped.has(key)) {
      grouped.set(key, { label: GROUP_LABELS[r.grupo] || r.grupo, docs: 0, err: 0, inc: 0, omi: 0, obs: 0, total: 0 });
    }
    const acc = grouped.get(key);
    acc.docs += (r.archivos || 0);
    const hallazgos = r.hallazgos || [];
    hallazgos.forEach(h => {
      if (h.tipo === 'ERROR DE DISEÑO')           { acc.err++; cntErr++; }
      else if (h.tipo === 'INCONSISTENCIA DOCUMENTAL') { acc.inc++; cntInc++; }
      else if (h.tipo === 'OMISIÓN')              { acc.omi++; cntOmi++; }
      else                                        { acc.obs++; cntObs++; }
    });
    acc.total += hallazgos.length;
    totalDocs += (r.archivos || 0);
  });
  const groupRows = Array.from(grouped.values());

  const cntTot = cntErr + cntInc + cntOmi + cntObs;

  const tipoLabel = projectType ? (TIPO_CONFIG[projectType]?.label || projectType) : '—';
  const metaHTML = `
    <div class="re-meta">
      <div class="re-meta-row"><span class="re-meta-lbl">Tipo de Proyecto</span><span class="re-meta-val">${esc(tipoLabel)}</span></div>
      <div class="re-meta-row"><span class="re-meta-lbl">Proyecto</span><span class="re-meta-val">${esc(proyecto)}</span></div>
      <div class="re-meta-row"><span class="re-meta-lbl">Ubicación</span><span class="re-meta-val">${esc(ubicacion || '—')}</span></div>
      <div class="re-meta-row"><span class="re-meta-lbl">Fecha de análisis</span><span class="re-meta-val">${esc(fecha)}</span></div>
      <div class="re-meta-row"><span class="re-meta-lbl">Documentos analizados</span><span class="re-meta-val">${totalDocs}</span></div>
    </div>`;

  const chipsHTML = `
    <div class="re-subtitle">Hallazgos por Tipo</div>
    <div class="re-tipo-grid">
      <div class="re-chip total"><span class="re-chip-n">${cntTot}</span><span class="re-chip-lbl">TOTAL</span></div>
      <div class="re-chip error"><span class="re-chip-n">${cntErr}</span><span class="re-chip-lbl">ERRORES<br>DE DISEÑO</span></div>
      <div class="re-chip warn"><span class="re-chip-n">${cntInc}</span><span class="re-chip-lbl">INCONSISTENCIAS</span></div>
      <div class="re-chip omit"><span class="re-chip-n">${cntOmi}</span><span class="re-chip-lbl">OMISIONES</span></div>
      <div class="re-chip obs"><span class="re-chip-n">${cntObs}</span><span class="re-chip-lbl">OBSERVACIONES</span></div>
    </div>`;

  const tableRows = groupRows.map(r => `
    <tr>
      <td>${esc(r.label)}</td>
      <td class="re-td-c">${r.docs}</td>
      <td class="re-td-c" style="color:${r.err > 0 ? '#dc2626' : '#6b7280'};font-weight:${r.err > 0 ? '700' : '400'}">${r.err}</td>
      <td class="re-td-c" style="color:${r.inc > 0 ? '#d97706' : '#6b7280'};font-weight:${r.inc > 0 ? '700' : '400'}">${r.inc}</td>
      <td class="re-td-c" style="color:${r.omi > 0 ? '#7c3aed' : '#6b7280'};font-weight:${r.omi > 0 ? '700' : '400'}">${r.omi}</td>
      <td class="re-td-c" style="color:${r.obs > 0 ? '#0891b2' : '#6b7280'}">${r.obs}</td>
      <td class="re-td-c" style="font-weight:700">${r.total}</td>
    </tr>`).join('');

  const groupTableHTML = `
    <div class="re-subtitle">Hallazgos por Grupo de Documentos</div>
    <div style="overflow-x:auto;">
      <table class="findings-table">
        <thead>
          <tr>
            <th>Grupo</th><th class="re-td-c">Docs</th>
            <th class="re-td-c">Errores</th><th class="re-td-c">Inconsist.</th>
            <th class="re-td-c">Omisiones</th><th class="re-td-c">Observ.</th>
            <th class="re-td-c">Total</th>
          </tr>
        </thead>
        <tbody>${tableRows}</tbody>
      </table>
    </div>`;

  const concl = consolidatedResult?.resumen_ejecutivo || '';
  const conclusionHTML = concl ? `
    <div class="re-subtitle">Conclusión General</div>
    <div class="re-conclusion">${esc(concl)}</div>` : '';

  container.innerHTML = metaHTML + chipsHTML + groupTableHTML + conclusionHTML;
}

function tipoCls(tipo) {
  if (tipo === 'ERROR DE DISEÑO') return 'error';
  if (tipo === 'INCONSISTENCIA DOCUMENTAL') return 'warn';
  if (tipo === 'OMISIÓN') return 'omit';
  return 'obs';
}

function toggleGroup(id) {
  const body = document.getElementById(id);
  const chev = document.getElementById(`chev-${id}`);
  body.classList.toggle('open');
  chev.classList.toggle('open');
}

// ─── Export ───────────────────────────────────────────────────────────────────

async function exportWord() {
  const proyecto = document.getElementById('proyecto').value.trim() || 'Proyecto';
  const ubicacion = document.getElementById('ubicacion').value.trim();
  const btn = document.getElementById('btn-export');

  btn.disabled = true;
  btn.textContent = 'Generando Word...';

  try {
    const resp = await fetch('/api/export', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        proyecto, ubicacion,
        tipo: projectType || 'areas_verdes',
        resultados: analysisResults,
        consolidado: consolidatedResult || {},
      }),
    });

    if (!resp.ok) {
      const err = await resp.json();
      throw new Error(err.error || `HTTP ${resp.status}`);
    }

    const blob = await resp.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Informe_ET_${proyecto.replace(/[^\w\s-]/g, '').replace(/\s+/g, '_').substring(0, 50)}.docx`;
    a.click();
    URL.revokeObjectURL(url);
  } catch (err) {
    alert('Error al exportar: ' + err.message);
  } finally {
    btn.disabled = false;
    btn.textContent = 'Exportar Informe Word (.docx)';
  }
}

// ─── Reset ────────────────────────────────────────────────────────────────────

function resetApp() {
  if (!confirm('Limpiar todos los archivos y resultados?')) return;
  GROUPS.forEach(g => {
    groupFiles[g] = [];
    renderFileList(g);
    clearGroupStatus(g);
  });
  analysisResults = [];
  fichaResult = null;
  consolidatedResult = null;
  projectType = null;
  document.querySelectorAll('.tipo-btn').forEach(btn => btn.classList.remove('selected'));
  document.querySelector('.header-sub').textContent = 'Áreas Verdes y Plazas — Región Ica, Perú';
  document.querySelector('.header-norm').textContent = 'RNE CE.030 · A.120 · A.130 · IS.010 · EM.010 · NTP 900.058';
  document.getElementById('sec-ficha').classList.add('hidden');
  document.getElementById('sec-results').classList.add('hidden');
  document.getElementById('proyecto').value = '';
  document.getElementById('ubicacion').value = '';
  setGlobalStatus('', false);
  updateTipoRequired();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

// ─── Status helpers ───────────────────────────────────────────────────────────

function setGroupStatus(grupo, state, count = 0, msg = '', hasOcr = false, hasVision = false) {
  const el = document.getElementById(`status-${grupo}`);
  const ocrTag = hasOcr ? ' <span class="status-ocr-tag">OCR</span>' : '';
  const visionTag = hasVision ? ' <span class="status-vision-tag">VISION</span>' : '';
  const tags = ocrTag + visionTag;
  const errTxt = msg ? esc(msg.substring(0, 80)) : 'Error al analizar';
  const msgs = {
    analyzing:    `<span class="status-pill analyzing"><span class="spinner"></span> Extrayendo texto...</span>`,
    'done-ok':    `<span class="status-pill done-ok">&#10003; ${count} hallazgo${count !== 1 ? 's' : ''}${tags}</span>`,
    'done-warn':  `<span class="status-pill done-warn">&#9888; ${count} hallazgo${count !== 1 ? 's' : ''}${tags}</span>`,
    'extract-ok': `<span class="status-pill done-ok">&#10003; Ficha extraída${tags}</span>`,
    skipped:      `<span class="status-pill skipped">Sin documentos</span>`,
    error:        `<span class="status-pill error" title="${errTxt}">&#9888; ${errTxt}</span>`,
  };
  el.innerHTML = msgs[state] || '';
}

function clearGroupStatus(grupo) {
  document.getElementById(`status-${grupo}`).innerHTML = '';
}

function setGlobalStatus(msg, active) {
  const el = document.getElementById('global-status');
  el.classList.remove('hidden');
  el.textContent = msg;
  if (!msg) el.classList.add('hidden');
}

// ─── Util ─────────────────────────────────────────────────────────────────────

// ─── Revisor Bases — Tipo de Proyecto ────────────────────────────────────────



function selectTipoBase(tipo) {
  basesProjectType = tipo;
  document.querySelectorAll('.tipo-btn-b').forEach(btn => {
    btn.classList.toggle('selected', btn.dataset.tipo === tipo);
  });
  const cfg = BASES_TIPO_CONFIG[tipo];
  if (cfg) {
    const lbl = document.getElementById('bases-tipo-label');
    const nrm = document.getElementById('bases-tipo-normas');
    if (lbl) lbl.textContent = cfg.label;
    if (nrm) nrm.textContent = cfg.normas;
  }
  updateBasesTipoRequired();
}

// ─── Revisor Bases — State ────────────────────────────────────────────────────





BASES_GROUPS.forEach(g => { basesFiles[g] = []; });

// ─── Revisor Bases — Boot (integrated into main DOMContentLoaded above) ──────

// ─── Revisor Bases — File handling ────────────────────────────────────────────

function basesFileSupported(file, grupo) {
  if (grupo === 'ET_PLANOS') return /\.(pdf|jpe?g|png)$/i.test(file.name);
  return /\.(pdf|docx?|xlsx?)$/i.test(file.name);
}

function basesAccept(grupo) {
  return grupo === 'ET_PLANOS' ? '.pdf,.jpg,.jpeg,.png' : '.pdf,.docx,.doc,.xlsx,.xls';
}

function setupBasesDropZone(grupo) {
  const zone = document.getElementById(`zone-b-${grupo}`);
  if (!zone) return;

  zone.addEventListener('dragover', e => { e.preventDefault(); zone.classList.add('drag-over'); });
  zone.addEventListener('dragleave', e => { if (!zone.contains(e.relatedTarget)) zone.classList.remove('drag-over'); });
  zone.addEventListener('drop', e => {
    e.preventDefault(); zone.classList.remove('drag-over');
    const files = Array.from(e.dataTransfer.files).filter(f => basesFileSupported(f, grupo));
    if (files.length) addBasesFiles(grupo, files);
  });
  zone.addEventListener('click', () => {
    if (isAnalyzingBases) return;
    const input = document.createElement('input');
    input.type = 'file'; input.multiple = true;
    input.accept = basesAccept(grupo);
    input.onchange = () => {
      const files = Array.from(input.files).filter(f => basesFileSupported(f, grupo));
      if (files.length) addBasesFiles(grupo, files);
    };
    input.click();
  });
}

function addBasesFiles(grupo, newFiles) {
  const oversized = newFiles.filter(f => f.size > MAX_FILE_BYTES);
  if (oversized.length > 0) {
    alert(
      `Los siguientes archivos superan el límite de 100MB y no se pueden cargar:\n` +
      oversized.map(f => `• ${f.name} (${(f.size / 1024 / 1024).toFixed(1)}MB)`).join('\n') +
      `\n\nIntente comprimir el PDF antes de cargarlo.`
    );
    newFiles = newFiles.filter(f => f.size <= MAX_FILE_BYTES);
  }
  const large = newFiles.filter(f => f.size > WARN_FILE_BYTES);
  if (large.length > 0) {
    console.info(`[bases] Archivo(s) grande(s) — el servidor procesará las primeras 15 páginas:`, large.map(f => f.name));
  }
  const existing = new Set(basesFiles[grupo].map(f => f.name + f.size));
  newFiles.forEach(f => { if (!existing.has(f.name + f.size)) basesFiles[grupo].push(f); });
  renderBasesFileList(grupo);
  updateEtBasesActivation();
}

function removeBasesFile(grupo, idx) {
  basesFiles[grupo].splice(idx, 1);
  renderBasesFileList(grupo);
  updateEtBasesActivation();
}

function updateEtBasesActivation() {
  const hasEt    = ET_GRUPOS_LIST.some(g => basesFiles[g] && basesFiles[g].length > 0);
  const hasBases = BASES_PROC_LIST.some(g => basesFiles[g] && basesFiles[g].length > 0);
  const card     = document.getElementById('card-ET_BASES');
  const hint     = document.getElementById('et-bases-hint');
  if (!card) return;
  if (hasEt && hasBases) {
    card.classList.remove('et-bases-inactive');
    card.classList.add('et-bases-active');
    if (hint) hint.textContent = 'Activado automáticamente — El análisis de consistencia se ejecutará al revisar las bases';
  } else {
    card.classList.remove('et-bases-active');
    card.classList.add('et-bases-inactive');
    const missing = [];
    if (!hasEt)    missing.push('ET Referencial');
    if (!hasBases) missing.push('Bases del Proceso / Complementarios');
    if (hint) hint.textContent = `Carga documentos en: ${missing.join(' y ')} para activar el análisis de consistencia`;
  }
}

function renderBasesFileList(grupo, ocrSet, visionSet) {
  const list  = document.getElementById(`files-b-${grupo}`);
  const badge = document.getElementById(`badge-b-${grupo}`);
  const files = basesFiles[grupo];
  badge.textContent = `${files.length} ${files.length === 1 ? 'archivo' : 'archivos'}`;
  list.innerHTML = '';
  files.forEach((f, i) => {
    const ext = f.name.split('.').pop().toLowerCase();
    const isOcr = ocrSet && ocrSet.has(f.name);
    const isVision = visionSet && visionSet.has(f.name);
    const li = document.createElement('li');
    li.className = 'file-item';
    li.innerHTML = `
      <span class="file-ext ${ext}">${ext.toUpperCase()}</span>
      <span class="file-name" title="${esc(f.name)}">${esc(f.name)}</span>
      ${isOcr ? '<span class="file-ocr-badge" title="Texto extraído por OCR">OCR</span>' : ''}
      ${isVision ? '<span class="file-vision-badge" title="Procesado con Claude Vision (OCR deficiente)">VISION</span>' : ''}
      <button class="file-remove" title="Quitar" onclick="removeBasesFile('${grupo}', ${i})">&#x2715;</button>
    `;
    list.appendChild(li);
  });
}

// ─── Revisor Bases — Analysis ─────────────────────────────────────────────────

async function startBasesAnalysis() {
  const proceso  = document.getElementById('proceso-bases').value.trim();
  const entidad  = document.getElementById('entidad-bases').value.trim();
  const valor    = document.getElementById('valor-bases').value.trim();

  if (!basesProjectType) {
    updateBasesTipoRequired();
    document.getElementById('sec-tipo-bases').scrollIntoView({ behavior: 'smooth' });
    return;
  }
  if (!proceso) { alert('Ingresa el nombre o número del proceso antes de analizar.'); return; }
  const hasFiles = BASES_GROUPS.some(g => basesFiles[g].length > 0);
  if (!hasFiles) { alert('Carga al menos un documento en cualquier grupo para iniciar el análisis.'); return; }

  // Corrección 3 — coherencia tipo obra vs contenido
  setBasesStatus('Detectando tipo de obra real del expediente...', true);
  const sample = [];
  for (const g of ET_GRUPOS_LIST.concat(BASES_PROC_LIST)) {
    if (basesFiles[g] && basesFiles[g].length > 0) sample.push(...basesFiles[g].slice(0, 1));
    if (sample.length >= 2) break;
  }
  const ok = await checkTipoCoherence(basesProjectType, sample, () => document.getElementById('sec-tipo-bases').scrollIntoView({ behavior: 'smooth' }));
  if (!ok) { setBasesStatus('', false); return; }

  isAnalyzingBases = true;
  basesResults = [];
  consolidadoBases = null;

  document.getElementById('btn-analyze-bases').disabled = true;
  document.getElementById('sec-results-bases').classList.add('hidden');
  setBasesStatus('Iniciando análisis...', true);

 async function analyzeBasesGroup(g) {
    if (basesFiles[g].length === 0) { setBasesGroupStatus(g, 'skipped'); return; }
    setBasesGroupStatus(g, 'analyzing');
    setBasesStatus(`Analizando: ${BASES_GROUP_LABELS[g]}...`, true);
    
    try {
      const fd = new FormData();
      fd.append('grupo', g);
      fd.append('proceso', proceso);
      fd.append('entidad', entidad);
      fd.append('valor', valor);
      fd.append('tipoObra', basesProjectType || '');
      basesFiles[g].forEach(f => fd.append('files', f));
      
      const ctrl = new AbortController();
      const timer = setTimeout(() => ctrl.abort(), 300000); // 5 min timeout
      
      let resp;
      
      // --- NUEVA LÓGICA DE REINTENTO (RETRY + BACKOFF) PARA BASES ---
      try {
        let retries = 3;
        let delay = 2000; // 2 segundos iniciales
        
        for (let i = 0; i < retries; i++) {
          resp = await fetch('/api/analyze-bases', { method: 'POST', body: fd, signal: ctrl.signal });
          
          if (resp.status === 429 || resp.status >= 500) {
            setBasesStatus(`Saturación en API (HTTP ${resp.status}). Reintentando en ${delay/1000}s... (Intento ${i+1}/${retries})`, true);
            await new Promise(r => setTimeout(r, delay));
            delay *= 2; // Incremento exponencial
          } else {
            break; // Si es 200 OK o error definitivo, salimos del bucle
          }
        }
      } finally {
        clearTimeout(timer);
      }
      // --- FIN LÓGICA DE REINTENTO ---

      const data = await resp.json().catch(() => ({ error: `Respuesta inválida del servidor (HTTP ${resp.status})`, hallazgos: [], resumen: '' }));
      if (!resp.ok) throw new Error(data.error || `HTTP ${resp.status}`);
      
      basesResults.push(data);
      const ocrSet = new Set(data.ocrFiles || []);
      const visionSet = new Set(data.visionFiles || []);
      
      if (ocrSet.size > 0 || visionSet.size > 0) renderBasesFileList(g, ocrSet, visionSet);
      if (visionSet.size > 0) {
        setBasesStatus(`📷 PDF con OCR deficiente detectado — procesando con visión artificial (${[...visionSet].join(', ')})`, true);
      }
      
      const n = (data.hallazgos || []).length;
      const hasAlta = (data.hallazgos || []).some(h => h.criticidad === 'ALTA');
      setBasesGroupStatus(g, hasAlta ? 'done-warn' : 'done-ok', n, '', ocrSet.size > 0, visionSet.size > 0);
      
    } catch (err) {
      setBasesGroupStatus(g, 'error', 0, err.message);
      console.error(`[bases:${g}]`, err);
    }
  }
  // ── FASE 1: Bases del Proceso ──────────────────────────────────────────────
  setBasesStatus('Fase 1/3 — Analizando Bases del Proceso...', true);
  for (const g of BASES_PROC_LIST) {
    await analyzeBasesGroup(g);
  }

  // ── FASE 2: Expediente Técnico Referencial ─────────────────────────────────
  setBasesStatus('Fase 2/3 — Analizando Expediente Técnico Referencial...', true);
  for (const g of ET_GRUPOS_LIST) {
    await analyzeBasesGroup(g);
  }

  // ── FASE 3: Cruce ET vs Bases (Prompt 4) ───────────────────────────────────
  const etResults    = basesResults.filter(r => ET_GRUPOS_LIST.includes(r.grupo));
  const basesOnlyRes = basesResults.filter(r => BASES_PROC_LIST.includes(r.grupo));
  if (etResults.length > 0 && basesOnlyRes.length > 0) {
    setBasesGroupStatus('ET_BASES', 'analyzing');
    setBasesStatus('Fase 3/3 — Cruzando ET vs Bases — Dictamen de Consistencia...', true);
    try {
      const resp = await fetch('/api/analyze-et-vs-bases', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ proceso, entidad, valor, tipoObra: basesProjectType || '', etResultados: etResults, basesResultados: basesOnlyRes }),
      });
      const data = await resp.json().catch(() => ({ error: `Respuesta inválida del servidor (HTTP ${resp.status})`, hallazgos: [] }));
      if (!resp.ok) throw new Error(data.error || `HTTP ${resp.status}`);
      basesResults.push(data);
      const n = (data.hallazgos || []).length;
      const hasAlta = (data.hallazgos || []).some(h => h.criticidad === 'ALTA');
      setBasesGroupStatus('ET_BASES', hasAlta ? 'done-warn' : 'done-ok', n);
    } catch (err) {
      setBasesGroupStatus('ET_BASES', 'error');
      console.error('[et-vs-bases]', err);
    }
  } else {
    setBasesGroupStatus('ET_BASES', 'skipped');
  }

  if (basesResults.length > 0) {
    setBasesStatus('Consolidando observaciones y emitiendo dictamen...', true);
    try {
      const resp = await fetch('/api/consolidate-bases', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ proceso, entidad, valor, tipoObra: basesProjectType || '', resultados: basesResults }),
      });
      const data = await resp.json().catch(() => ({ error: `Respuesta inválida del servidor (HTTP ${resp.status})` }));
      if (!resp.ok) throw new Error(data.error || `HTTP ${resp.status}`);
      consolidadoBases = data;
    } catch (err) {
      console.error('[consolidate-bases]', err);
    }
  }

  isAnalyzingBases = false;
  document.getElementById('btn-analyze-bases').disabled = false;
  setBasesStatus('Análisis completado.', false);
  renderBasesResults(proceso, entidad, valor);
}

// ─── Exportar Solo Bases Word ─────────────────────────────────────────────────

async function exportSoloBasesWord() {
  if (!soloBasesResult) {
    alert('Ejecuta primero el análisis "Analizar solo Bases" para generar el informe.');
    return;
  }

  const proceso = document.getElementById('proceso-bases').value.trim() || 'Proceso';
  const entidad = document.getElementById('entidad-bases').value.trim();
  const valor   = document.getElementById('valor-bases').value.trim();
  const btn     = document.getElementById('btn-export-solo-bases');

  btn.disabled = true;
  btn.textContent = 'Generando Word...';

  try {
    const resp = await fetch('/api/export-solo-bases', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        proceso, entidad, valor,
        tipoObra: basesProjectType || '',
        hallazgos: soloBasesResult.hallazgos || [],
        resumen: soloBasesResult.resumen || '',
      }),
    });
    if (!resp.ok) { const e = await resp.json(); throw new Error(e.error || `HTTP ${resp.status}`); }
    const blob = await resp.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Bases_${proceso.replace(/[^\w\s-]/g, '').replace(/\s+/g, '_').substring(0, 50)}.docx`;
    a.click();
    URL.revokeObjectURL(url);
  } catch (err) {
    alert('Error al exportar: ' + err.message);
  } finally {
    btn.disabled = false;
    btn.textContent = '⬇ Descargar Informe Word (.docx)';
  }
}

// ─── Analizar solo Bases (PROMPT 2 directo) ──────────────────────────────────

async function analyzeSoloBases() {
  if (!basesProjectType) {
    updateBasesTipoRequired();
    document.getElementById('sec-tipo-bases').scrollIntoView({ behavior: 'smooth' });
    return;
  }
  const files = basesFiles['COMPL_BASES'] || [];
  if (files.length === 0) {
    alert('Carga al menos un archivo en el grupo "Bases del Proceso y Complementarios" antes de usar esta función.');
    return;
  }

  const proceso = document.getElementById('proceso-bases').value.trim();
  const entidad = document.getElementById('entidad-bases').value.trim();
  const valor   = document.getElementById('valor-bases').value.trim();

  const btn      = document.getElementById('btn-solo-bases');
  const statusEl = document.getElementById('solo-bases-status');
  const resultEl = document.getElementById('sec-solo-bases-result');

  btn.disabled = true;
  statusEl.textContent = 'Analizando bases con PROMPT 2 OSCE...';
  statusEl.classList.remove('hidden');
  resultEl.classList.add('hidden');

  try {
    const fd = new FormData();
    fd.append('proceso', proceso);
    fd.append('entidad', entidad);
    fd.append('valor', valor);
    fd.append('tipoObra', basesProjectType || '');
    files.forEach(f => fd.append('files', f));

    const ctrl2 = new AbortController();
    const timer2 = setTimeout(() => ctrl2.abort(), 300000);
    let resp;
    try {
      resp = await fetch('/api/analyze-bases-direct', { method: 'POST', body: fd, signal: ctrl2.signal });
    } finally {
      clearTimeout(timer2);
    }
    const data = await resp.json().catch(() => ({ error: `Respuesta inválida del servidor (HTTP ${resp.status})`, hallazgos: [], resumen: '' }));
    if (!resp.ok) throw new Error(data.error || `HTTP ${resp.status}`);

    soloBasesResult = data;
    const hallazgos = data.hallazgos || [];
    const n = hallazgos.length;
    statusEl.textContent = `Análisis completado — ${n} observación${n !== 1 ? 'es' : ''} encontrada${n !== 1 ? 's' : ''}`;

    document.getElementById('solo-bases-resumen').textContent = data.resumen || '';
    document.getElementById('solo-bases-hallazgos').innerHTML = buildBasesFindingsTable(hallazgos)
      || '<div style="color:#6b7280;font-style:italic;padding:8px 0;">No se encontraron observaciones en los documentos analizados.</div>';

    resultEl.classList.remove('hidden');
    resultEl.scrollIntoView({ behavior: 'smooth' });
  } catch (err) {
    statusEl.textContent = `Error: ${err.message}`;
    console.error('[solo-bases]', err);
  } finally {
    btn.disabled = false;
  }
}

// ─── Revisor Bases — Render ───────────────────────────────────────────────────

function renderBasesResults(proceso, entidad, valor) {
  document.getElementById('sec-results-bases').classList.remove('hidden');

  // Resumen ejecutivo
  renderBasesResumen(proceso, entidad, valor);

  // Dictamen
  if (consolidadoBases) {
    const box    = document.getElementById('verdict-box-bases');
    const text   = document.getElementById('verdict-text-bases');
    const justif = document.getElementById('verdict-justif-bases');
    box.className = 'verdict-box';
    const d = consolidadoBases.dictamen || 'PROCEDE CON OBSERVACIONES';
    if (d === 'BASES CONFORMES') box.classList.add('conforme');
    else if (d === 'NO PROCEDE EL PROCESO') box.classList.add('no-procede');
    else box.classList.add('requiere');
    text.textContent   = d;
    justif.textContent = consolidadoBases.justificacion_dictamen || '';
  }

  // Stats
  const statsBar = document.getElementById('stats-bar-bases');
  const st = consolidadoBases?.estadisticas;
  if (st) {
    statsBar.innerHTML = `
      <div class="stat-chip total"><div><div class="stat-num">${st.total_hallazgos}</div><div class="stat-lbl">TOTAL</div></div></div>
      <div class="stat-chip alta"><div><div class="stat-num">${st.alta}</div><div class="stat-lbl">ALTA</div></div></div>
      <div class="stat-chip media"><div><div class="stat-num">${st.media}</div><div class="stat-lbl">MEDIA</div></div></div>
      <div class="stat-chip baja"><div><div class="stat-num">${st.baja}</div><div class="stat-lbl">BAJA</div></div></div>
    `;
  }

  // Hallazgos por grupo
  const container = document.getElementById('group-results-bases');
  container.innerHTML = '';
  basesResults.forEach(r => container.appendChild(buildBasesGroupResult(r)));

  document.getElementById('sec-results-bases').scrollIntoView({ behavior: 'smooth' });
}

function renderBasesResumen(proceso, entidad, valor) {
  const container = document.getElementById('resumen-content-bases');
  if (!container) return;
  const fecha = new Date().toLocaleDateString('es-PE', { year: 'numeric', month: 'long', day: 'numeric' });
  let totalDocs = 0, cntAlta = 0, cntMedia = 0, cntBaja = 0;

  // Corrección 2 — consolidar por grupo: una sola fila por grupo aunque haya múltiples archivos/resultados
  const grouped = new Map();
  basesResults.forEach(r => {
    const key = r.grupo;
    if (!grouped.has(key)) {
      grouped.set(key, { label: BASES_GROUP_LABELS[r.grupo] || r.grupo, docs: 0, alta: 0, media: 0, baja: 0, total: 0 });
    }
    const acc = grouped.get(key);
    acc.docs += (r.archivos || 0);
    const hallazgos = r.hallazgos || [];
    hallazgos.forEach(h => {
      if (h.criticidad === 'ALTA')       { acc.alta++; cntAlta++; }
      else if (h.criticidad === 'MEDIA') { acc.media++; cntMedia++; }
      else                               { acc.baja++; cntBaja++; }
    });
    acc.total += hallazgos.length;
    totalDocs += (r.archivos || 0);
  });
  const groupRows = Array.from(grouped.values());

  const cntTot = cntAlta + cntMedia + cntBaja;

  const metaHTML = `
    <div class="re-meta">
      <div class="re-meta-row"><span class="re-meta-lbl">Proceso</span><span class="re-meta-val">${esc(proceso)}</span></div>
      <div class="re-meta-row"><span class="re-meta-lbl">Entidad</span><span class="re-meta-val">${esc(entidad || '—')}</span></div>
      <div class="re-meta-row"><span class="re-meta-lbl">Valor Referencial</span><span class="re-meta-val">${esc(valor || '—')}</span></div>
      <div class="re-meta-row"><span class="re-meta-lbl">Fecha de análisis</span><span class="re-meta-val">${esc(fecha)}</span></div>
      <div class="re-meta-row"><span class="re-meta-lbl">Documentos analizados</span><span class="re-meta-val">${totalDocs}</span></div>
    </div>`;

  const chipsHTML = `
    <div class="re-subtitle">Observaciones por Criticidad</div>
    <div class="re-tipo-grid">
      <div class="re-chip total"><span class="re-chip-n">${cntTot}</span><span class="re-chip-lbl">TOTAL</span></div>
      <div class="re-chip error"><span class="re-chip-n">${cntAlta}</span><span class="re-chip-lbl">ALTA</span></div>
      <div class="re-chip warn"><span class="re-chip-n">${cntMedia}</span><span class="re-chip-lbl">MEDIA</span></div>
      <div class="re-chip obs"><span class="re-chip-n">${cntBaja}</span><span class="re-chip-lbl">BAJA</span></div>
    </div>`;

  const tableRows = groupRows.map(r => `
    <tr>
      <td>${esc(r.label)}</td>
      <td class="re-td-c">${r.docs}</td>
      <td class="re-td-c" style="color:${r.alta > 0 ? '#dc2626' : '#6b7280'};font-weight:${r.alta > 0 ? '700' : '400'}">${r.alta}</td>
      <td class="re-td-c" style="color:${r.media > 0 ? '#d97706' : '#6b7280'};font-weight:${r.media > 0 ? '700' : '400'}">${r.media}</td>
      <td class="re-td-c" style="color:${r.baja > 0 ? '#2563eb' : '#6b7280'}">${r.baja}</td>
      <td class="re-td-c" style="font-weight:700">${r.total}</td>
    </tr>`).join('');

  const groupTableHTML = `
    <div class="re-subtitle">Observaciones por Grupo</div>
    <div style="overflow-x:auto;">
      <table class="findings-table">
        <thead><tr>
          <th>Grupo</th><th class="re-td-c">Docs</th>
          <th class="re-td-c">ALTA</th><th class="re-td-c">MEDIA</th>
          <th class="re-td-c">BAJA</th><th class="re-td-c">Total</th>
        </tr></thead>
        <tbody>${tableRows}</tbody>
      </table>
    </div>`;

  const concl = consolidadoBases?.resumen_ejecutivo || '';
  const conclusionHTML = concl ? `
    <div class="re-subtitle">Conclusión General</div>
    <div class="re-conclusion">${esc(concl)}</div>` : '';

  container.innerHTML = metaHTML + chipsHTML + groupTableHTML + conclusionHTML;
}

function buildBasesDiagnostico(resultado) {
  const hallazgos = resultado.hallazgos || [];
  if (hallazgos.length > 0) return '';
  const ilegibles = resultado.archivosIlegibles || [];
  const analizado = resultado.analizadoConIA !== false;
  let html = '<div class="diagnostico-nota">';
  if (ilegibles.length > 0) {
    const errores = ilegibles.map(e => `<strong>${esc(e.archivo)}</strong>: ${esc(e.error)}`).join('<br>');
    html += `<div class="diag-error">Error técnico al procesar:<br>${errores}</div>`;
    html += '<div class="diag-detalle">El archivo no pudo ser leído (PDF protegido, corrupto o con estructura no estándar).</div>';
  } else if (analizado) {
    html += '<div class="diag-ok">Documento analizado — no se encontraron observaciones en la revisión automática.</div>';
  } else {
    html += '<div class="diag-warn">Sin contenido analizable: no se encontraron documentos legibles para este grupo.</div>';
  }
  html += '<div class="diag-recomendacion">Se recomienda verificación manual.</div>';
  html += '</div>';
  return html;
}

function buildBasesGroupResult(resultado) {
  const grupo = resultado.grupo;
  const label = BASES_GROUP_LABELS[grupo] || grupo;
  const hallazgos = resultado.hallazgos || [];
  const n = hallazgos.length;
  const hasAlta = hallazgos.some(h => h.criticidad === 'ALTA');
  const hasMedia = hallazgos.some(h => h.criticidad === 'MEDIA');

  let countClass = 'count-zero';
  if (n > 0) countClass = hasAlta ? 'count-err' : hasMedia ? 'count-warn' : 'count-ok';

  const id = `bgr-${grupo}`;
  const wrap = document.createElement('div');
  wrap.className = 'group-result';
  wrap.innerHTML = `
    <div class="group-result-header" onclick="toggleGroup('${id}')">
      <div class="group-result-icon">${grupo.substring(0, 2)}</div>
      <div class="group-result-name">${esc(label)}</div>
      <span class="group-result-count ${countClass}">${n} observación${n !== 1 ? 'es' : ''}</span>
      <span class="chevron" id="chev-${id}">&#9660;</span>
    </div>
    <div class="group-result-body" id="${id}">
      <div class="group-summary-text">${esc(resultado.resumen || '')}</div>
      ${buildBasesFindingsTable(hallazgos)}
      ${buildBasesDiagnostico(resultado)}
    </div>
  `;
  return wrap;
}

function buildBasesFindingsTable(hallazgos) {
  if (!hallazgos.length) return '';

  const rows = hallazgos.map(h => {
    const critCls    = (h.criticidad || 'baja').toLowerCase();
    const textoSeace = h.texto_formulacion || h.texto_observacion || '';
    const norma      = h.norma_aplicable || h.articulo_vulnerado || '';
    const secRef     = [h.seccion, h.numeral, h.literal].filter(Boolean).join(' · ');
    return `
      <tr>
        <td style="white-space:nowrap;font-weight:700;color:#374151;">${esc(h.id || '')}</td>
        <td><span class="crit-badge ${critCls}">${esc(h.criticidad || '')}</span></td>
        <td><span class="tipo-badge obs">${esc(h.tipo || '')}</span></td>
        <td style="color:#6b7280;font-size:12px;">${esc(secRef)}</td>
        <td>${esc(h.descripcion || '')}</td>
        <td style="color:#2563eb;white-space:nowrap;font-size:12px;">${esc(norma)}</td>
        ${textoSeace ? `<td><div class="seace-box"><div class="seace-box-label">Texto SEACE</div>${esc(textoSeace)}</div></td>` : '<td style="color:#9ca3af;font-style:italic;font-size:12px;">—</td>'}
      </tr>
    `;
  }).join('');

  return `
    <div style="overflow-x:auto;">
      <table class="findings-table">
        <colgroup>
          <col style="width:5%"><col style="width:7%"><col style="width:14%">
          <col style="width:12%"><col style="width:23%"><col style="width:14%"><col style="width:25%">
        </colgroup>
        <thead><tr>
          <th>ID</th><th>Crit.</th><th>Tipo</th><th>Sección / Numeral</th>
          <th>Descripción</th><th>Norma</th><th>Texto Formulación SEACE</th>
        </tr></thead>
        <tbody>${rows}</tbody>
      </table>
    </div>
  `;
}

// ─── Revisor Bases — Export ───────────────────────────────────────────────────

async function exportBasesWord() {
  const proceso = document.getElementById('proceso-bases').value.trim() || 'Proceso';
  const entidad = document.getElementById('entidad-bases').value.trim();
  const valor   = document.getElementById('valor-bases').value.trim();
  const btn = document.getElementById('btn-export-bases');

  btn.disabled = true;
  btn.textContent = 'Generando Word...';

  try {
    const resp = await fetch('/api/export-bases', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ proceso, entidad, valor, tipoObra: basesProjectType || '', resultados: basesResults, consolidado: consolidadoBases || {} }),
    });
    if (!resp.ok) { const e = await resp.json(); throw new Error(e.error || `HTTP ${resp.status}`); }
    const blob = await resp.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Informe_Bases_${proceso.replace(/[^\w\s-]/g, '').replace(/\s+/g, '_').substring(0, 50)}.docx`;
    a.click();
    URL.revokeObjectURL(url);
  } catch (err) {
    alert('Error al exportar: ' + err.message);
  } finally {
    btn.disabled = false;
    btn.textContent = 'Exportar Informe Word (.docx)';
  }
}

// ─── Revisor Bases — Reset ────────────────────────────────────────────────────

function resetBases() {
  if (!confirm('Limpiar todos los archivos y resultados de Bases?')) return;
  BASES_GROUPS.forEach(g => {
    basesFiles[g] = [];
    renderBasesFileList(g);
    const st = document.getElementById(`status-b-${g}`);
    if (st) st.innerHTML = '';
  });
  basesResults = [];
  consolidadoBases = null;
  basesProjectType = null;
  document.querySelectorAll('.tipo-btn-b').forEach(b => b.classList.remove('selected'));
  const lbl = document.getElementById('bases-tipo-label');
  const nrm = document.getElementById('bases-tipo-normas');
  if (lbl) lbl.textContent = 'Selecciona el tipo de obra';
  if (nrm) nrm.textContent = '';
  document.getElementById('sec-results-bases').classList.add('hidden');
  document.getElementById('proceso-bases').value = '';
  document.getElementById('entidad-bases').value = '';
  document.getElementById('valor-bases').value = '';
  setBasesStatus('', false);
  updateBasesTipoRequired();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

// ─── Revisor Bases — Status helpers ──────────────────────────────────────────

function setBasesGroupStatus(grupo, state, count = 0, msg = '', hasOcr = false, hasVision = false) {
  const el = document.getElementById(`status-b-${grupo}`);
  if (!el) return;
  const ocrTag = hasOcr ? ' <span class="status-ocr-tag">OCR</span>' : '';
  const visionTag = hasVision ? ' <span class="status-vision-tag">VISION</span>' : '';
  const tags = ocrTag + visionTag;
  const errTxt = msg ? esc(msg.substring(0, 80)) : 'Error al analizar';
  const msgs = {
    analyzing:    `<span class="status-pill analyzing"><span class="spinner"></span> Extrayendo texto...</span>`,
    'done-ok':    `<span class="status-pill done-ok">&#10003; ${count} observación${count !== 1 ? 'es' : ''}${tags}</span>`,
    'done-warn':  `<span class="status-pill done-warn">&#9888; ${count} observación${count !== 1 ? 'es' : ''}${tags}</span>`,
    skipped:      `<span class="status-pill skipped">Sin documentos</span>`,
    error:        `<span class="status-pill error" title="${errTxt}">&#9888; ${errTxt}</span>`,
  };
  el.innerHTML = msgs[state] || '';
}

function setBasesStatus(msg, active) {
  const el = document.getElementById('global-status-bases');
  el.classList.remove('hidden');
  el.textContent = msg;
  if (!msg) el.classList.add('hidden');
}
// ─── Compatibilidad de Obra — File Handling ───────────────────────────────────

function setupCompDropZone(grupo) {
  const zone = document.getElementById(`zone-c-${grupo}`);
  if (!zone) return;

  zone.addEventListener('dragover', e => {
    e.preventDefault();
    zone.classList.add('drag-over');
  });

  zone.addEventListener('dragleave', e => {
    if (!zone.contains(e.relatedTarget)) zone.classList.remove('drag-over');
  });

  zone.addEventListener('drop', e => {
    e.preventDefault();
    zone.classList.remove('drag-over');
    const files = Array.from(e.dataTransfer.files).filter(f => isSupported(f, grupo));
    if (files.length) addCompFiles(grupo, files);
  });

  zone.addEventListener('click', () => {
    if (isAnalyzingComp) return;
    const input = document.createElement('input');
    input.type = 'file';
    input.multiple = true;
    input.accept = grupo === 'PLANOS'
      ? '.pdf,.jpg,.jpeg,.png'
      : '.pdf,.docx,.doc,.xlsx,.xls';
    input.onchange = () => {
      const files = Array.from(input.files).filter(f => isSupported(f, grupo));
      if (files.length) addCompFiles(grupo, files);
    };
    input.click();
  });
}

function addCompFiles(grupo, newFiles) {
  const oversized = newFiles.filter(f => f.size > MAX_FILE_BYTES);
  if (oversized.length > 0) {
    alert(
      `Los siguientes archivos superan el límite de 100MB:\n` +
      oversized.map(f => `• ${f.name} (${(f.size / 1024 / 1024).toFixed(1)}MB)`).join('\n') +
      `\n\nIntente comprimir el PDF antes de cargarlo.`
    );
    newFiles = newFiles.filter(f => f.size <= MAX_FILE_BYTES);
  }
  const existing = new Set(compatibilidadFiles[grupo].map(f => f.name + f.size));
  newFiles.forEach(f => {
    if (!existing.has(f.name + f.size)) compatibilidadFiles[grupo].push(f);
  });
  renderCompFileList(grupo);
}

function removeCompFile(grupo, idx) {
  compatibilidadFiles[grupo].splice(idx, 1);
  renderCompFileList(grupo);
}

function renderCompFileList(grupo) {
  const list = document.getElementById(`files-c-${grupo}`);
  const badge = document.getElementById(`badge-c-${grupo}`);
  const files = compatibilidadFiles[grupo];

  badge.textContent = `${files.length} ${files.length === 1 ? 'archivo' : 'archivos'}`;
  list.innerHTML = '';

  files.forEach((f, i) => {
    const ext = f.name.split('.').pop().toLowerCase();
    const li = document.createElement('li');
    li.className = 'file-item';
    li.innerHTML = `
      <span class="file-ext ${ext}">${ext.toUpperCase()}</span>
      <span class="file-name" title="${esc(f.name)}">${esc(f.name)}</span>
      <button class="file-remove" title="Quitar" onclick="removeCompFile('${grupo}', ${i})">&#x2715;</button>
    `;
    list.appendChild(li);
  });
}

function selectTipoComp(tipo) {
  compatibilidadProjectType = tipo;
  document.querySelectorAll('.tipo-btn-c').forEach(b => {
    b.classList.toggle('selected', b.dataset.tipo === tipo);
  });
  updateCompTipoRequired();
}

// ─── Compatibilidad de Obra — Análisis ───────────────────────────────────────

async function startCompAnalysis() {
  const proyecto = document.getElementById('proyecto-comp').value.trim();
  const ubicacion = document.getElementById('ubicacion-comp').value.trim();

  if (!compatibilidadProjectType) {
    updateCompTipoRequired();
    document.getElementById('sec-tipo-comp').scrollIntoView({ behavior: 'smooth' });
    return;
  }
  if (!proyecto) { alert('Ingresa el nombre del proyecto antes de analizar.'); return; }

  const hasFiles = COMP_GROUPS.some(g => compatibilidadFiles[g] && compatibilidadFiles[g].length > 0);
  if (!hasFiles) { alert('Carga al menos un documento para iniciar el análisis.'); return; }

  isAnalyzingComp = true;
  compatibilidadResults = [];
  updateCompTipoRequired();

  document.getElementById('sec-results-comp').classList.add('hidden');
  setCompStatus('Iniciando análisis multimodal de compatibilidad...', true);

  try {
    for (const grupo of COMP_GROUPS) {
      if (!compatibilidadFiles[grupo] || compatibilidadFiles[grupo].length === 0) {
        setCompGroupStatus(grupo, 'skipped');
        continue;
      }

      setCompGroupStatus(grupo, 'analyzing');
      setCompStatus(`Analizando ${GROUP_LABELS[grupo] || grupo}...`, true);

      const fd = new FormData();
      fd.append('grupo', grupo);
      fd.append('proyecto', proyecto);
      fd.append('ubicacion', ubicacion);
      fd.append('tipo', compatibilidadProjectType);
      compatibilidadFiles[grupo].forEach(f => fd.append('files', f));

      const resp = await fetch('/api/compatibilidad-analyze', { method: 'POST', body: fd });
      if (!resp.ok) {
        const data = await resp.json().catch(() => ({ error: `HTTP ${resp.status}` }));
        throw new Error(data.error || `HTTP ${resp.status}`);
      }
      
      const res = await resp.json();
      res.grupo = grupo;
      compatibilidadResults.push(res);
      setCompGroupStatus(grupo, 'done-ok', res.hallazgos ? res.hallazgos.length : 0);
    }

    setCompStatus('Análisis de compatibilidad finalizado.', false);
    renderCompResults();
    document.getElementById('sec-results-comp').classList.remove('hidden');
    document.getElementById('sec-results-comp').scrollIntoView({ behavior: 'smooth' });

  } catch (err) {
    console.error('[compatibilidad]', err);
    alert('Fallo en el análisis: ' + err.message);
    setCompStatus('Error en el proceso: ' + err.message, false);
  } finally {
    isAnalyzingComp = false;
    updateCompTipoRequired();
  }
}

function setCompGroupStatus(grupo, state, count = 0) {
  const el = document.getElementById(`status-c-${grupo}`);
  if (!el) return;
  const msgs = {
    analyzing: `<span class="status-pill analyzing"><span class="spinner"></span> Analizando...</span>`,
    'done-ok': `<span class="status-pill done-ok">&#10003; ${count} hallazgo${count !== 1 ? 's' : ''}</span>`,
    skipped:   `<span class="status-pill skipped">Sin documentos</span>`,
    error:     `<span class="status-pill error">Error</span>`,
  };
  el.innerHTML = msgs[state] || '';
}

function setCompStatus(msg, active) {
  const el = document.getElementById('global-status-comp');
  if (!el) return;
  el.classList.remove('hidden');
  el.textContent = msg;
  if (!msg) el.classList.add('hidden');
}

function renderCompResults() {
  const container = document.getElementById('group-results-comp');
  const resumenBox = document.getElementById('resumen-content-comp');
  
  resumenBox.innerHTML = '';
  container.innerHTML = '';

  compatibilidadResults.forEach(res => {
    // Resumen por grupo
    if (res.resumen) {
      const p = document.createElement('p');
      p.style.marginBottom = '10px';
      p.innerHTML = `<strong>${GROUP_LABELS[res.grupo] || res.grupo}:</strong> ${esc(res.resumen)}`;
      resumenBox.appendChild(p);
    }
    
    // Hallazgos por grupo (Acordeón)
    container.appendChild(buildCompGroupResult(res));
  });

  if (resumenBox.innerHTML === '') resumenBox.innerHTML = '<p>No se generó resumen.</p>';
}

function buildCompGroupResult(resultado) {
  const grupo = resultado.grupo;
  const label = GROUP_LABELS[grupo] || grupo;
  const hallazgos = resultado.hallazgos || [];
  const n = hallazgos.length;

  let countClass = n > 0 ? 'count-warn' : 'count-zero';
  if (hallazgos.some(h => h.pilar === 'RIESGO')) countClass = 'count-err';

  const id = `cgr-${grupo}`;
  const wrap = document.createElement('div');
  wrap.className = 'group-result';
  wrap.innerHTML = `
    <div class="group-result-header" onclick="toggleGroup('${id}')">
      <div class="group-result-icon">${grupo.substring(0,2)}</div>
      <div class="group-result-name">${esc(label)}</div>
      <span class="group-result-count ${countClass}">${n} hallazgo${n !== 1 ? 's' : ''}</span>
      <span class="chevron" id="chev-${id}">&#9660;</span>
    </div>
    <div class="group-result-body" id="${id}">
      <div class="comp-findings-grid">
        ${hallazgos.map(h => buildCompFindingCard(h)).join('')}
        ${n === 0 ? '<p style="font-size:12px;color:#6b7280;font-style:italic;">Sin hallazgos identificados en este grupo.</p>' : ''}
      </div>
    </div>
  `;
  return wrap;
}

function buildCompFindingCard(h) {
  const pilar = (h.pilar || 'HALLAZGO').toUpperCase();
  const pilarCls = pilar.includes('INCONGRUENCIA') ? 'incongruencia' : pilar.includes('RIESGO') ? 'riesgo' : 'rfi';
  
  return `
    <div class="comp-card-finding">
      <div class="comp-card-header">
        <span class="pilar-badge pilar-${pilarCls}">${esc(pilar)}</span>
        <span style="font-size:11px; font-weight:700; color:#6b7280;">${esc(h.id || '')}</span>
      </div>
      <div class="comp-card-body">
        <div style="font-size:12px; font-weight:700; color:#1e3a8a; margin-bottom:8px;">${esc(h.tipo || '')}</div>
        <div class="comp-finding-desc">${esc(h.descripcion || '')}</div>
        
        <div class="comp-meta-grid">
          <div class="meta-item">
            <div class="meta-label">Impacto Estimado</div>
            <div class="meta-val">${esc(h.impacto_estimado || '—')}</div>
          </div>
          <div class="meta-item">
            <div class="meta-label">Sustento Normativo</div>
            <div class="meta-val">${esc(h.sustento_normativo || '—')}</div>
          </div>
        </div>

        ${h.consulta_sugerida ? `
        <div class="rfi-box">
          <div class="rfi-label">BORRADOR DE CONSULTA (RFI)</div>
          <div class="rfi-text">${esc(h.consulta_sugerida)}</div>
        </div>` : ''}
      </div>
    </div>
  `;
}

function resetComp() {
  if (!confirm('¿Deseas limpiar todos los documentos y resultados de compatibilidad?')) return;
  COMP_GROUPS.forEach(g => {
    compatibilidadFiles[g] = [];
    renderCompFileList(g);
    const st = document.getElementById(`status-c-${g}`);
    if (st) st.innerHTML = '';
  });
  compatibilidadResults = [];
  compatibilidadProjectType = null;
  document.querySelectorAll('.tipo-btn-c').forEach(b => b.classList.remove('selected'));
  document.getElementById('sec-results-comp').classList.add('hidden');
  document.getElementById('proyecto-comp').value = '';
  document.getElementById('ubicacion-comp').value = '';
  setCompStatus('', false);
  updateCompTipoRequired();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

function esc(str) {
  if (str === null || str === undefined) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}