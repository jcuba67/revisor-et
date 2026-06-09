// Carga .env siempre desde el directorio del script, independiente del cwd
const _path = require('path');
const _fs   = require('fs');
const _envPath = _path.join(__dirname, '.env');
if (_fs.existsSync(_envPath)) {
  _fs.readFileSync(_envPath, 'utf8').split('\n').forEach(line => {
    const m = line.match(/^([^#=]+)=(.*)$/);
    if (m) process.env[m[1].trim()] = m[2].trim();
  });
}
const express = require('express');
const cors = require('cors');
const multer = require('multer');
const { GoogleGenerativeAI } = require('@google/generative-ai');

const mammoth = require('mammoth');
const XLSX = require('xlsx');
const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, WidthType, BorderStyle, ShadingType,
} = require('docx');
const path = require('path');
const { analyzeWithAI } = require('./aiService');
// modficdado 7/06/25
// --- NUEVAS DEPENDENCIAS PARA LLAMAPARSE ---
const { LlamaParseReader } = require("llamaindex");
const fsPromises = require('fs').promises;
const os = require('os');

// --- NUEVA FUNCIÓN PARA PROCESAR PLANOS ---
async function parsePlanoConLlama(buffer, filename) {
  try {
    // LlamaParse funciona mejor leyendo desde un archivo físico temporal
    const tempFilePath = path.join(os.tmpdir(), `llama_${Date.now()}_${filename}`);
    await fsPromises.writeFile(tempFilePath, buffer);
    
    // Configuramos LlamaParse para que devuelva Markdown estructurado
    const reader = new LlamaParseReader({ resultType: "markdown", apiKey: process.env.LLAMAPARSE_API_KEY });
    const documents = await reader.loadData(tempFilePath);
    
    // Limpiamos el archivo temporal
    await fsPromises.unlink(tempFilePath).catch(e => console.error("Error borrando temp:", e));
    
    if (documents && documents.length > 0) {
       return documents.map(d => d.text).join('\n\n');
    }
    return null;
  } catch (error) {
    console.error("[LlamaParse] Error procesando plano:", error.message);
    return null;
  }
}

const app = express();
app.use(cors()); // Permitir peticiones desde el frontend (especialmente si es Vite/React en otro puerto)
app.use(express.json({ limit: '300mb' }));
app.use(express.urlencoded({ limit: '300mb', extended: true }));
app.use(express.static(path.join(__dirname, 'public')));

// --- CONFIGURACIÓN DE ALMACENAMIENTO (DISK STORAGE) ---
const storage = multer.diskStorage({
  destination: (req, file, cb) => {
    const uploadDir = path.join(__dirname, 'uploads');
    if (!fs.existsSync(uploadDir)) fs.mkdirSync(uploadDir);
    cb(null, uploadDir);
  },
  filename: (req, file, cb) => {
    cb(null, `${Date.now()}-${file.originalname}`);
  }
});

const MAX_FILE_MB = 300;
const upload = multer({
  storage: storage,
  limits: { fileSize: MAX_FILE_MB * 1024 * 1024 },
});

// Modificado: Uso oficial de la API de Gemini con saldo prepago

ai = new GoogleGenerativeAI(process.env.GEMINI_API_KEY);

// Si estas dos ya existen más abajo, coméntalas aquí arriba poniéndoles '//' al inicio:
const MODEL = 'gemini-2.5-pro'; 
const MAX_CHARS = 1000000;
// ─── Prompts por Tipo de Proyecto ────────────────────────────────────────────

const TIPO_CONFIG_SERVER = {
  areas_verdes: {
    label: 'Áreas Verdes y Plazas',
    subtitulo: 'ÁREAS VERDES, PARQUES Y PLAZAS',
    normas: 'RNE CE.030, A.120, A.130, IS.010, EM.010, NTP 900.058',
    system: `Eres un revisor experto de expedientes técnicos de obras públicas en el Perú, especializado en proyectos de áreas verdes, parques, plazas y plazuelas en la región Ica.

MARCO NORMATIVO APLICABLE:
• RNE CE.030 – Obras especiales y complementarias
• RNE A.120 – Accesibilidad universal en edificaciones y espacio urbano
• RNE A.130 – Requisitos de seguridad
• RNE IS.010 – Instalaciones sanitarias (aplica a sistemas de riego)
• RNE EM.010 – Instalaciones eléctricas interiores (alumbrado público en plazas)
• NTP 900.058 – Gestión ambiental de residuos sólidos
• Ley N° 29090 – Regulación de habilitaciones urbanas y edificaciones
• Directiva N° 007-2025-OECE-CD – Contenido del expediente técnico

CONTEXTO REGIONAL – ICA:
• Clima hiperárido con precipitaciones < 5 mm/año; alta evapotranspiración
• Los sistemas de riego deben ser eficientes: goteo o microaspersión preferidos
• Preferencia por especies xerofíticas o de bajo consumo hídrico adaptadas al litoral
• Suelos generalmente arenosos o franco-arenosos; alta permeabilidad
• Alta radiación UV; materiales exteriores deben resistir fotodegradación`,
  },
  vial: {
    label: 'Pavimentación y Vías',
    subtitulo: 'PAVIMENTACIÓN, VÍAS Y CARRETERAS',
    normas: 'DG-2018, EG-2013, CE.010, Manual Carreteras MTC',
    system: `Eres un revisor experto de expedientes técnicos de obras públicas en el Perú, especializado en proyectos de pavimentación, vías urbanas y carreteras en la región Ica.

MARCO NORMATIVO APLICABLE:
• DG-2018 – Manual de Diseño Geométrico de Carreteras (MTC)
• EG-2013 – Especificaciones Generales para Construcción de Carreteras y Puentes (MTC)
• CE.010 – Pavimentos Urbanos (RNE)
• Manual de Carreteras: Suelos, Geología, Geotecnia y Pavimentos (MTC)
• Manual de Dispositivos de Control del Tránsito Automotor para Calles y Carreteras
• DS N° 034-2008-MTC – Reglamento Nacional de Gestión de Infraestructura Vial
• RNE A.120 – Accesibilidad universal (en tramos urbanos con veredas)
• Directiva N° 007-2025-OECE-CD – Contenido del expediente técnico

CONSIDERACIONES TÉCNICAS:
• Verificar CBR de subrasante y diseño estructural del pavimento (AASHTO 93 o PCA)
• Drenaje longitudinal y transversal: cunetas, badenes, alcantarillas de alivio
• Señalización horizontal y vertical conforme al Manual de Dispositivos de Control
• Impacto en accesibilidad peatonal: rampas, veredas y radios de giro en zonas urbanas`,
  },
  saneamiento: {
    label: 'Saneamiento (Agua y Alcantarillado)',
    subtitulo: 'AGUA POTABLE Y ALCANTARILLADO',
    normas: 'OS.010, OS.050, OS.070, OS.090, DS 031-2010-SA',
    system: `Eres un revisor experto de expedientes técnicos de obras públicas en el Perú, especializado en proyectos de saneamiento (agua potable y alcantarillado) en la región Ica.

MARCO NORMATIVO APLICABLE:
• OS.010 – Captación y conducción de agua para consumo humano (RNE)
• OS.020 – Plantas de tratamiento de agua para consumo humano (RNE)
• OS.030 – Almacenamiento de agua para consumo humano (RNE)
• OS.050 – Redes de distribución de agua para consumo humano (RNE)
• OS.060 – Drenaje pluvial urbano (RNE)
• OS.070 – Redes de aguas residuales (RNE)
• OS.090 – Plantas de tratamiento de aguas residuales (RNE)
• IS.010 – Instalaciones sanitarias para edificaciones (RNE)
• DS N° 031-2010-SA – Reglamento de la Calidad del Agua para Consumo Humano
• Directiva N° 007-2025-OECE-CD – Contenido del expediente técnico

CONSIDERACIONES TÉCNICAS:
• Verificar caudales de diseño (dotaciones según OS.010, periodos de retorno para drenaje)
• Presiones de servicio: mínima 10 m.c.a. y máxima 50 m.c.a. según OS.050
• Clasificación de tuberías (PVC, HDPE, AC) y clases de presión según norma
• Análisis hidráulico: pérdidas de carga, velocidades mínimas y máximas en colectores
• Cloración y calidad del agua según DS 031-2010-SA; tratamiento de aguas residuales`,
  },
  edificaciones: {
    label: 'Edificaciones (Colegios, Postas, Locales)',
    subtitulo: 'EDIFICACIONES DE USO PÚBLICO',
    normas: 'RNE E.020, E.030, E.060, A.010, A.040, A.120',
    system: `Eres un revisor experto de expedientes técnicos de obras públicas en el Perú, especializado en proyectos de edificaciones de uso público (colegios, postas médicas, locales comunales) en la región Ica.

MARCO NORMATIVO APLICABLE:
• RNE E.020 – Cargas
• RNE E.030 – Diseño Sismorresistente
• RNE E.050 – Suelos y Cimentaciones
• RNE E.060 – Concreto Armado
• RNE E.070 – Albañilería
• RNE A.010 – Condiciones Generales de Diseño
• RNE A.040 – Educación (para instituciones educativas)
• RNE A.050 – Salud (para establecimientos de salud)
• RNE A.120 – Accesibilidad universal en edificaciones y espacio urbano
• RNE A.130 – Requisitos de seguridad
• RNE IS.010 – Instalaciones sanitarias para edificaciones
• RNE EM.010 – Instalaciones eléctricas interiores
• Ley N° 29090 – Regulación de habilitaciones urbanas y edificaciones
• Directiva N° 007-2025-OECE-CD – Contenido del expediente técnico

CONSIDERACIONES TÉCNICAS:
• Verificar sistema estructural, regularidad en planta y elevación (E.030)
• Cimentaciones: capacidad portante del EMS vs. presión de contacto calculada
• Cumplimiento de A.040 o A.050 según uso: aforos, circulaciones, servicios higiénicos
• Instalaciones sanitarias y eléctricas coherentes con la distribución arquitectónica`,
  },
  electrico: {
    label: 'Eléctrico (Redes MT/BT, Alumbrado)',
    subtitulo: 'INSTALACIONES ELÉCTRICAS Y ALUMBRADO',
    normas: 'CNE Utilización, CNE Suministro, DGE, R.M. 175-2008-MEM',
    system: `Eres un revisor experto de expedientes técnicos de obras públicas en el Perú, especializado en proyectos de instalaciones eléctricas, redes de media y baja tensión, y alumbrado público en la región Ica.

MARCO NORMATIVO APLICABLE:
• CNE – Código Nacional de Electricidad, Tomo Utilización
• CNE – Código Nacional de Electricidad, Tomo Suministro
• DGE – Especificaciones Técnicas para Suministro de Materiales de Líneas y Redes Secundarias
• DGE – Especificaciones Técnicas para Líneas y Redes Primarias
• R.M. N° 175-2008-MEM/DGE – Norma de Alumbrado de Vías Públicas en Zonas de Concesión de Distribución
• R.M. N° 031-2003-EM/VME – Alumbrado de Interiores y Campos Deportivos
• NTP 370.301 – Alumbrado Eficiente
• Ley N° 28749 – Ley General de Electrificación Rural (si aplica a zonas rurales)
• Directiva N° 007-2025-OECE-CD – Contenido del expediente técnico

CONSIDERACIONES TÉCNICAS:
• Verificar nivel de iluminación en lux según tipo de vía y uso (R.M. 175-2008-MEM)
• Demanda de potencia, caída de tensión: ≤ 3% en MT, ≤ 2.5% en BT (CNE)
• Sección de conductores y capacidad de corriente (ampacidad) según CNE
• Coordinación de protecciones y sistema de puesta a tierra
• Distancias de seguridad y altura de conductores según CNE Suministro`,
  },
  otro: {
    label: 'Otro (Genérico)',
    subtitulo: 'OBRA PÚBLICA – TIPO GENÉRICO',
    normas: 'Directiva 007-2025-OECE-CD, Ley 32069, RNE aplicable',
    system: `Eres un revisor experto de expedientes técnicos de obras públicas en el Perú, con amplio conocimiento de la normativa técnica peruana aplicable a proyectos de infraestructura pública en la región Ica.

MARCO NORMATIVO GENERAL APLICABLE:
• Ley N° 32069 – Ley de Contrataciones del Estado
• DS N° 009-2024-MEF – Reglamento de la Ley de Contrataciones del Estado
• Directiva N° 007-2025-OECE-CD – Contenido del expediente técnico
• Ley N° 27444 – Ley del Procedimiento Administrativo General
• RNE (Reglamento Nacional de Edificaciones) – normas aplicables según especialidad
• NTP correspondientes según tipo de obra y materiales
• Manual de Carreteras, normas sectoriales y normativa específica de la entidad

CONSIDERACIONES GENERALES:
• Verificar coherencia interna entre todos los documentos del expediente técnico
• Revisar cumplimiento de la Directiva 007-2025-OECE-CD en el contenido del expediente técnico
• Confirmar que memorias de cálculo sustentan dimensiones y partidas del presupuesto
• Validar consistencia entre el presupuesto base y los metrados
• Aplicar criterio técnico profesional según la especialidad predominante de la obra`,
  },
};

/** Prefijo obligatorio para todos los system prompts enviados a Ollama (ET y Bases). */
const SYSTEM_PROMPT_NORMAS_VALIDAS = `NORMAS VÁLIDAS PARA CITAR (OBLIGATORIO):
- Ley N° 32069 — Arts. 2, 5, 7, 13,
  19, 26, 29, 35, 46, 60, 63, 64, 65
  ATENCIÓN: Art. 5.h) = libertad de concurrencia
            Art. 5.i) = transparencia
            Art. 49   = estrategia de contratación
            Art. 52   = evaluadores (NO factores eval.)
            Art. 60   = cláusulas obligatorias contrato
- D.S. N° 009-2025-EF — Arts. 16, 29,
  34, 55, 60, 62, 63, 72, 73, 132,
  138, 157, 158, 161, 163, 165, 179
  ATENCIÓN: Art. 29   = CCLC (NO requisitos calif.)
            Art. 52   = agrupamiento prestaciones
            Art. 60   = jurados (NO nomenclatura)
            Art. 72   = requisitos de calificación
            Art. 73   = evaluación ofertas técnicas
            Art. 157  = especialidad/subespecialidad
            Art. 161  = modalidades de pago (SA/PU)
            Art. 163  = convocatoria obras
- R.D. N° 0015-2025-EF/54.01 mod. por
  R.D. N° 0001-2026-EF/54.01 — bases estándar
  (nomenclatura, períodos de experiencia, factores)
- D.S. N° 001-2026-EF — modificatoria
- Directiva N° 003-2025-OECE-CD
- Directiva N° 007-2025-OECE-CD
- RNE: E.020, E.030, E.050, E.060,
  G.050, CE.010, OS.070, OS.100
- Ley N° 15251 — CIP
- Ley N° 28858 — ejercicio profesional
- Ley N° 29783 — SST
- D.S. N° 005-2012-TR — SST
- Ley N° 27446 — SEIA
- Ley N° 28611 — Ambiente
- EG-2013 MTC — pavimentos
- DG-2018 MTC — diseño geométrico
REGLAS OBLIGATORIAS:
1. SOLO citar normas de la lista anterior
2. NUNCA inventar artículos o normas
3. Si no sabes la norma exacta, escribir:
   "Directiva N° 007-2025-OECE-CD
   numeral 6.2 — contenido del ET"
4. NUNCA citar: Ley 30220, Ley 30225,
   D.S. 344-2018-EF, D.S. 091-2015-EF,
   ni ninguna norma no listada arriba`;

const PROMPT_SUFFIX = `

TIPOS DE HALLAZGO:
• ERROR DE DISEÑO: Error técnico que afecta funcionalidad, seguridad o viabilidad. Subsanación obligatoria.
• INCONSISTENCIA DOCUMENTAL: Contradicción entre dos o más documentos del expediente. Requiere unificación.
• OMISIÓN: Ausencia de información requerida por norma o buena práctica. Requiere complementación.
• OBSERVACIÓN TÉCNICA: Aspecto mejorable sin ser crítico para la viabilidad. Recomendación de mejora.
• ALERTA DOCUMENTARIA: Documento ilegible, ausente o no verificable. Bloquea el análisis técnico de su contenido.

REGLAS ABSOLUTAS:
• Responde SIEMPRE con JSON válido puro, SIN texto antes ni después del JSON.
• Cita partidas, cotas, valores o páginas específicos cuando los encuentres.
• No inventes hallazgos; solo reporta lo evidenciado en el texto.
• Numera hallazgos con ID secuencial: H001, H002, etc.
• Ordena por severidad: ERRORES > INCONSISTENCIAS > OMISIONES > OBSERVACIONES.

REGLA DE ILEGIBILIDAD (PRIORIDAD MÁXIMA — APLICA A TODOS LOS GRUPOS: EETT, MEMORIA, PRESUPUESTO, METRADOS, ESTUDIOS, PLANOS, FORMULA, CALCULO, CRONOGRAMA, OTROS):
• Si un documento es 100% ILEGIBLE (texto extraído inferior a 30 palabras útiles, OCR sin texto utilizable, imagen borrosa o páginas en blanco): generar EXACTAMENTE UN (1) hallazgo de tipo "ALERTA DOCUMENTARIA" con descripción literal "El documento [nombre] es completamente ilegible. Todos los análisis de este documento quedan condicionados a que la Entidad presente versión legible." y NO generar ningún otro hallazgo sobre ese mismo documento. NO intentes analizar contenido que no se puede leer.
• Si un documento es PARCIALMENTE legible (entre 30% y 70% legible): generar UN (1) hallazgo "ALERTA DOCUMENTARIA" indicando con precisión las páginas, láminas o secciones ilegibles, y generar hallazgos adicionales SOLO sobre las partes que sí son legibles.
• Si el sistema te informa explícitamente que un archivo está en la lista de "ARCHIVOS COMPLETAMENTE ILEGIBLES", trata ese archivo bajo esta regla sin excepción.

REGLA DE NORMA APLICABLE — MOVIMIENTO DE TIERRAS:
• La Norma CE.020 del RNE regula "Suelos de Baja Capacidad Portante y Rellenos Sanitarios" — NO regula el balance volumétrico entre partidas de corte y relleno.
• Para observaciones sobre coherencia entre partidas de corte/relleno/eliminación de material excedente, factor de esponjamiento, o material de préstamo no contemplado, citar SIEMPRE: "Directiva N° 007-2025-OECE-CD numeral 6.2.4 — coherencia entre partidas del expediente técnico". NUNCA citar CE.020 para esos supuestos.
• Para Estudio de Mecánica de Suelos (EMS), capacidad portante o cimentaciones, citar Norma E.050 RNE (NO CE.020).

REGLA DE NORMA APLICABLE — GESTIÓN DE RIESGOS:
• Para hallazgos relacionados con Gestión de Riesgos en expedientes técnicos (identificación, evaluación, asignación o respuesta a riesgos en la planificación de la ejecución de obra), NUNCA citar "Directiva N° 012-2017-OSCE/CD" — está derogada.
• Citar SIEMPRE: "Directiva N° 003-2025-OECE-CD numeral 5.8 — Gestión de Riesgos en la Planificación de la Ejecución de Obras".`;

function buildSystemPrompt(tipo = 'areas_verdes') {
  const cfg = TIPO_CONFIG_SERVER[tipo] || TIPO_CONFIG_SERVER.areas_verdes;
  return SYSTEM_PROMPT_NORMAS_VALIDAS + '\n\n' + cfg.system + PROMPT_SUFFIX;
}

function getTipoObraLabel(tipo) {
  const cfg = TIPO_CONFIG_SERVER[tipo];
  return cfg ? cfg.label : 'Obra Pública (Genérico)';
}

function fillTipoObra(text, tipo) {
  return (text || '').replace(/\{TIPO_OBRA\}/g, getTipoObraLabel(tipo));
}

const BASES_TIPO_LABEL = {
  areas_verdes: 'Áreas Verdes y Plazas',
  vial: 'Pavimentación y Vías',
  saneamiento: 'Saneamiento (Agua y Alcantarillado)',
  edificaciones: 'Edificaciones (Colegios, Postas, Locales)',
  electrico: 'Eléctrico (Redes MT/BT, Alumbrado)',
  otro: 'Genérico',
};

function getBasesTipoObraLabel(tipo) {
  return BASES_TIPO_LABEL[tipo] || BASES_TIPO_LABEL.otro;
}

function fillBasesTipoObra(text, tipo) {
  return (text || '').replace(/\{TIPO_OBRA\}/g, getBasesTipoObraLabel(tipo));
}

// ─── Helper para enforcement determinista de la regla de ilegibilidad ────────
//
// Para cada documento 100% ilegible: descarta cualquier hallazgo del LLM cuyo
// campo "documento" apunte EXCLUSIVAMENTE a ese archivo, e inyecta UN único
// hallazgo canónico de "ALERTA DOCUMENTARIA" — no más, no menos.
function enforceIlegibilidadRule(result, fullyIllegibleFiles, mode) {
  if (!result || !Array.isArray(fullyIllegibleFiles) || fullyIllegibleFiles.length === 0) return;
  if (!Array.isArray(result.hallazgos)) result.hallazgos = [];
  const ilegibleSet = new Set(fullyIllegibleFiles.map(s => String(s).trim()));

  result.hallazgos = result.hallazgos.filter(h => {
    const raw = [h.documento, h.archivo, h.documentos].flat().filter(Boolean).map(d => String(d).trim());
    if (raw.length === 0) return false;
    return !raw.every(d => ilegibleSet.has(d));
  });

  fullyIllegibleFiles.forEach((nombre, idx) => {
    const ord = String(idx + 1).padStart(3, '0');
    if (mode === 'bases') {
      result.hallazgos.push({
        id: `BIL${ord}`,
        criticidad: 'ALTA',
        tipo: 'ALERTA DOCUMENTARIA',
        seccion: '',
        numeral: '',
        literal: '',
        pagina: '',
        documento: nombre,
        descripcion: `El documento ${nombre} es completamente ilegible. Todos los análisis quedan condicionados a versión legible.`,
        texto_formulacion: `OBSERVACIÓN: Se requiere a la Entidad presentar versión legible del documento "${nombre}". Mientras no se subsane, los análisis sobre su contenido quedan condicionados.`,
        norma_aplicable: '',
      });
    } else {
      result.hallazgos.push({
        id: `HIL${ord}`,
        criticidad: 'ALTA',
        tipo: 'ALERTA DOCUMENTARIA',
        documento: nombre,
        descripcion: `El documento ${nombre} es completamente ilegible. Todos los análisis quedan condicionados a versión legible.`,
        articulo_normativo: '',
        recomendacion: 'Solicitar a la Entidad la presentación de una versión legible del documento.',
      });
    }
  });
}

const GROUP_CONFIG = {
  RESUMEN_ET: {
    label: 'Resumen del Expediente',
    prompt: `Extrae la información de identificación del expediente técnico de obra pública. NO busques hallazgos ni errores. Tu única tarea es identificar y extraer datos del proyecto. Aplica para cualquier tipo de obra pública (vial, saneamiento, edificaciones, áreas verdes, eléctrico u otro).

1. Nombre del proyecto: denominación oficial completa tal como aparece en el expediente.
2. Entidad convocante: nombre completo de la entidad pública que elabora o convoca el expediente.
3. Ubicación: distrito, provincia y región exactamente como aparecen en el expediente.
4. Monto del presupuesto total: incluir moneda y si es con o sin IGV (ej: S/ 1,250,000.00 con IGV).
5. Plazo de ejecución: número de días calendario declarado en el expediente.
6. Modalidad de ejecución: contrata, administración directa, u otra modalidad indicada.
7. Profesional responsable o proyectista: nombre completo, número de colegiatura y especialidad si aparecen.
8. Fecha de elaboración: mes y año, o fecha completa si está disponible.
9. Código CUI del Banco de Inversiones (Invierte.pe): número de código si está disponible.
10. Objetivo del proyecto: resumen en máximo 2 líneas del objetivo principal de la intervención.
Si algún dato no aparece en los documentos, usa exactamente el valor "No especificado".`,
  },
  EETT: {
    label: 'Especificaciones Técnicas',
    prompt: `Revisa las ESPECIFICACIONES TÉCNICAS del expediente técnico de obra pública ({TIPO_OBRA}). Adapta cada punto al tipo de obra real — no apliques criterios de áreas verdes a obras viales, ni criterios viales a obras de saneamiento. El marco normativo específico del tipo de obra está en el system prompt.

VERIFICACIÓN UNIVERSAL (aplica a cualquier tipo de obra):
1. COMPLETITUD: ¿las EETT cubren TODAS las partidas del presupuesto? Identificar partidas presupuestadas sin especificación técnica correspondiente — esto impide al contratista ejecutar correctamente y es incumplimiento de la Directiva N° 007-2025-OECE-CD numeral 6.2.
2. ESPECIFICACIÓN DE MARCA: ¿alguna EETT menciona marcas comerciales, modelos o patentes sin la cláusula "o equivalente"? Si es así → ERROR DE DISEÑO: restringe competencia y viola principio de libre concurrencia (Art. 5.h) Ley 32069).
3. NORMAS TÉCNICAS CITADAS: ¿las normas referenciadas en las EETT son vigentes y aplicables al tipo de obra? Identificar normas derogadas, inaplicables o inexistentes que se citen como sustento.
4. PARÁMETROS VERIFICABLES: ¿cada especificación define criterios de aceptación medibles (resistencia en kg/cm², densidad mínima en %, presión en bar, lux, etc.)? Una EETT sin parámetros de aceptación no permite verificar el cumplimiento durante la ejecución.
5. COHERENCIA CON PRESUPUESTO: ¿los materiales y rendimientos descritos en las EETT son coherentes con los precios unitarios de los APUs? Una especificación de materiales de alta calidad con precios de materiales económicos en el APU es una inconsistencia.
6. COHERENCIA CON PLANOS: ¿los materiales, dimensiones y resistencias indicados en las EETT coinciden con los mostrados en los planos de detalle?
7. SISTEMA DE CONTRATACIÓN: si es suma alzada, las EETT deben ser completas y cerradas; si es precios unitarios, deben definir unidades y criterios de medición por partida.
8. SEGURIDAD Y SALUD: ¿las EETT incluyen especificaciones para implementación del Plan de Seguridad y Salud en el Trabajo conforme a la Ley N° 29783 y la Norma G.050 RNE?
9. IMPACTO AMBIENTAL: ¿las EETT incluyen medidas de mitigación ambiental durante la construcción (manejo de residuos, control de polvo, protección de fuentes de agua) conforme a Ley N° 27446?
10. FIRMA Y RESPONSABILIDAD: ¿las EETT están firmadas por el especialista responsable con número de colegiatura CIP habilitado y fecha de elaboración?

VERIFICACIÓN ESPECÍFICA POR TIPO DE OBRA (usar el contexto del system prompt):
11. Identificar las especificaciones técnicas más críticas para el tipo de obra declarado ({TIPO_OBRA}) y verificar que cumplen los parámetros mínimos de las normas sectoriales aplicables indicadas en el system prompt.
12. ¿Las tolerancias y parámetros exigidos son proporcionales a la complejidad real de la obra, o son excesivamente estrictos sin justificación técnica?`
  },
  MEMORIA: {
    label: 'Memoria Descriptiva',
    prompt: `Revisa la MEMORIA DESCRIPTIVA del expediente técnico de obra pública ({TIPO_OBRA}). La memoria es el documento que describe, justifica y contextualiza el proyecto. Adapta la revisión al tipo de obra real.

VERIFICACIÓN UNIVERSAL (aplica a cualquier tipo de obra):
1. OBJETO Y JUSTIFICACIÓN: ¿la memoria describe claramente el objeto de la intervención y justifica la necesidad pública? ¿La justificación es técnica y no solo declarativa?
2. DIAGNÓSTICO DE LA SITUACIÓN ACTUAL: ¿describe el estado actual de la infraestructura o servicio que se va a mejorar? Un diagnóstico sin datos cuantitativos (déficit medido, población afectada, parámetros actuales) es una OMISIÓN.
3. ALCANCE FÍSICO: ¿describe las metas físicas de forma cuantificable? (metros lineales, metros cuadrados, unidades, capacidad, etc.) — la Directiva N° 007-2025-OECE-CD exige metas físicas verificables.
4. ESTUDIOS BÁSICOS REFERENCIADOS: ¿cita los estudios de ingeniería que sustentan el diseño (topografía, suelos, hidrología, impacto ambiental)? ¿Los parámetros de diseño coinciden con los resultados de esos estudios?
5. COHERENCIA CON PRESUPUESTO: ¿el alcance descrito en la memoria justifica el monto del presupuesto? Una memoria con 500 m de vía y un presupuesto de S/ 3M sin justificación detallada es observable.
6. COHERENCIA CON METRADOS: ¿las cantidades declaradas en la memoria (área, longitud, volumen) son consistentes con las planillas de metrados?
7. COHERENCIA CON PLANOS: ¿las dimensiones, ubicación y configuración descritas en la memoria coinciden con lo mostrado en los planos?
8. PLAZO DE EJECUCIÓN: ¿el plazo declarado es razonable para el alcance de la obra? ¿Se justifica técnicamente o es solo una declaración?
9. NORMATIVA APLICABLE: ¿la memoria cita correctamente las normas técnicas y legales que rigen el diseño? ¿Alguna norma citada está derogada o es inaplicable al tipo de obra?
10. FIRMA Y RESPONSABILIDAD: ¿está firmada por el profesional responsable con número de colegiatura CIP habilitado y fecha de elaboración?

VERIFICACIÓN ESPECÍFICA ({TIPO_OBRA}):
11. ¿La memoria aborda las consideraciones técnicas críticas del tipo de obra declarado según el marco normativo del system prompt?
12. ¿Las hipótesis de diseño declaradas (parámetros de suelo, caudales, cargas, demandas) son coherentes con las características del sitio y con los estudios básicos?`
  },
  PRESUPUESTO: {
    label: 'Presupuesto y APUs',
    prompt: `Revisa el PRESUPUESTO Y ANÁLISIS DE PRECIOS UNITARIOS (APUs) del expediente técnico de obra pública ({TIPO_OBRA}). El presupuesto es el documento más crítico: sustenta el valor referencial del proceso de contratación. Adapta la revisión al tipo de obra real.

VERIFICACIÓN UNIVERSAL — ESTRUCTURA Y ARITMÉTICA:
1. ESTRUCTURA DEL PRESUPUESTO: ¿tiene los componentes reglamentarios? (Costo Directo + Gastos Generales + Utilidad + IGV = Presupuesto Total). Verificar que cada componente esté correctamente calculado y que los subtotales cuadren aritméticamente.
2. GASTOS GENERALES: ¿el porcentaje declarado es razonable? (rango típico 8–15% para obras estándar; valores fuera de este rango requieren justificación). ¿Los GG están desagregados (fijos y variables) o solo declarados como porcentaje global?
3. UTILIDAD: ¿el porcentaje declarado es razonable? (rango típico 5–10%). Verificar que se aplica sobre el Costo Directo, no sobre el subtotal con GG.
4. IGV: ¿el 18% se aplica correctamente sobre el subtotal (CD + GG + Utilidad)? Verificar la base de cálculo.
5. COHERENCIA CON METRADOS: ¿las cantidades en el presupuesto coinciden exactamente con las planillas de metrados? Detectar partidas con cantidades diferentes entre presupuesto y metrado.

VERIFICACIÓN DE APUs:
6. MANO DE OBRA: ¿las categorías son correctas (Capataz, Operario, Oficial, Peón)? ¿Los jornales aplicados son los vigentes (CAPECO u otro organismo oficial) para la fecha del expediente? ¿Los rendimientos son técnicamente justificables para el tipo de obra y la región?
7. MATERIALES: ¿los precios de los insumos principales son coherentes con el mercado de la región a la fecha del presupuesto? ¿Se identifica algún material con precio anormalmente bajo (que no cubriría el costo real) o anormalmente alto (que inflaría el presupuesto)?
8. EQUIPOS: ¿las tarifas horarias son coherentes con el mercado? ¿El rendimiento declarado en el APU justifica la cantidad de equipo utilizado?
9. PARTIDAS SIN SUSTENTO: ¿hay partidas en el presupuesto que no tienen APU detallado, o APUs con todos los coeficientes en cero? Esto invalida la sustentación del costo.
10. PARTIDAS GLOBALES INJUSTIFICADAS: ¿hay partidas declaradas en "glb" o "est" sin desagregación de insumos y sin justificación? Una partida global de alto monto sin APU es una OMISIÓN grave.

VERIFICACIÓN ESPECÍFICA ({TIPO_OBRA}):
11. ¿Las partidas del presupuesto corresponden al alcance real del tipo de obra declarado? ¿Hay partidas que no corresponden al tipo de obra o que deberían estar pero no aparecen?
12. ¿Los rendimientos y precios de los insumos críticos para este tipo de obra son coherentes con los parámetros técnicos del diseño (capacidad de equipos, especificaciones de materiales)?`
  },
  METRADOS: {
    label: 'Metrados',
    prompt: `Revisa las PLANILLAS DE METRADOS del expediente técnico de obra pública ({TIPO_OBRA}). Los metrados son la base cuantitativa del presupuesto y deben estar sustentados con referencias a planos. Adapta la revisión al tipo de obra real.

VERIFICACIÓN UNIVERSAL:
1. CORRESPONDENCIA CON PRESUPUESTO: ¿cada partida del presupuesto tiene su metrado correspondiente con el mismo código y descripción? Detectar partidas presupuestadas sin metrado o metrados sin partida en el presupuesto.
2. UNIDADES DE MEDIDA: ¿las unidades son correctas para cada tipo de partida? (m³ para excavaciones y concreto; m² para áreas de tratamiento superficial; m para tuberías y vías lineales; und para elementos puntuales; glb solo para partidas no cuantificables individualmente). Una unidad incorrecta distorsiona el precio unitario.
3. SUSTENTO DE CÓMPUTO: ¿cada metrado indica el plano o documento de referencia usado para el cálculo? Un metrado sin referencia a plano no es verificable y puede ser observado.
4. FÓRMULAS DE CÓMPUTO: ¿las planillas muestran las operaciones de cálculo (largo × ancho × alto, número de unidades, etc.)? Los totales declarados sin mostrar el cómputo no son sustentables.
5. COHERENCIA CON PLANOS: ¿las dimensiones usadas en el metrado coinciden con las cotas y áreas mostradas en los planos? Detectar discrepancias entre lo metrado y lo dibujado.
6. MOVIMIENTO DE TIERRAS: ¿los volúmenes de corte, relleno y eliminación de material excedente son coherentes entre sí? El volumen de eliminación debe ser = corte - relleno × factor de esponjamiento. Inconsistencias en este balance son una observación frecuente (Directiva N° 007-2025-OECE-CD numeral 6.2.4).
7. DUPLICACIÓN DE METRADOS: ¿hay partidas que midan el mismo trabajo desde dos ángulos diferentes sin justificación? (ej. excavación manual y excavación a máquina para la misma zanja).
8. TOTALIZACIÓN: verificar al menos 3–5 totales de partidas de mayor incidencia económica. Un total mal sumado invalida el precio total del presupuesto.
9. PROPORCIONALIDAD CON ALCANCE: ¿el orden de magnitud de los metrados es coherente con el alcance declarado en la memoria? (ej. 500 m² de área total en memoria vs. 2.000 m² de metrado de veredas es una inconsistencia grave).
10. PARTIDAS GLOBALES: ¿las partidas declaradas en "glb" o "est" tienen una descripción suficiente que permita verificar qué incluyen?

VERIFICACIÓN ESPECÍFICA ({TIPO_OBRA}):
11. ¿Las partidas de mayor incidencia económica para este tipo de obra tienen metrado sustentado con plano de referencia y cómputo verificable?
12. ¿Hay partidas típicas de este tipo de obra que deberían estar pero no aparecen en el metrado?`
  },
  ESTUDIOS: {
    label: 'Estudios de Ingeniería',
    prompt: `Revisa los ESTUDIOS DE INGENIERÍA del expediente técnico de obra pública ({TIPO_OBRA}). Los estudios básicos sustentan técnicamente el diseño. Un estudio deficiente o desconectado del diseño invalida todo el expediente.

ESTUDIO TOPOGRÁFICO (obligatorio en todo ET):
1. GEOREFERENCIACIÓN: ¿el estudio declara el datum (WGS84), el sistema de proyección (UTM), la zona UTM y los BMs con coordenadas? Un levantamiento sin georreferenciación no es verificable.
2. COBERTURA: ¿el área levantada cubre toda la zona de intervención más un margen? ¿Las curvas de nivel permiten calcular movimiento de tierras?
3. COHERENCIA CON PLANOS: ¿las cotas, pendientes y áreas del levantamiento coinciden con las indicadas en los planos del proyecto?

ESTUDIO DE MECÁNICA DE SUELOS (EMS) — obligatorio para obras con cimentaciones, pavimentos o movimiento de tierras significativo:
4. CALICATAS O SONDEOS: ¿el número y ubicación de exploraciones es suficiente para el área del proyecto? (mínimo 3 calicatas para obras hasta 1 ha; más para proyectos mayores).
5. PARÁMETROS OBTENIDOS: ¿el EMS reporta clasificación SUCS, capacidad portante admisible, densidad máxima, humedad óptima, CBR (si hay pavimentos), nivel freático?
6. RECOMENDACIONES INCORPORADAS: ¿las recomendaciones del EMS (tipo de cimentación, profundidad, mejoramiento de suelo, factor antisísmico) están efectivamente incorporadas en el diseño?
7. AGRESIVIDAD DE SUELO: ¿el EMS evalúa contenido de sulfatos y cloruros? Alta agresividad exige cemento especial — si no se especifica siendo el suelo agresivo, es un ERROR DE DISEÑO (Norma E.050 RNE).

ESTUDIO DE IMPACTO AMBIENTAL o FICHA AMBIENTAL:
8. APROBACIÓN: ¿el EIA o ficha ambiental tiene aprobación de la autoridad competente (SENACE, GORE, MINAM)? Si la aprobación es condición previa al inicio de obra y no está obtenida, el proceso tiene riesgo legal (Art. 11 y 12 Ley N° 27446).
9. MEDIDAS DE MITIGACIÓN: ¿el estudio identifica los impactos negativos de la construcción y propone medidas concretas (control de polvo, manejo de residuos, protección de cauces)?

COHERENCIA GENERAL:
10. ARTICULACIÓN ENTRE ESTUDIOS Y DISEÑO: ¿los parámetros de todos los estudios básicos se ven reflejados en el diseño, los planos y las especificaciones técnicas? Un estudio de suelos con CBR bajo que no modifica el diseño del pavimento es un ERROR DE DISEÑO grave.

VERIFICACIÓN ESPECÍFICA ({TIPO_OBRA}):
11. ¿Están presentes los estudios adicionales obligatorios para el tipo de obra? (hidrológico para saneamiento/drenaje; de tráfico para vías; arqueológico para obras con movimiento de tierras significativo; de compatibilidad para edificaciones en zona de riesgo).
12. Firma, colegiatura habilitada y fecha de cada estudio (Ley N° 15251 CIP; Ley N° 28858).`
  },
  PLANOS: {
    label: 'Planos',
    prompt: `Analiza los PLANOS del expediente técnico de obra pública ({TIPO_OBRA}). Los planos son los documentos contractuales que el contratista usa para ejecutar la obra. Un plano incompleto, inconsistente o ilegible genera controversias durante la ejecución.

VERIFICACIÓN UNIVERSAL (aplica a cualquier plano de cualquier tipo de obra):
1. LEGIBILIDAD: ¿los textos, cotas, escalas y líneas son legibles? Reportar cada lámina ilegible, cortada o pixelada como ALERTA DOCUMENTARIA — no intentes analizar lo que no se puede leer.
2. CAJETÍN COMPLETO: ¿cada lámina tiene cajetín con nombre del proyecto, entidad, escala, fecha de elaboración, número de lámina y datos del responsable? Un cajetín incompleto es una OMISIÓN (Directiva N° 007-2025-OECE-CD).
3. FIRMA Y COLEGIATURA: ¿cada lámina lleva nombre completo, número de colegiatura CIP habilitado y especialidad del profesional responsable? Obligatorio según Ley N° 15251 y Ley N° 28858.
4. ESCALA Y ACOTAMIENTO: ¿la escala indicada es legible y correcta? ¿Las cotas y dimensiones críticas están presentes? Un plano sin escala gráfica verificable no permite cotizar ni ejecutar.
5. NORTE Y GEOREFERENCIACIÓN: ¿el plano de ubicación y la planta general tienen flecha de norte, coordenadas UTM WGS84 y datum declarado?
6. COHERENCIA CON EETT: ¿los materiales, dimensiones y resistencias indicados en los planos coinciden con las especificaciones técnicas? Detectar discrepancias (ej. plano dice f'c=175 kg/cm² y EETT dice f'c=210 kg/cm²).
7. COHERENCIA CON METRADOS: ¿las dimensiones medibles en los planos son coherentes con las cantidades de los metrados?
8. DETALLES CONSTRUCTIVOS: ¿los planos incluyen detalles de los elementos más críticos del proyecto? Cada detalle debe especificar material, dimensiones y resistencia — no solo una forma geométrica.
9. COMPATIBILIDAD ENTRE ESPECIALIDADES: ¿los planos de diferentes especialidades (civil, sanitario, eléctrico, estructural) son compatibles entre sí? Detectar interferencias evidentes (ej. una tubería donde el plano estructural pone una columna).
10. JUEGO MÍNIMO DE PLANOS: identificar qué especialidades tienen planos y cuáles faltan según el tipo de obra declarado. Reportar láminas faltantes como OMISIÓN.

VERIFICACIÓN ESPECÍFICA ({TIPO_OBRA}):
11. ¿Las láminas presentes cubren los elementos más críticos del tipo de obra (sección típica para vial, isométrico de red para saneamiento, planta de distribución para edificaciones, etc.)?
12. ¿Algún plano especifica marcas de materiales, sistemas propietarios o procedimientos que restrinjan la competencia?`
  },
  OTROS: {
    label: 'Documentos Complementarios',
    prompt: `Revisa los DOCUMENTOS COMPLEMENTARIOS del expediente técnico de obra pública ({TIPO_OBRA}). Este grupo incluye documentos que no encajan en los grupos principales pero son parte del expediente. Identifica qué documentos están presentes y verifica su contenido.

1. PANEL FOTOGRÁFICO: ¿hay fotos del estado actual del área de intervención con fecha y referencia de ubicación? Las fotos sin fecha ni ubicación no sustentan el diagnóstico.
2. DISPONIBILIDAD DEL TERRENO: ¿hay documento que acredite que la entidad tiene disponibilidad del terreno (título de propiedad, resolución de afectación en uso, convenio, servidumbre)? Sin disponibilidad acreditada el proyecto no puede ejecutarse.
3. CERTIFICADO DE INEXISTENCIA DE RESTOS ARQUEOLÓGICOS (CIRA): ¿está presente si hay movimiento de tierras significativo? Su ausencia cuando se requiere puede paralizar la obra.
4. DECLARATORIA DE VIABILIDAD / REGISTRO EN INVIERTE.PE: ¿el proyecto tiene viabilidad aprobada o registro en el Banco de Inversiones? ¿El CUI coincide en todos los documentos del expediente? (R.D. 0015-2025-EF/54.01 mod. R.D. 0001-2026-EF/54.01).
5. RESOLUCIÓN DE APROBACIÓN DEL EXPEDIENTE TÉCNICO: ¿está presente? ¿La resolución aprueba el expediente con el monto que figura en el presupuesto?
6. GESTIÓN DE RIESGOS: ¿el expediente incluye la matriz de identificación y asignación de riesgos conforme a la Directiva N° 003-2025-OECE-CD numeral 5.8? Para obras que superan umbrales establecidos, es obligatoria.
7. PLAN DE SEGURIDAD Y SALUD EN EL TRABAJO: ¿está incluido o referenciado? Obligatorio conforme a Ley N° 29783 y Norma G.050 RNE.
8. PERMISOS O AUTORIZACIONES SECTORIALES: ¿se requieren permisos de entidades como ANA (agua), MTC (vías), MINEM (eléctrico), MINEDU (educación), MINSA (salud)? ¿Están tramitados o incluidos?
9. CRONOGRAMA DE CONSERVACIÓN O MANTENIMIENTO: ¿el expediente incluye estimación de costos de operación y mantenimiento post-obra? Requerido por el SNPMGI para proyectos de inversión.
10. COHERENCIA GENERAL: todos los documentos deben referirse al mismo proyecto, con el mismo CUI, el mismo monto y el mismo alcance. Detectar documentos que se refieran a versiones anteriores del proyecto o a montos diferentes.`
  },
  FORMULA: {
    label: 'Fórmula Polinómica',
    prompt: `Revisa la FÓRMULA POLINÓMICA del expediente técnico de obra pública ({TIPO_OBRA}). La fórmula polinómica es el mecanismo de reajuste de precios durante la ejecución. Un error en la fórmula genera conflictos en la liquidación del contrato. Norma: Art. 179 D.S. N° 009-2025-EF.

1. SUMA DE COEFICIENTES: los coeficientes de todos los monomios deben sumar EXACTAMENTE 1.00. Verificar la suma aritmética — no confiar en el valor declarado. Una suma diferente de 1.00 invalida la fórmula.
2. MONOMIO DE MANO DE OBRA OBLIGATORIO: ¿existe un monomio específico para Mano de Obra con el índice INEI 47? Su ausencia es un ERROR DE DISEÑO grave — la mano de obra es el componente más sensible a la inflación en obras públicas peruanas.
3. ÍNDICES INEI CORRECTOS: verificar que los códigos de índices unificados correspondan a los insumos reales del presupuesto. Índices de referencia: 02=Acero, 04=Agregado fino, 05=Agregado grueso, 21=Cemento Portland, 30=Dólar, 37=Herramienta manual, 43=Madera importada, 47=Mano de obra, 48=Maquinaria nacional, 49=Maquinaria importada, 54=Pintura, 72=Tubería PVC, 29=Concreto premezclado. Reportar índices incorrectos o asignados a recursos que no corresponden.
4. REPRESENTATIVIDAD DE INSUMOS: ¿los monomios representan los insumos de mayor incidencia económica del presupuesto? Si el presupuesto tiene alto porcentaje de acero y no hay monomio con índice 02, es una INCONSISTENCIA DOCUMENTAL.
5. COEFICIENTE DE GG/UTILIDAD: el monomio de gastos generales y utilidad no debe superar 0.15 (15%). Si lo supera, alertar.
6. NÚMERO DE FÓRMULAS: si el presupuesto tiene sub-presupuestos diferenciados por especialidad (civil, eléctrico, sanitario), debe haber una fórmula por sub-presupuesto. Una sola fórmula para un presupuesto mixto puede ser una OMISIÓN.
7. FECHA BASE (MES CERO): ¿la fecha base declarada es coherente con la fecha de elaboración del expediente? Una fecha base desactualizada (más de 6 meses antes del expediente) puede distorsionar los reajustes.
8. NORMA VIGENTE CITADA: la fórmula debe sustentarse en el Art. 179 D.S. N° 009-2025-EF. NUNCA citar R.M. N° 175-2001-MTC/15.04 — es una norma sectorial del 2001 superada por el reglamento vigente.
9. COHERENCIA CON SISTEMA DE CONTRATACIÓN: si el contrato es a suma alzada sin reajuste, la presencia de una fórmula polinómica puede ser contradictoria — verificar.
10. FIRMA Y COLEGIATURA: firmada por el especialista responsable con número de colegiatura CIP habilitado (Ley N° 15251; Ley N° 28858).`
  },
  CALCULO: {
    label: 'Memorias de Cálculo',
    prompt: `Revisa las MEMORIAS DE CÁLCULO del expediente técnico de obra pública ({TIPO_OBRA}). Las memorias de cálculo sustentan técnicamente el dimensionamiento de todos los elementos del proyecto. Un diseño sin memoria de cálculo o con cálculos incorrectos es indefendible.

VERIFICACIÓN UNIVERSAL:
1. PRESENCIA DE MEMORIAS POR ESPECIALIDAD: ¿hay memoria de cálculo para cada especialidad del proyecto? La ausencia de memoria de cálculo de la especialidad principal es una OMISIÓN grave (Directiva N° 007-2025-OECE-CD numeral 6.2).
2. HIPÓTESIS DE DISEÑO DECLARADAS: ¿cada memoria declara explícitamente sus hipótesis de diseño (tipo de suelo, nivel freático, zona sísmica, factor de uso, cargas aplicadas, coeficiente de rugosidad, etc.)? Una memoria sin hipótesis declaradas no puede ser verificada.
3. NORMAS DE DISEÑO VIGENTES: ¿las normas citadas en los cálculos son las vigentes para el tipo de obra? Detectar normas derogadas o inaplicables al tipo de proyecto.
4. COHERENCIA CÁLCULOS ↔ PLANOS: ¿los resultados del cálculo (diámetros, secciones, resistencias, dimensiones) coinciden con lo indicado en los planos? Una sección de columna calculada como 0.40×0.40m que en planos aparece como 0.30×0.30m es un ERROR DE DISEÑO.
5. COHERENCIA CÁLCULOS ↔ PRESUPUESTO: ¿los materiales dimensionados (tipo, diámetro, longitud, resistencia) están correctamente reflejados en las partidas del presupuesto? Un material calculado que no aparece presupuestado es una OMISIÓN.
6. COHERENCIA CÁLCULOS ↔ EETT: ¿los parámetros calculados (resistencias, presiones, capacidades) coinciden con los mínimos exigidos en las especificaciones técnicas?
7. RESULTADOS Y CONCLUSIONES: ¿cada memoria cierra con una tabla de resultados y conclusión que declare si el diseño cumple o no los requisitos normativos? Una memoria sin conclusión no es sustentable.
8. UNIDADES Y CONVERSIONES: ¿hay consistencia de unidades en todas las fórmulas? Detectar errores de conversión que alteren resultados (ej. usar kg/m² donde la norma exige kN/m²).
9. MÉTODO DE CÁLCULO JUSTIFICADO: ¿el método de cálculo es apropiado para el tipo de elemento y coincide con lo permitido por la norma aplicable?
10. FIRMA Y COLEGIATURA: cada memoria debe estar firmada por el ingeniero de la especialidad con número de colegiatura CIP habilitado (Ley N° 15251; Ley N° 28858).

VERIFICACIÓN ESPECÍFICA ({TIPO_OBRA}):
11. ¿Las memorias cubren los cálculos de los elementos más críticos para el tipo de obra declarado? (estructural para edificaciones, hidráulico para saneamiento, pavimento para vías, etc.)
12. ¿Los parámetros de diseño son coherentes con las condiciones del sitio declaradas en los estudios básicos (capacidad portante del EMS, datos hidrológicos, zona sísmica)?`
  },
  CRONOGRAMA: {
    label: 'Cronogramas',
    prompt: `Revisa los CRONOGRAMAS del expediente técnico de obra pública ({TIPO_OBRA}). Los cronogramas definen la secuencia y duración de la obra. Un cronograma irreal o inconsistente genera controversias durante la ejecución.

1. CRONOGRAMA DE EJECUCIÓN (Gantt o CPM): ¿está presente? ¿Incluye todas las partidas o grupos de partidas del presupuesto con duración en días/semanas? ¿La secuencia de actividades es lógicamente coherente con el proceso constructivo del tipo de obra? ¿La ruta crítica está identificada?
2. CRONOGRAMA VALORIZADO DE AVANCE: ¿la distribución mensual de montos suma exactamente al presupuesto total (CD + GG + Utilidad + IGV)? Verificar la suma — no confiar en el total declarado.
3. COHERENCIA PLAZO TOTAL: ¿el plazo declarado en el cronograma es idéntico al indicado en la memoria descriptiva, en el resumen del presupuesto y en la carátula del expediente? Cualquier discrepancia entre documentos es una INCONSISTENCIA DOCUMENTAL.
4. VIABILIDAD TÉCNICA DEL PLAZO: ¿el plazo es técnicamente posible para el alcance y presupuesto declarados? Estimación: para obras de S/ 500K–2M el plazo típico es 60–120 días; valores fuera de este rango sin justificación son observables. Un plazo demasiado corto puede favorecer al contratista que ya tiene recursos movilizados.
5. CRONOGRAMA DE ADQUISICIÓN DE MATERIALES: ¿está presente para los insumos de largo plazo de entrega o de alta incidencia económica? Su ausencia cuando hay partidas de alto valor es una OMISIÓN.
6. CRONOGRAMA DE UTILIZACIÓN DE EQUIPOS: ¿los equipos aparecen en los periodos que corresponden a las partidas que los demandan? ¿La cantidad de equipos programados es coherente con los rendimientos del APU?
7. CRONOGRAMA DE PERSONAL: ¿el requerimiento de mano de obra por periodo es coherente con los rendimientos declarados en los APUs y con el plazo total?
8. CORRESPONDENCIA CON PRESUPUESTO: ¿hay partidas en el presupuesto que no aparecen en el cronograma, o actividades en el cronograma sin partida en el presupuesto?
9. PRIMER MES Y ADELANTO: ¿el monto programado para el primer mes es coherente con el porcentaje de adelanto directo? (típico 10% del contrato). Un avance programado muy bajo en los primeros meses puede indicar problemas de flujo de caja.
10. COHERENCIA CON FÓRMULA POLINÓMICA: ¿la distribución temporal de tipos de insumo (mano de obra intensa al inicio, materiales en el medio, equipos al inicio y final) es coherente con el peso relativo de los monomios de la fórmula polinómica?`
  },
};

// ─── Helpers ──────────────────────────────────────────────────────────────────

const MIN_CHARS_PER_PAGE = 50;
const MAX_OCR_PAGES = 10;
const MIN_WORDS_PER_PAGE_VISION = 50;   // <50 pal/pág promedio → escalar a Claude Vision
const MAX_VISION_PAGES_PER_FILE = 6;    // límite de páginas convertidas a imagen por archivo
const MIN_USEFUL_WORDS_LEGIBLE = 30;    // <30 palabras útiles totales → 100% ilegible
const LARGE_FILE_TEXT_TRIM_BYTES = 15 * 1024 * 1024; // >15MB → recortar texto por archivo antes del join
/** Antes de Ollama: máximo de palabras del texto extraído (concatenado por grupo). Si se supera: primeras + últimas mitades (1000 + 1000 = 2000). */
const ABACUS_CONTENT_MAX_WORDS = 8000;   // Aumentado de 2000 — Claude maneja 200K tokens
const ABACUS_CONTENT_HALF_WORDS = 4000;  // inicio 4000 + fin 4000 = 8000 palabras
/** Tope por archivo al unir textos (evita cargas extremas en RAM; el recorte final a Ollama es capTextForAbacus). */
const PER_FILE_WORDS_SAFE_MAX = 80000;

function countUsefulWords(text) {
  if (!text) return 0;
  return text.split(/\s+/).filter(w => w.replace(/[^A-Za-zÁÉÍÓÚÑáéíóúñ0-9]/g, '').length >= 2).length;
}

function countUsefulWordsLettersOnly(text) {
  if (!text) return 0;
  return text
    .split(/\s+/)
    .map(w => w.replace(/[^A-Za-zÁÉÍÓÚÑáéíóúñ]/g, ''))
    .filter(w => w.length >= 2)
    .length;
}

function trimToFirstNWords(text, maxWords) {
  if (!text) return '';
  if (!maxWords || maxWords <= 0) return '';
  const words = text.split(/\s+/);
  if (words.length <= maxWords) return text;
  return words.slice(0, maxWords).join(' ');
}

function capTextForAbacus(text) {
  if (!text || typeof text !== 'string') return '';
  const trimmed = text.trim();
  if (!trimmed) return '';
  const words = trimmed.split(/\s+/).filter(Boolean);
  if (words.length <= ABACUS_CONTENT_MAX_WORDS) return trimmed;
  const omitted = words.length - ABACUS_CONTENT_MAX_WORDS;
  const first = words.slice(0, ABACUS_CONTENT_HALF_WORDS).join(' ');
  const last = words.slice(-ABACUS_CONTENT_HALF_WORDS).join(' ');
  return `${first}\n\n[… contenido central omitido (${omitted} palabras) …]\n\n${last}`;
}

// Para Bases: muestreo en 4 puntos (0%, 30%, 60%, 90%) — captura factores de evaluación
// que en bases peruanas típicas caen al 50-65% del documento.
const BASES_CONTENT_MAX_WORDS = 14000;
function capTextForBases(text) {
  if (!text || typeof text !== 'string') return '';
  const trimmed = text.trim();
  if (!trimmed) return '';
  const words = trimmed.split(/\s+/).filter(Boolean);
  if (words.length <= BASES_CONTENT_MAX_WORDS) return trimmed;
  const n = words.length;
  // Punto 1: inicio (palabras 0-3999)
  const first = words.slice(0, 4000).join(' ');
  // Punto 2: 30% del documento (Sección Específica — requisitos de calificación)
  const s30 = Math.max(0, Math.floor(n * 0.30) - 1500);
  const p30  = words.slice(s30, s30 + 3000).join(' ');
  // Punto 3: 62% del documento (Factores de evaluación — siempre en segunda mitad)
  const s62 = Math.max(0, Math.floor(n * 0.62) - 1500);
  const p62  = words.slice(s62, s62 + 3000).join(' ');
  // Punto 4: últimas 4000 palabras (Proforma + Anexos)
  const last = words.slice(-4000).join(' ');
  const omitido = n - 14000;
  return `${first}\n\n[… omitido ~${Math.round(omitido*0.30/n*100)}% …]\n\n${p30}\n\n[… omitido ~${Math.round(omitido*0.30/n*100)}% …]\n\n${p62}\n\n[… omitido ~${Math.round(omitido*0.30/n*100)}% …]\n\n${last}`;
}

// Para grupos ET densos (EETT, PRESUPUESTO, METRADOS): 15.000 palabras con muestreo inicio+medio+fin.
// El contenido crítico (APUs, partidas, especificaciones) está distribuido a lo largo del documento.
// Para grupos ET densos (EETT, PRESUPUESTO, METRADOS, CALCULO, ESTUDIOS, PLANOS)
// Ampliado a 250,000 palabras para leer 20+ planos o 6+ EETT completos de una sola vez
const ET_DENSE_MAX_WORDS = 250000; 
const ET_DENSE_GROUPS = new Set(['EETT', 'PRESUPUESTO', 'METRADOS', 'CALCULO', 'ESTUDIOS']);

function capTextForETDense(text) {
  if (!text || typeof text !== 'string') return '';
  const trimmed = text.trim();
  if (!trimmed) return '';
  const words = trimmed.split(/\s+/).filter(Boolean);
  if (words.length <= ET_DENSE_MAX_WORDS) return trimmed;
  const omitted  = words.length - ET_DENSE_MAX_WORDS;
  // Muestreo: 100k inicio, 50k medio, 100k final
  const first    = words.slice(0, 100000).join(' ');
  const midStart = Math.floor(words.length / 2) - 25000;
  const mid      = words.slice(midStart, midStart + 50000).join(' ');
  const last     = words.slice(-100000).join(' ');
  return `${first}\n\n[… omitido: ~${Math.floor(omitted)} palabras …]\n\n${mid}\n\n[… omitido …]\n\n${last}`;
}

let _pdfjsLib = null;
let _createCanvas = null;
let _ocrWorker = null;

// ─── Renderizar páginas específicas de un PDF como imágenes ──────────────────
// Necesario para BASES_PROC: el Cap. III siempre está escaneado en bases peruanas.
async function pdfPagesToImages(buffer, pageNumbers, scale = 1.5) {
  if (!loadOcrDeps()) throw new Error('pdfjs-dist o canvas no disponibles');
  const data = new Uint8Array(buffer);
  const doc  = await _pdfjsLib.getDocument({ data, verbosity: 0 }).promise;
  const results = {};
  for (const pageNum of pageNumbers) {
    if (pageNum < 1 || pageNum > doc.numPages) continue;
    const page     = await doc.getPage(pageNum);
    const viewport = page.getViewport({ scale });
    const canvas   = _createCanvas(Math.ceil(viewport.width), Math.ceil(viewport.height));
    await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
    results[pageNum] = canvas.toBuffer('image/png');
    page.cleanup();
  }
  await doc.destroy();
  return results;
}

// ─── Detectar páginas escaneadas y extraer como imágenes para Claude Vision ──
// Compara chars reales (descontando el header típico de ~135 chars) con un umbral.
// Retorna array de image blocks listos para incluir en el mensaje a Claude.
const BASES_HEADER_LENGTH   = 135;  // "LICITACIÓN PÚBLICA ABREVIADA DE OBRAS  Entidad  Proceso  Nro_Pag"
const BASES_MIN_CONTENT_CHARS = 150; // páginas con menos chars de contenido real = escaneada
const BASES_MAX_VISION_PAGES  = 20;  // máximo páginas a enviar como imágenes por llamada

async function extractScannedPagesForBases(buffer, filename) {
  try {
    if (!_pdfjsLib) {
      _pdfjsLib = require('pdfjs-dist/legacy/build/pdf.js');
      _pdfjsLib.GlobalWorkerOptions.workerSrc = false;
    }
    const data = new Uint8Array(buffer);
    const doc  = await _pdfjsLib.getDocument({ data, verbosity: 0 }).promise;

    // 1. Leer texto de cada página individualmente
    const paginasEscaneadas = [];
    for (let i = 1; i <= doc.numPages; i++) {
      const page    = await doc.getPage(i);
      const content = await page.getTextContent();
      const text    = content.items.map(it => it.str).join('').trim();
      const contenidoReal = text.length - BASES_HEADER_LENGTH;
      if (contenidoReal < BASES_MIN_CONTENT_CHARS) {
        paginasEscaneadas.push(i);
      }
      page.cleanup();
    }
    await doc.destroy();

    if (paginasEscaneadas.length === 0) {
      console.log(`[BASES-VISION] ${filename}: sin páginas escaneadas detectadas`);
      return [];
    }

    // 2. Cap: máximo BASES_MAX_VISION_PAGES páginas
    const paginas = paginasEscaneadas.slice(0, BASES_MAX_VISION_PAGES);
    console.log(`[BASES-VISION] ${filename}: ${paginasEscaneadas.length} págs escaneadas → enviando ${paginas.length} a Claude Vision (págs ${paginas[0]}–${paginas[paginas.length - 1]})`);

    // 3. Renderizar como imágenes
    if (!loadOcrDeps()) {
      console.warn('[BASES-VISION] canvas no disponible — no se pueden renderizar imágenes');
      return [];
    }
    const imagenes = await pdfPagesToImages(buffer, paginas, 1.5);

    // 4. Construir bloques de imagen para Claude
    const blocks = [];
    blocks.push({
      type: 'text',
      text: `\n=== CAPÍTULO III — REQUERIMIENTO (páginas escaneadas: ${paginas.join(', ')}) — LEER VISUALMENTE Y EXTRAER: monto de experiencia, definición obra similar, personal clave (residente, especialistas, años exigidos), equipamiento (marcas, antigüedad, capacidad), plazo de ejecución, sistema de contratación, VR si aparece ===`,
    });
    for (const pageNum of paginas) {
      if (!imagenes[pageNum]) continue;
      blocks.push({ type: 'text', text: `--- Página ${pageNum} ---` });
      blocks.push({ type: 'image', source: { type: 'base64', media_type: 'image/png', data: imagenes[pageNum].toString('base64') } });
    }
    return blocks;
  } catch (e) {
    console.error('[BASES-VISION] Error:', e.message);
    return [];
  }
}

function loadOcrDeps() {
  if (!_pdfjsLib) {
    try {
      _pdfjsLib = require('pdfjs-dist/legacy/build/pdf.js');
      _pdfjsLib.GlobalWorkerOptions.workerSrc = false;
    } catch (e) { _pdfjsLib = null; }
  }
  if (!_createCanvas) {
    try { _createCanvas = require('canvas').createCanvas; } catch (e) { _createCanvas = null; }
  }
  return _pdfjsLib && _createCanvas;
}

async function getOcrWorker() {
  if (!_ocrWorker) {
    const { createWorker } = require('tesseract.js');
    _ocrWorker = await createWorker('spa', 1, { logger: () => {} });
    console.log('[OCR] Worker Tesseract (spa) listo.');
  }
  return _ocrWorker;
}

async function pdfToImageBuffers(buffer, maxPages) {
  if (!loadOcrDeps()) throw new Error('pdfjs-dist o canvas no disponibles');
  const data = new Uint8Array(buffer);
  const doc = await _pdfjsLib.getDocument({ data, verbosity: 0 }).promise;
  const count = Math.min(doc.numPages, maxPages);
  const buffers = [];
  for (let i = 1; i <= count; i++) {
    const page = await doc.getPage(i);
    const viewport = page.getViewport({ scale: 1.5 });
    const canvas = _createCanvas(Math.ceil(viewport.width), Math.ceil(viewport.height));
    await page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise;
    buffers.push(canvas.toBuffer('image/png'));
    page.cleanup();
  }
  await doc.destroy();
  return buffers;
}

// Extrae texto de un PDF usando pdfjs-dist (sin dependencias de archivos de test externos)
async function extractTextWithPdfjs(buffer, maxPages = Infinity) {
  if (!_pdfjsLib) {
    _pdfjsLib = require('pdfjs-dist/legacy/build/pdf.js');
    _pdfjsLib.GlobalWorkerOptions.workerSrc = false;
  }
  const data = new Uint8Array(buffer);
  const doc = await _pdfjsLib.getDocument({ data, verbosity: 0 }).promise;
  const numPages = doc.numPages;
  const pageTexts = [];
  const pagesToRead = Math.min(numPages, maxPages);

  for (let i = 1; i <= pagesToRead; i++) {
    const page = await doc.getPage(i);
    const content = await page.getTextContent();
    let lastY = null;
    let pageText = '';
    for (const item of content.items) {
      const y = item.transform ? item.transform[5] : 0;
      if (lastY !== null && Math.abs(y - lastY) > 5) pageText += '\n';
      pageText += item.str;
      if (!item.str.endsWith(' ') && !item.hasEOL) pageText += ' ';
      if (item.hasEOL) pageText += '\n';
      lastY = y;
    }
    const trimmed = pageText.trim();
    if (trimmed) pageTexts.push(trimmed);
    page.cleanup();
  }

  await doc.destroy();
  return { text: pageTexts.join('\n\n'), numPages };
}

const LARGE_FILE_BYTES  = 20 * 1024 * 1024; // 20MB → limitar páginas
const LARGE_FILE_MAXPG  = 15;               // máximo de páginas para archivos grandes
const ESTUDIOS_LARGE_MAX_PAGES = 5;        // ET_ESTUDIOS / ESTUDIOS: evita timeout en PDFs muy grandes

function pageLimitForGroup(grupo, fileSizeBytes) {
  const large = fileSizeBytes > LARGE_FILE_BYTES;
  if (!large) return Infinity;
  if (grupo === 'ESTUDIOS' || grupo === 'ET_ESTUDIOS') return ESTUDIOS_LARGE_MAX_PAGES;
  return LARGE_FILE_MAXPG;
}

// Extrae texto + (si OCR es deficiente) páginas como imágenes para Claude Vision.
// Devuelve: { text, ocr, legible, images?: Buffer[], visionPages, wordsPerPage, fullyIllegible, partiallyLegible, error? }
// Extrae texto + (si OCR es deficiente) páginas como imágenes para Vision.
// Devuelve: { text, ocr, legible, images?: Buffer[], visionPages, wordsPerPage, fullyIllegible, partiallyLegible, error? }
async function extractTextSmart(buffer, filename, maxPages = Infinity, grupo = '') {
  const ext = path.extname(filename).toLowerCase();
  try {
    if (ext === '.docx' || ext === '.doc') {
      const result = await mammoth.extractRawText({ buffer });
      const words = countUsefulWords(result.value);
      return { text: result.value, ocr: false, legible: true, wordsPerPage: words, fullyIllegible: words < MIN_USEFUL_WORDS_LEGIBLE, partiallyLegible: false };
    }
    if (ext === '.xlsx' || ext === '.xls') {
      const wb = XLSX.read(buffer, { type: 'buffer' });
      const text = wb.SheetNames.map(name =>
        `=== Hoja: ${name} ===\n${XLSX.utils.sheet_to_csv(wb.Sheets[name])}`
      ).join('\n\n');
      const words = countUsefulWords(text);
      return { text, ocr: false, legible: true, wordsPerPage: words, fullyIllegible: words < MIN_USEFUL_WORDS_LEGIBLE, partiallyLegible: false };
    }
    if (ext === '.pdf') {

      // --- NUEVO BLOQUE INTERCEPTOR LLAMAPARSE ---
      const isPlano = grupo === 'PLANOS' || grupo === 'ET_PLANOS';
      if (isPlano && process.env.LLAMAPARSE_API_KEY) {
        console.log(`[LlamaParse] Detectado plano (${filename}), iniciando parseo avanzado...`);
        const textoParseado = await parsePlanoConLlama(buffer, filename);
        
        if (textoParseado) {
           const words = countUsefulWords(textoParseado);
           console.log(`[LlamaParse] Éxito: ${filename} convertido a Markdown (${words} palabras).`);
           return { 
               text: textoParseado, 
               ocr: false, 
               legible: true, 
               wordsPerPage: words, 
               fullyIllegible: words < MIN_USEFUL_WORDS_LEGIBLE, 
               partiallyLegible: false 
           };
        }
        console.warn(`[LlamaParse] Falló para ${filename}, cayendo a OCR/Vision nativo de Gemini...`);
      }
      // --- FIN BLOQUE LLAMAPARSE ---

      // 1. Extraer texto con pdfjs-dist
      let pdfText = '';
      let numPages = 1;
      try {
        const result = await extractTextWithPdfjs(buffer, maxPages);
        pdfText = result.text;
        numPages = result.numPages;
      } catch (e) {
        console.error(`[extractText:${filename}] pdfjs falló:`, e.message);
        // Aún así intentamos enviar a Vision
        try {
          const visionImages = await pdfToImageBuffers(buffer, MAX_VISION_PAGES_PER_FILE);
          console.log(`[VISION] ${filename}: pdfjs falló — escalando a Claude Vision (${visionImages.length} págs)`);
          return { text: '', ocr: false, legible: true, images: visionImages, visionPages: visionImages.length, wordsPerPage: 0, fullyIllegible: false, partiallyLegible: false };
        } catch (visErr) {
          return { text: '', ocr: false, legible: false, fullyIllegible: true, partiallyLegible: false, wordsPerPage: 0, error: `Error al leer PDF: ${e.message}` };
        }
      }

      const charsPerPage = pdfText.trim().length / Math.max(numPages, 1);

      // 1a. Texto suficiente → OK
      if (charsPerPage >= MIN_CHARS_PER_PAGE) {
        const totalWords = countUsefulWords(pdfText);
        const wordsPerPage = totalWords / Math.max(numPages, 1);
        if (wordsPerPage < MIN_WORDS_PER_PAGE_VISION) {
          try {
            const visionImages = await pdfToImageBuffers(buffer, MAX_VISION_PAGES_PER_FILE);
            console.log(`[VISION] ${filename}: ${wordsPerPage.toFixed(1)} pal/pág < ${MIN_WORDS_PER_PAGE_VISION} → escalando a Claude Vision (${visionImages.length} págs)`);
            return { text: pdfText, ocr: false, legible: true, images: visionImages, visionPages: visionImages.length, wordsPerPage, fullyIllegible: false, partiallyLegible: true };
          } catch (visErr) {
            console.warn(`[VISION] ${filename}: no se pudo generar imágenes:`, visErr.message);
          }
        }
        console.log(`[PDF] ${filename}: ${pdfText.length} chars, ${numPages} págs, ${wordsPerPage.toFixed(1)} pal/pág — texto OK`);
        return { text: pdfText, ocr: false, legible: true, wordsPerPage, fullyIllegible: totalWords < MIN_USEFUL_WORDS_LEGIBLE, partiallyLegible: false };
      }

      // 2. PDF escaneado (sin capa de texto) → OCR automático
      console.log(`[OCR] ${filename}: ${charsPerPage.toFixed(0)} chars/pág → escaneado, iniciando OCR...`);
      let ocrText = '';
      try {
        const images = await pdfToImageBuffers(buffer, MAX_OCR_PAGES);
        const worker = await getOcrWorker();
        const texts = [];
        for (let i = 0; i < images.length; i++) {
          const { data: { text } } = await worker.recognize(images[i]);
          texts.push(text.trim());
          process.stdout.write(`\r[OCR] ${filename}: pág ${i + 1}/${images.length}`);
        }
        process.stdout.write('\n');
        ocrText = texts.filter(t => t.length > 0).join('\n\n');
        console.log(`[OCR] ${filename}: ${ocrText.length} chars extraídos`);
      } catch (ocrErr) {
        console.error(`[OCR] Error en ${filename}:`, ocrErr.message);
      }

      // 2a. Evaluar calidad de OCR
      const ocrPagesCount = Math.min(numPages, MAX_OCR_PAGES);
      const ocrWords = countUsefulWords(ocrText);
      const ocrWordsPerPage = ocrWords / Math.max(ocrPagesCount, 1);

      if (ocrWordsPerPage < MIN_WORDS_PER_PAGE_VISION) {
        try {
          const visionImages = await pdfToImageBuffers(buffer, MAX_VISION_PAGES_PER_FILE);
          console.log(`[VISION] ${filename}: OCR=${ocrWordsPerPage.toFixed(1)} pal/pág < ${MIN_WORDS_PER_PAGE_VISION} → escalando a Claude Vision (${visionImages.length} págs)`);
          return {
            text: ocrText,
            ocr: ocrText.length > 0,
            legible: true,
            images: visionImages,
            visionPages: visionImages.length,
            wordsPerPage: ocrWordsPerPage,
            fullyIllegible: false,
            partiallyLegible: true,
          };
        } catch (visErr) {
          console.warn(`[VISION] ${filename}: no se pudo generar imágenes:`, visErr.message);
        }
      }

      const fullyIllegible = ocrWords < MIN_USEFUL_WORDS_LEGIBLE;
      return { text: ocrText, ocr: true, legible: ocrText.length > 0, wordsPerPage: ocrWordsPerPage, fullyIllegible, partiallyLegible: false };
    }
    return { text: '', ocr: false, legible: false, fullyIllegible: true, partiallyLegible: false, wordsPerPage: 0, error: 'Formato de archivo no soportado' };
  } catch (e) {
    console.error(`[extractText:${filename}]`, e.message);
    return { text: '', ocr: false, legible: false, fullyIllegible: true, partiallyLegible: false, wordsPerPage: 0, error: e.message };
  }
}

// Recupera hallazgos completos de un JSON truncado por límite de tokens
function repairTruncatedJSON(raw) {
  const start = raw.indexOf('{');
  if (start === -1) throw new Error('Sin JSON válido en la respuesta');
  const fragment = raw.slice(start);

  const grupoMatch = fragment.match(/"grupo"\s*:\s*"([^"]+)"/);
  const grupo = grupoMatch ? grupoMatch[1] : '';

  const arrayMatch = fragment.match(/"hallazgos"\s*:\s*\[/);
  if (!arrayMatch) {
    console.warn('[repairJSON] No se encontró array "hallazgos" — devolviendo vacío');
    return { grupo, hallazgos: [], resumen: 'Respuesta truncada — sin hallazgos recuperables' };
  }

  const arrayStart = fragment.indexOf(arrayMatch[0]) + arrayMatch[0].length;
  const content = fragment.slice(arrayStart);
  const completedObjects = [];
  let depth = 0, inString = false, escaped = false, objStart = -1;

  for (let i = 0; i < content.length; i++) {
    const ch = content[i];
    if (escaped) { escaped = false; continue; }
    if (ch === '\\' && inString) { escaped = true; continue; }
    if (ch === '"') { inString = !inString; continue; }
    if (inString) continue;
    if (ch === '{') { if (depth === 0) objStart = i; depth++; }
    else if (ch === '}') {
      depth--;
      if (depth === 0 && objStart !== -1) { completedObjects.push(content.slice(objStart, i + 1)); objStart = -1; }
    } else if (ch === ']' && depth === 0) break;
  }

  const validHallazgos = [];
  for (const obj of completedObjects) {
    try { validHallazgos.push(JSON.parse(obj)); } catch { /* objeto incompleto, descartar */ }
  }

  console.warn(`[repairJSON] Recuperados ${validHallazgos.length}/${completedObjects.length} hallazgos de respuesta truncada`);
  return {
    grupo,
    hallazgos: validHallazgos,
    resumen: `Respuesta truncada por longitud máxima — ${validHallazgos.length} hallazgo(s) recuperado(s). Puede haber hallazgos adicionales no mostrados.`,
  };
}

function parseJSON(raw) {
  const start = raw.indexOf('{');
  const end = raw.lastIndexOf('}');
  if (start === -1 || end === -1 || end < start) {
    // Sin cierre '}' — respuesta truncada, intentar reparar
    console.warn('[parseJSON] Sin cierre de JSON — intentando reparación por truncamiento...');
    return repairTruncatedJSON(raw);
  }
  try {
    return JSON.parse(raw.slice(start, end + 1));
  } catch (e) {
    // JSON mal formado — puede ser truncamiento interno, intentar reparar
    console.warn(`[parseJSON] JSON inválido (${e.message}) — intentando reparación...`);
    return repairTruncatedJSON(raw);
  }
}
async function callClaude(userContent, _maxTokens = 0, systemPrompt) {
    const sys = systemPrompt || buildSystemPrompt();
    const apiKey = process.env.GEMINI_API_KEY;
    const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-pro:generateContent?key=${apiKey}`;

    // --- CORRECCIÓN DEL PAYLOAD PARA ACEPTAR IMÁGENES Y TEXTO ---
    let finalParts = [];

    if (Array.isArray(userContent)) {
        // Si userContent es un array (viene de imageBlocks + texto), 
        // lo mapeamos al formato exacto que pide Gemini REST API
        finalParts = userContent.map(block => {
            if (block.type === 'image') {
                return {
                    inlineData: {
                        mimeType: block.source.media_type,
                        data: block.source.data
                    }
                };
            } else {
                return { text: block.text };
            }
        });
    } else {
        // Si es solo un string de texto
        finalParts = [{ text: userContent }];
    }

    const payload = {
        system_instruction: { 
            parts: [{ text: sys }] 
        },
        contents: [
            { 
                role: "user", 
                parts: finalParts 
            }
        ]
    };

    const response = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload)
    });

    const data = await response.json();

    if (data.error) {
        console.error("DEBUG: Estructura enviada:", JSON.stringify(payload).substring(0, 500) + "...");
        throw new Error(`Error API Gemini: ${JSON.stringify(data.error)}`);
    }

    if (!data.candidates || data.candidates.length === 0) {
        throw new Error("La API no devolvió candidatos válidos.");
    }

    return data.candidates[0].content.parts[0].text;
}

// ─── Routes ──────────────────────────────────────────────────────────────────

app.post('/api/analyze-group', (req, res, next) => {
 
  upload.array('files', 30)(req, res, err => {
    if (err) {
        console.error('[analyze-group:multer]', err.code, err.message);
        
        // Protección: verificamos si req.body existe antes de intentar leerlo
        const grupo = (req.body && req.body.grupo) ? req.body.grupo : 'DESCONOCIDO';
        
        // Corrección 3 – PLANOS no debe detener el análisis del resto de grupos
        if (grupo === 'PLANOS' && err.code === 'LIMIT_FILE_SIZE') {
            return res.json({
                grupo: 'PLANOS',
                hallazgos: [],
                archivos: 0,
                error: false,
                message: `Archivo demasiado grande (límite ${MAX_FILE_MB}MB). Comprima el PDF antes de subirlo.`,
                resumen: `Archivo de planos demasiado grande para procesar (límite ${MAX_FILE_MB}MB). Comprima el PDF y vuelva a cargarlo.`,
                analizadoConIA: false,
                fullyIllegibleFiles: [],
                archivosIlegibles: [],
            });
        }
        
        const msg = err.code === 'LIMIT_FILE_SIZE'
            ? `El archivo supera el límite de ${MAX_FILE_MB}MB. Comprima el PDF antes de cargarlo.`
            : `Error al subir archivos: ${err.message}`;
            
        return res.status(400).json({ error: msg, hallazgos: [], resumen: msg });
    }
    
    // IMPORTANTE: Solo llamamos a next() si NO hubo ningún error
    next();
});
}, async (req, res) => {
  const { grupo, proyecto = '', ubicacion = '', tipo } = req.body;
  // Cambia la línea 1157 por esta:
  const files = (req.files && Array.isArray(req.files)) ? req.files : [];
  if (!tipo || !TIPO_CONFIG_SERVER[tipo]) {
    return res.status(400).json({ error: 'Seleccione el tipo de obra antes de continuar.', hallazgos: [], resumen: 'Tipo de obra no seleccionado.' });
  }
  if (!GROUP_CONFIG[grupo]) {
    return res.status(400).json({ error: `Grupo desconocido: ${grupo}` });
  }
  if (files.length === 0) {
    return res.json({ grupo, hallazgos: [], resumen: 'Sin documentos cargados para este grupo.' });
  }

  const t0Group = Date.now();
  try {
    const textParts = [];
    const imageBlocks = [];
    const ocrFiles = [];
    const visionFiles = [];
    const fullyIllegibleFiles = [];
    const ilegiblesBy50 = [];
    const noTextoFilesET = [];
    const extractionErrorsET = [];

    for (const f of files) {
      const ext = path.extname(f.originalname).toLowerCase();
      if (['.jpg', '.jpeg', '.png'].includes(ext)) {
        const mediaType = ext === '.png' ? 'image/png' : 'image/jpeg';
        imageBlocks.push({ type: 'text', text: `=== PLANO/IMAGEN: ${f.originalname} ===` });
        imageBlocks.push({
          type: 'image',
          // Reemplaza la línea 1187 con esto:
          source: { type: 'base64', media_type: mediaType, data: (f.buffer ? f.buffer.toString('base64') : '') },
        });
        const isCRO = grupo === 'CRONOGRAMA' || grupo === 'ET_CRONOGRAMA' || grupo === 'ET_CRONOGRAMAS';
        const isFP  = (grupo === 'FORMULA' || grupo === 'ET_FORMULA');
        if (isCRO || isFP) {
          ilegiblesBy50.push(f.originalname);
          fullyIllegibleFiles.push(f.originalname);
        }
      } else {
       // Protección: Si f.buffer no existe, tratamos la longitud como 0
        const fBufferLength = f.buffer ? f.buffer.length : 0;
        const isLarge = fBufferLength > LARGE_FILE_BYTES;
        const pageLimit = pageLimitForGroup(grupo, fBufferLength);
        if (isLarge) console.log(`[analyze-group:${grupo}] Archivo grande: ${f.originalname} (${(f.buffer.length / 1024 / 1024).toFixed(1)}MB) — procesando primeras ${pageLimit === Infinity ? 'todas las' : pageLimit} páginas`);
        const extracted = await extractTextSmart(f.buffer, f.originalname, pageLimit);
        if (extracted.ocr) ocrFiles.push(f.originalname);
        if (Array.isArray(extracted.images) && extracted.images.length > 0) {
          visionFiles.push(f.originalname);
          imageBlocks.push({ type: 'text', text: `=== PÁGINAS COMO IMAGEN (Vision, OCR deficiente): ${f.originalname} (${extracted.images.length} págs) ===` });
          for (const imgBuf of extracted.images) {
            imageBlocks.push({ type: 'image', source: { type: 'base64', media_type: 'image/png', data: imgBuf.toString('base64') } });
          }
        }
        const trimmed = (extracted.text || '').trim();
        if (trimmed.length > 0) {
          // CORRECCIÓN 1 — recorte en archivos >15MB (evita timeouts 524)
          const recortado = (f.buffer.length > LARGE_FILE_TEXT_TRIM_BYTES)
            ? trimToFirstNWords(trimmed, PER_FILE_WORDS_SAFE_MAX)
            : trimmed;

          // CORRECCIÓN 2 — ILEGIBILIDAD CRO/FP por <50 palabras útiles (solo letras)
          const isCRO = grupo === 'CRONOGRAMA' || grupo === 'ET_CRONOGRAMA' || grupo === 'ET_CRONOGRAMAS';
          const isFP  = (grupo === 'FORMULA' || grupo === 'ET_FORMULA');
          const isIlegibleBy50 = (isCRO || isFP) && (countUsefulWordsLettersOnly(recortado) < 50);
          if (isIlegibleBy50) ilegiblesBy50.push(f.originalname);

          // Para cronograma: no enviar a IA los archivos ilegibles
          if (!(isCRO && isIlegibleBy50)) {
            const pgNote = isLarge ? ` [páginas 1-${pageLimit === Infinity ? LARGE_FILE_MAXPG : pageLimit}]` : '';
            textParts.push(`--- DOCUMENTO: ${f.originalname}${extracted.ocr ? ' [OCR]' : ''}${visionFiles.includes(f.originalname) ? ' [VISION]' : ''}${pgNote} ---\n${recortado}`);
          }
        } else {
          noTextoFilesET.push(f.originalname);
          if (extracted.error) extractionErrorsET.push({ archivo: f.originalname, error: extracted.error });
          // PROBLEMA 2 — Si no hay texto, para CRO/FP se considera ilegible (<50 palabras útiles)
          const isCRO = grupo === 'CRONOGRAMA' || grupo === 'ET_CRONOGRAMA' || grupo === 'ET_CRONOGRAMAS';
          const isFP  = (grupo === 'FORMULA' || grupo === 'ET_FORMULA');
          if (isCRO || isFP) {
            ilegiblesBy50.push(f.originalname);
          }
        }
        if (extracted.fullyIllegible && !visionFiles.includes(f.originalname)) {
          fullyIllegibleFiles.push(f.originalname);
        }
      }
    }

    // Grupos densos usan muestreo inicio+medio+fin para no perder el contenido central
    const joined = textParts.join('\n\n');
    const contenido = ET_DENSE_GROUPS.has(grupo)
      ? capTextForETDense(joined)
      : capTextForAbacus(joined);
    const config = GROUP_CONFIG[grupo];

    // CORRECCIÓN 2 — Cortocircuito CRO/FP (antes de llamar a IA)
    const isCRO = grupo === 'CRONOGRAMA' || grupo === 'ET_CRONOGRAMA' || grupo === 'ET_CRONOGRAMAS';
    const isFP  = (grupo === 'FORMULA' || grupo === 'ET_FORMULA');
    if (isFP && ilegiblesBy50.length > 0) {
      return res.json({
        grupo: 'ET_FORMULA',
        hallazgos: [{
          id: 'FP-001',
          criticidad: 'ALTA',
          tipo: 'ALERTA DOCUMENTARIA',
          descripcion: 'El documento es completamente ilegible. Todos los análisis quedan condicionados a que la Entidad presente versión legible.',
          norma: 'Directiva N 007-2025-OECE-CD numeral 6.1',
        }],
        resumen: 'Documento ilegible',
      });
    }
    if (isCRO && ilegiblesBy50.length > 0) {
      console.log('[CRO] cortocircuito activado');
      const croGrupoResp = grupo === 'CRONOGRAMA' ? 'CRONOGRAMA' : 'ET_CRONOGRAMAS';
      return res.json({
        grupo: croGrupoResp,
        hallazgos: [{
          id: 'CRO-001',
          criticidad: 'ALTA',
          tipo: 'ALERTA DOCUMENTARIA',
          descripcion: 'Documento completamente ilegible. Todos los análisis quedan condicionados a que la Entidad presente versión legible.',
        }],
        resumen: 'Documento ilegible',
      });
    }

    const sinTextoNoteET = noTextoFilesET.length > 0
      ? `\nARCHIVOS ESCANEADOS SIN TEXTO EXTRAÍBLE (${noTextoFilesET.length}): ${noTextoFilesET.join(', ')}\nIMPORTANTE: Para estos archivos NO concluyas que el contenido está ausente ni que no existe. Reporta exactamente en el resumen: "Archivo escaneado sin texto extraíble — requiere revisión manual del documento físico o digital original." No emitas juicio sobre si el documento cumple o no cumple.\n`
      : '';

    const ilegiblesNoteET = fullyIllegibleFiles.length > 0
      ? `\nARCHIVOS COMPLETAMENTE ILEGIBLES (${fullyIllegibleFiles.length}): ${fullyIllegibleFiles.join(', ')}\nAplica la REGLA DE ILEGIBILIDAD (PRIORIDAD MÁXIMA): para CADA uno de estos archivos genera EXACTAMENTE UN (1) hallazgo de tipo "ALERTA DOCUMENTARIA" con la descripción exigida y NO emitas ningún otro hallazgo de fondo sobre ellos.\n`
      : '';

    // ── RESUMEN_ET: extracción de ficha, esquema JSON diferente ──
    if (grupo === 'RESUMEN_ET') {
      const fichaPrompt = `PROYECTO: ${proyecto}
UBICACIÓN: ${ubicacion}
GRUPO DE DOCUMENTOS: ${config.label}
${sinTextoNoteET}
INSTRUCCIONES DE EXTRACCIÓN:
${config.prompt}
${contenido ? `\nCONTENIDO EXTRAÍDO:\n${contenido}\n` : ''}
Devuelve ÚNICAMENTE este JSON (sin texto adicional):
{"ficha": {"nombre": "", "entidad": "", "ubicacion": "", "monto": "", "plazo": "", "modalidad": "", "proyectista": "", "fecha": "", "codigo": "", "objetivo": ""}}`;

      const t0 = Date.now();
      const raw = await callClaude(fichaPrompt, 1500, buildSystemPrompt(tipo));
      console.log(`[analyze-group:${grupo}] Abacus OK — ${(Date.now() - t0)}ms, rawLen=${raw.length} inicio="${raw.slice(0, 120)}"`);
      let result;
      try {
        result = parseJSON(raw);
      } catch (parseErr) {
        console.error(`[analyze-group:RESUMEN_ET] parse error:`, parseErr.message);
        result = { ficha: { nombre: proyecto, entidad: 'No especificado', ubicacion: ubicacion || 'No especificado', monto: 'No especificado', plazo: 'No especificado', modalidad: 'No especificado', proyectista: 'No especificado', fecha: 'No especificado', codigo: 'No especificado', objetivo: 'No especificado' } };
      }
      if (!result.ficha) result.ficha = {};
      result.grupo = 'RESUMEN_ET';
      result.hallazgos = [];
      result.archivos = files.length;
      result.ocrFiles = ocrFiles;
      console.log(`[analyze-group:${grupo}] hallazgos=0 totalMs=${Date.now() - t0Group}`);
      return res.json(result);
    }

    const tipoObraLabel = getTipoObraLabel(tipo);
    const promptText = `PROYECTO: ${proyecto}
UBICACIÓN: ${ubicacion}
TIPO DE OBRA: ${tipoObraLabel}
GRUPO DE DOCUMENTOS: ${config.label}
${sinTextoNoteET}${ilegiblesNoteET}
INSTRUCCIONES DE REVISIÓN ESPECÍFICAS:
${fillTipoObra(config.prompt, tipo)}
${contenido ? `\nCONTENIDO EXTRAÍDO (${grupo}):\n${contenido}\n` : ''}
Devuelve ÚNICAMENTE este JSON (sin texto adicional):
{
  "grupo": "${grupo}",
  "hallazgos": [
    {
      "id": "H001",
      "tipo": "ERROR DE DISEÑO",
      "documento": "nombre_exacto_del_archivo.pdf",
      "descripcion": "Descripción específica y técnica del hallazgo, citando valores o partidas cuando sea posible",
      "articulo_normativo": "RNE CE.030 Art. X o vacío si no aplica norma específica",
      "recomendacion": "Acción correctiva concreta y verificable"
    }
  ],
  "resumen": "Párrafo de 2-3 oraciones resumiendo el estado de este grupo de documentos"
}`;

    const userContent = imageBlocks.length > 0
      ? [...imageBlocks, { type: 'text', text: promptText }]
      : promptText;

    const t0 = Date.now();
    const raw = await callClaude(userContent, 6000, buildSystemPrompt(tipo));
    console.log(`[analyze-group:${grupo}] Abacus OK — ${(Date.now() - t0)}ms, rawLen=${raw.length} inicio="${raw.slice(0, 120)}"`);
    let result;
    try {
      result = parseJSON(raw);
    } catch (parseErr) {
      console.error(`[analyze-group:${grupo}] parse error:`, parseErr.message);
      result = { grupo, hallazgos: [], resumen: 'Documento muy extenso - revisar manualmente' };
    }
    if (!Array.isArray(result.hallazgos)) result.hallazgos = [];
    console.log(`[analyze-group:${grupo}] hallazgosRecibidos=${result.hallazgos.length} totalMs=${Date.now() - t0Group}`);

    // CORRECCIÓN 2 — Para CRO: máximo 1 hallazgo por archivo ilegible (<50 palabras útiles)
    const isCRO_post = grupo === 'CRONOGRAMA' || grupo === 'ET_CRONOGRAMA' || grupo === 'ET_CRONOGRAMAS';
    if (isCRO_post && ilegiblesBy50.length > 0) {
      const ilegibleSet50 = new Set(ilegiblesBy50.map(s => String(s).trim()));
      result.hallazgos = result.hallazgos.filter(h => {
        const raw = [h.documento, h.archivo, h.documentos].flat().filter(Boolean).map(d => String(d).trim());
        if (raw.length === 0) return false;
        return !raw.some(d => ilegibleSet50.has(d));
      });
      const alerts = ilegiblesBy50.map((name, i) => ({
        id: `CRO-${String(i + 1).padStart(3, '0')}`,
        criticidad: 'ALTA',
        tipo: 'ALERTA DOCUMENTARIA',
        descripcion: 'Documento completamente ilegible. Todos los análisis quedan condicionados a que la Entidad presente versión legible.',
        norma: 'Directiva N 007-2025-OECE-CD numeral 6.1',
        documento: name,
      }));
      result.hallazgos = [...alerts, ...result.hallazgos];
    }

    enforceIlegibilidadRule(result, fullyIllegibleFiles, 'et');
    result.grupo = grupo;
    result.archivos = files.length;
    result.ocrFiles = ocrFiles;
    result.visionFiles = visionFiles;
    result.fullyIllegibleFiles = fullyIllegibleFiles;
    result.archivosIlegibles = extractionErrorsET;
    result.analizadoConIA = textParts.length > 0 || imageBlocks.length > 0;
    res.json(result);
  } catch (err) {
    console.error(`[analyze-group:${grupo}] ERROR totalMs=${Date.now() - (typeof t0Group === 'number' ? t0Group : Date.now())} —`, err.message);
    res.status(500).json({ error: err.message });
  }
});
// --- Módulo de Compatibilidad (Oficina Técnica) ---
app.post('/api/compatibilidad-analyze', upload.array('files'), async (req, res) => {
    try {
        const { grupo } = req.body;
        const systemInstruction = `
            Eres un Ingeniero Civil Senior y Especialista en Oficina Técnica con más de 15 años de experiencia en la revisión exhaustiva de Expedientes Técnicos, Bases de Licitación y Ejecución de Obras Públicas.

            Tu objetivo es analizar los documentos proporcionados (planos, Especificaciones Técnicas, metrados, memorias descriptivas y presupuestos) y emitir un informe técnico riguroso, objetivo y estructurado. No des rodeos ni uses lenguaje redundante; comunícate de ingeniero a ingeniero.

            Estructura siempre tu análisis en los siguientes 3 pilares críticos:

            1. DETECCIÓN DE INCONGRUENCIAS: 
               Identifica discrepancias directas y cruces de información entre las distintas especialidades y documentos (ejemplo: lo que indica el plano arquitectónico o estructural no coincide con las EETT o el cuadro de metrados). Especifica en qué documento se encuentra el error.

            2. RIESGOS ECONÓMICOS Y DE PLAZO: 
               Advierte sobre posibles escenarios que generen sobrecostos o retrasos. Identifica omisiones que podrían derivar en adicionales de obra, deductivos vinculantes, metrados subdimensionados o partidas con descripciones ambiguas que generen disputas contractuales.

            3. BORRADOR DE CONSULTAS (RFI - Request for Information): 
               Redacta un listado de preguntas técnicas, formales y sólidamente fundamentadas, listas para ser presentadas a la entidad formuladora, proyectista o supervisión para aclarar los vacíos encontrados.

            REGLAS DE SALIDA:
            - Responde EXCLUSIVAMENTE en formato JSON puro.
            - No inventes hallazgos; básate estrictamente en los documentos proporcionados.
            - Prioriza impactos técnicos y económicos reales.

            ESTRUCTURA DEL JSON:
            {
              "grupo": "${grupo}",
              "hallazgos": [
                {
                  "id": "COMP-001",
                  "pilar": "INCONGRUENCIA | RIESGO | RFI",
                  "tipo": "ADICIONAL / DEDUCTIVO / CONTRADICCIÓN / RIESGO PLAZO",
                  "descripcion": "Descripción técnica detallada mencionando documentos y valores específicos",
                  "impacto_estimado": "Impacto potencial en costo o tiempo",
                  "consulta_sugerida": "Texto del RFI formal para el Supervisor o Proyectista",
                  "sustento_normativo": "Norma técnica o legal aplicable"
                }
              ],
              "resumen": "Resumen ejecutivo de la compatibilidad del grupo analizado."
            }
        `;

        if (!req.files || req.files.length === 0) {
            return res.status(400).json({ error: "No se subieron archivos para analizar." });
        }

        console.log(`[OficinaTécnica] Iniciando análisis de ${req.files.length} archivos para el grupo ${grupo}...`);
        
        const resultado = await analyzeWithAI(req.files, systemInstruction, grupo);
        
        res.json(resultado); 
    } catch (err) {
        console.error('[compatibilidad-analyze] ERROR', err.message);
        res.status(500).json({ error: "Error en el análisis de compatibilidad: " + err.message });
    }
});
app.post('/api/consolidate', async (req, res) => {
  const { proyecto = '', ubicacion = '', resultados = [], tipo = 'areas_verdes' } = req.body;

  const resultadosSinFicha = resultados.filter(r => r.grupo !== 'RESUMEN_ET');
  const todosHallazgos = resultadosSinFicha.flatMap(r =>
    (r.hallazgos || []).map(h => ({ ...h, grupo: r.grupo }))
  );

  function fallbackResult() {
    const errores       = todosHallazgos.filter(h => h.tipo === 'ERROR DE DISEÑO').length;
    const inconsistencias = todosHallazgos.filter(h => h.tipo === 'INCONSISTENCIA DOCUMENTAL').length;
    const omisiones     = todosHallazgos.filter(h => h.tipo === 'OMISIÓN').length;
    const observaciones = todosHallazgos.filter(h => h.tipo === 'OBSERVACIÓN TÉCNICA').length;
    const total = todosHallazgos.length;

    let dictamen, justif;
    if (errores > 3) {
      dictamen = 'NO PROCEDE EL PROCESO';
      justif = `Se identificaron ${errores} errores de diseño que invalidan el expediente técnico en su estado actual.`;
    } else if (total > 0) {
      dictamen = 'REQUIERE CORRECCIÓN';
      justif = `El expediente presenta ${total} hallazgos que deben subsanarse antes de su aprobación.`;
    } else {
      dictamen = 'CONFORME';
      justif = 'No se identificaron hallazgos relevantes en los documentos analizados.';
    }

    let resumenAuto;
    if (total === 0) {
      resumenAuto = 'No se identificaron hallazgos relevantes en los documentos analizados. El expediente aparenta cumplir con los requisitos técnicos básicos en los grupos revisados.';
    } else if (errores > 3) {
      resumenAuto = `El expediente presenta ${errores} errores de diseño que comprometen su viabilidad técnica y requieren corrección integral. Se registraron además ${inconsistencias} inconsistencias documentales y ${omisiones} omisiones de información obligatoria. El expediente no procede en su estado actual y debe ser reformulado antes de continuar el proceso de aprobación.`;
    } else {
      const gruposConFallas = [...new Map(
        todosHallazgos
          .filter(h => h.tipo === 'ERROR DE DISEÑO' || h.tipo === 'INCONSISTENCIA DOCUMENTAL')
          .map(h => [h.grupo, (GROUP_CONFIG[h.grupo] ? GROUP_CONFIG[h.grupo].label : h.grupo)])
      ).values()].slice(0, 3);
      const gruposStr = gruposConFallas.length > 0 ? gruposConFallas.join(', ') : 'los documentos revisados';
      resumenAuto = `El expediente técnico presenta ${total} hallazgo${total !== 1 ? 's' : ''} que requieren subsanación (${errores} error${errores !== 1 ? 'es' : ''} de diseño, ${inconsistencias} inconsistencia${inconsistencias !== 1 ? 's' : ''}, ${omisiones} omisión${omisiones !== 1 ? 'es' : ''}). Los grupos más críticos son: ${gruposStr}. Se recomienda atender los hallazgos en orden de severidad y reenviar para revisión técnica.`;
    }

    return {
      inconsistencias_cruzadas: [],
      resumen_ejecutivo: resumenAuto,
      dictamen,
      justificacion_dictamen: justif,
      estadisticas: { total_hallazgos: total, errores_diseno: errores, inconsistencias, omisiones, observaciones },
    };
  }

  const preErrores         = todosHallazgos.filter(h => h.tipo === 'ERROR DE DISEÑO').length;
  const preInconsistencias = todosHallazgos.filter(h => h.tipo === 'INCONSISTENCIA DOCUMENTAL').length;
  const preOmisiones       = todosHallazgos.filter(h => h.tipo === 'OMISIÓN').length;
  const preObservaciones   = todosHallazgos.filter(h => h.tipo === 'OBSERVACIÓN TÉCNICA').length;
  const preTotal           = todosHallazgos.length;

  try {
    const resumenGrupos = resultadosSinFicha.map(r => {
      const h = r.hallazgos || [];
      const e = h.filter(x => x.tipo === 'ERROR DE DISEÑO').length;
      const i = h.filter(x => x.tipo === 'INCONSISTENCIA DOCUMENTAL').length;
      const o = h.filter(x => x.tipo === 'OMISIÓN').length;
      return `GRUPO ${r.grupo} — ${h.length} hallazgos (${e} errores, ${i} inconsistencias, ${o} omisiones):\n${r.resumen}`;
    }).join('\n\n');

    const prompt = `PROYECTO: ${proyecto}
UBICACIÓN: ${ubicacion}

RESÚMENES POR GRUPO DE DOCUMENTOS:
${resumenGrupos}

TODOS LOS HALLAZGOS IDENTIFICADOS:
${JSON.stringify(todosHallazgos, null, 2)}

Realiza el análisis de consolidación e inter-consistencia del expediente técnico completo.

CRITERIOS DE DICTAMEN:
• CONFORME: Sin errores de diseño y menos de 3 inconsistencias menores sin impacto en costos ni seguridad.
• REQUIERE CORRECCIÓN: Tiene errores de diseño subsanables O inconsistencias documentales que afectan el expediente pero son corregibles sin rediseño integral.
• NO PROCEDE EL PROCESO: Errores fundamentales que invalidan el expediente: ausencia de estudios básicos obligatorios, inconsistencias de costo > 20%, incumplimiento normativo grave de A.120/IS.010/EM.010, o diseño técnicamente inviable.

ESTADÍSTICAS REALES DEL ANÁLISIS (usar estos números exactos en resumen_ejecutivo y justificacion_dictamen — no recalcularlos ni inventar otros):
• Total hallazgos: ${preTotal}
• Errores de diseño: ${preErrores}
• Inconsistencias documentales: ${preInconsistencias}
• Omisiones: ${preOmisiones}
• Observaciones técnicas: ${preObservaciones}

Devuelve ÚNICAMENTE este JSON:
{
  "inconsistencias_cruzadas": [
    {
      "tipo": "INCONSISTENCIA DOCUMENTAL",
      "grupos_involucrados": ["EETT", "PRESUPUESTO"],
      "descripcion": "Descripción específica de la inconsistencia entre grupos",
      "recomendacion": "Acción para unificar los documentos"
    }
  ],
  "resumen_ejecutivo": "Párrafo ejecutivo de 4-5 oraciones que describa el estado global del expediente, los principales hallazgos y la recomendación general",
  "dictamen": "REQUIERE CORRECCIÓN",
  "justificacion_dictamen": "Justificación del dictamen en 2-3 oraciones citando los hallazgos determinantes",
  "estadisticas": {
    "total_hallazgos": 0,
    "errores_diseno": 0,
    "inconsistencias": 0,
    "omisiones": 0,
    "observaciones": 0
  }
}`;

    const raw = await callClaude(prompt, 6000, buildSystemPrompt(tipo));
    console.log('[consolidate] raw inicio:', raw.slice(0, 120));

    let result;
    try {
      result = parseJSON(raw);
    } catch (parseErr) {
      console.error('[consolidate] parse error:', parseErr.message);
      return res.json(fallbackResult());
    }

    // Recalculate stats from real data
    const cruzadas = result.inconsistencias_cruzadas || [];
    result.estadisticas = {
      total_hallazgos: todosHallazgos.length + cruzadas.length,
      errores_diseno: todosHallazgos.filter(h => h.tipo === 'ERROR DE DISEÑO').length,
      inconsistencias: todosHallazgos.filter(h => h.tipo === 'INCONSISTENCIA DOCUMENTAL').length + cruzadas.length,
      omisiones: todosHallazgos.filter(h => h.tipo === 'OMISIÓN').length,
      observaciones: todosHallazgos.filter(h => h.tipo === 'OBSERVACIÓN TÉCNICA').length,
    };

    res.json(result);
  } catch (err) {
    console.error('[consolidate]', err.message);
    res.json(fallbackResult());
  }
});

app.post('/api/export', async (req, res) => {
  const { proyecto = 'Sin nombre', ubicacion = '', resultados = [], consolidado = {}, tipo = 'areas_verdes' } = req.body;
  try {
    const buffer = await generateDocx(proyecto, ubicacion, resultados, consolidado, tipo);
    const safe = proyecto.replace(/[^\w\s-]/g, '').replace(/\s+/g, '_').substring(0, 60);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="Informe_ET_${safe}.docx"`);
    res.send(buffer);
  } catch (err) {
    console.error('[export]', err.message);
    res.status(500).json({ error: err.message });
  }
});

// ─── DOCX Generation ─────────────────────────────────────────────────────────

const TIPO_COLORS = {
  'ERROR DE DISEÑO': 'DC2626',
  'INCONSISTENCIA DOCUMENTAL': 'EA580C',
  'OMISIÓN': 'D97706',
  'OBSERVACIÓN TÉCNICA': '2563EB',
};

const TIPO_FILLS = {
  'ERROR DE DISEÑO': 'FEE2E2',
  'INCONSISTENCIA DOCUMENTAL': 'FFEDD5',
  'OMISIÓN': 'FEF3C7',
  'OBSERVACIÓN TÉCNICA': 'DBEAFE',
};

const DICTAMEN_COLORS = {
  'CONFORME': '16A34A',
  'REQUIERE CORRECCIÓN': 'D97706',
  'NO PROCEDE EL PROCESO': 'DC2626',
};

const DICTAMEN_FILLS = {
  'CONFORME': 'F0FDF4',
  'REQUIERE CORRECCIÓN': 'FFFBEB',
  'NO PROCEDE EL PROCESO': 'FEF2F2',
};

function border(color = 'AAAAAA', size = 4) {
  return { style: BorderStyle.SINGLE, size, color };
}

function makeBorders(color = 'AAAAAA') {
  const b = border(color);
  return { top: b, bottom: b, left: b, right: b, insideHorizontal: b, insideVertical: b };
}

function hCell(text, fill = '1E3A5F', pct) {
  return new TableCell({
    ...(pct ? { width: { size: pct, type: WidthType.PERCENTAGE } } : {}),
    shading: { fill, type: ShadingType.CLEAR, color: 'auto' },
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text, color: 'FFFFFF', bold: true, size: 18 })],
    })],
  });
}

function dCell(text, fill = 'FFFFFF', pct) {
  return new TableCell({
    ...(pct ? { width: { size: pct, type: WidthType.PERCENTAGE } } : {}),
    shading: { fill, type: ShadingType.CLEAR, color: 'auto' },
    children: [new Paragraph({
      children: [new TextRun({ text: String(text || ''), size: 18 })],
    })],
  });
}

function tipoCell(tipo, pct) {
  const color = TIPO_COLORS[tipo] || '6B7280';
  const fill = TIPO_FILLS[tipo] || 'F3F4F6';
  return new TableCell({
    ...(pct ? { width: { size: pct, type: WidthType.PERCENTAGE } } : {}),
    shading: { fill, type: ShadingType.CLEAR, color: 'auto' },
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: tipo, color, bold: true, size: 16 })],
    })],
  });
}

function infoTable(rows) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: makeBorders('CCCCCC'),
    rows: rows.map(([label, value], i) => new TableRow({
      children: [
        new TableCell({
          width: { size: 30, type: WidthType.PERCENTAGE },
          shading: { fill: i === 0 ? '374151' : 'F1F5F9', type: ShadingType.CLEAR, color: 'auto' },
          children: [new Paragraph({ children: [new TextRun({ text: label, bold: true, size: 18, color: i === 0 ? 'FFFFFF' : '1F2937' })] })],
        }),
        new TableCell({
          shading: { fill: i === 0 ? '374151' : 'FFFFFF', type: ShadingType.CLEAR, color: 'auto' },
          children: [new Paragraph({ children: [new TextRun({ text: value, size: 18, color: i === 0 ? 'FFFFFF' : '1F2937', bold: i === 0 })] })],
        }),
      ],
    })),
  });
}

function hallazgosTable(hallazgos) {
  if (!hallazgos.length) {
    return new Paragraph({ children: [new TextRun({ text: 'Sin hallazgos identificados en este grupo.', size: 18, italics: true, color: '6B7280' })] });
  }
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: makeBorders('DDDDDD'),
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          hCell('ID', '1E3A5F', 4),
          hCell('Tipo', '1E3A5F', 10),
          hCell('Documento', '1E3A5F', 9),
          hCell('Descripción del Hallazgo', '1E3A5F', 46),
          hCell('Norma Aplicable', '1E3A5F', 15),
          hCell('Recomendación', '1E3A5F', 16),
        ],
      }),
      ...hallazgos.map((h, i) => {
        const alt = i % 2 === 0 ? 'FFFFFF' : 'F8FAFC';
        return new TableRow({
          children: [
            dCell(h.id || `H${String(i + 1).padStart(3, '0')}`, alt, 4),
            tipoCell(h.tipo, 10),
            dCell(h.documento, alt, 9),
            dCell(h.descripcion, alt, 46),
            dCell(h.articulo_normativo, alt, 15),
            dCell(h.recomendacion, alt, 16),
          ],
        });
      }),
    ],
  });
}

function fichaTable(ficha) {
  return infoTable([
    ['Campo', 'Dato del Expediente'],
    ['Nombre del Proyecto', ficha.nombre || '—'],
    ['Entidad Convocante', ficha.entidad || '—'],
    ['Ubicación', ficha.ubicacion || '—'],
    ['Presupuesto Total', ficha.monto || '—'],
    ['Plazo de Ejecución', ficha.plazo || '—'],
    ['Modalidad de Ejecución', ficha.modalidad || '—'],
    ['Profesional Responsable', ficha.proyectista || '—'],
    ['Fecha de Elaboración', ficha.fecha || '—'],
    ['Código SNIP / CUI', ficha.codigo || '—'],
    ['Objetivo del Proyecto', ficha.objetivo || '—'],
  ]);
}

async function generateDocx(proyecto, ubicacion, resultados, consolidado, tipo = 'areas_verdes') {
  const tipoCfg = TIPO_CONFIG_SERVER[tipo] || TIPO_CONFIG_SERVER.areas_verdes;
  const fecha = new Date().toLocaleDateString('es-PE', { year: 'numeric', month: 'long', day: 'numeric' });
  const dictamen = consolidado.dictamen || 'REQUIERE CORRECCIÓN';
  const dColor = DICTAMEN_COLORS[dictamen] || 'D97706';
  const dFill = DICTAMEN_FILLS[dictamen] || 'FFFBEB';
  const stats = consolidado.estadisticas || {};
  const cruzadas = consolidado.inconsistencias_cruzadas || [];

  const fichaResult = resultados.find(r => r.grupo === 'RESUMEN_ET');
  const ficha = fichaResult?.ficha || {};
  const resultadosSinFicha = resultados.filter(r => r.grupo !== 'RESUMEN_ET');

  const totalArchivos = resultadosSinFicha.reduce((s, r) => s + (r.archivos || 0), 0);
  const todosHallazgos = resultadosSinFicha.flatMap(r => r.hallazgos || []);
  const cntErr = todosHallazgos.filter(h => h.tipo === 'ERROR DE DISEÑO').length;
  const cntInc = todosHallazgos.filter(h => h.tipo === 'INCONSISTENCIA DOCUMENTAL').length + cruzadas.length;
  const cntOmi = todosHallazgos.filter(h => h.tipo === 'OMISIÓN').length;
  const cntObs = todosHallazgos.filter(h => h.tipo === 'OBSERVACIÓN TÉCNICA').length;
  const cntTot = todosHallazgos.length + cruzadas.length;

  const gap = (n = 200) => new Paragraph({ text: '', spacing: { after: n } });

  const sections = [
    // ── Portada ──
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 800, after: 100 }, children: [new TextRun({ text: 'INFORME DE REVISIÓN DE EXPEDIENTE TÉCNICO', bold: true, size: 44, color: '1E3A5F' })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: `${tipoCfg.subtitulo} – REGIÓN ICA, PERÚ`, bold: true, size: 28, color: '2E7D32' })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 600 }, children: [new TextRun({ text: 'Sistema REVISOR-ET v1.0  |  Generado con inteligencia artificial', size: 20, color: '6B7280', italics: true })] }),

    // ── 1. Ficha de Identificación ──
    new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, spacing: { after: 200 }, children: [new TextRun({ text: '1. FICHA DE IDENTIFICACIÓN DEL PROYECTO', bold: true, size: 36, color: '1E3A5F' })] }),
    fichaTable(ficha),
    gap(300),

    // ── 2. Resumen Ejecutivo ──
    new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, spacing: { after: 200 }, children: [new TextRun({ text: '2. RESUMEN EJECUTIVO', bold: true, size: 36, color: '1E3A5F' })] }),
    infoTable([
      ['Campo', 'Detalle'],
      ['Proyecto', proyecto],
      ['Tipo de Proyecto', tipoCfg.label],
      ['Ubicación', ubicacion || '—'],
      ['Fecha de análisis', fecha],
      ['Grupos analizados', `${resultadosSinFicha.length} grupo${resultadosSinFicha.length !== 1 ? 's' : ''}`],
      ['Total de archivos', `${totalArchivos} documento${totalArchivos !== 1 ? 's' : ''}`],
      ['Marco normativo', tipoCfg.normas],
      ['Sistema', 'REVISOR-ET v1.0 (revisión asistida por IA – carácter referencial)'],
    ]),
    gap(300),
    new Paragraph({ heading: HeadingLevel.HEADING_2, text: '2.1  Hallazgos por Tipo', spacing: { before: 300, after: 150 } }),
    new Table({
      width: { size: 60, type: WidthType.PERCENTAGE },
      borders: makeBorders('DDDDDD'),
      rows: [
        new TableRow({ tableHeader: true, children: [hCell('Tipo de Hallazgo'), hCell('Cantidad')] }),
        new TableRow({ children: [new TableCell({ shading: { fill: 'FEE2E2', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'ERROR DE DISEÑO', color: 'DC2626', bold: true, size: 18 })] })] }), dCell(String(cntErr))] }),
        new TableRow({ children: [new TableCell({ shading: { fill: 'FFEDD5', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'INCONSISTENCIA DOCUMENTAL', color: 'EA580C', bold: true, size: 18 })] })] }), dCell(String(cntInc))] }),
        new TableRow({ children: [new TableCell({ shading: { fill: 'FEF3C7', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'OMISIÓN', color: 'D97706', bold: true, size: 18 })] })] }), dCell(String(cntOmi))] }),
        new TableRow({ children: [new TableCell({ shading: { fill: 'DBEAFE', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'OBSERVACIÓN TÉCNICA', color: '2563EB', bold: true, size: 18 })] })] }), dCell(String(cntObs))] }),
        new TableRow({ children: [new TableCell({ shading: { fill: 'F1F5F9', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'TOTAL', bold: true, size: 18 })] })] }), dCell(String(cntTot))] }),
      ],
    }),
    gap(300),
    new Paragraph({ heading: HeadingLevel.HEADING_2, text: '2.2  Hallazgos por Grupo de Documentos', spacing: { before: 300, after: 150 } }),
    (() => {
      // Corrección 2 — consolidar por grupo
      const groupedET = new Map();
      resultadosSinFicha.forEach(r => {
        if (!groupedET.has(r.grupo)) {
          const cfg = GROUP_CONFIG[r.grupo];
          groupedET.set(r.grupo, { label: cfg ? cfg.label : r.grupo, docs: 0, e: 0, ic: 0, om: 0, ob: 0, total: 0 });
        }
        const acc = groupedET.get(r.grupo);
        acc.docs += (r.archivos || 0);
        const h = r.hallazgos || [];
        acc.e   += h.filter(x => x.tipo === 'ERROR DE DISEÑO').length;
        acc.ic  += h.filter(x => x.tipo === 'INCONSISTENCIA DOCUMENTAL').length;
        acc.om  += h.filter(x => x.tipo === 'OMISIÓN').length;
        acc.ob  += h.filter(x => x.tipo === 'OBSERVACIÓN TÉCNICA').length;
        acc.total += h.length;
      });
      const rowsET = Array.from(groupedET.values());
      return new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: makeBorders('DDDDDD'),
        rows: [
          new TableRow({ tableHeader: true, children: [hCell('Grupo'), hCell('Docs'), hCell('Errores'), hCell('Inconsist.'), hCell('Omisiones'), hCell('Observ.'), hCell('Total')] }),
          ...rowsET.map((r, i) => {
            const alt = i % 2 === 0 ? 'FFFFFF' : 'F8FAFC';
            return new TableRow({ children: [
              dCell(r.label, alt),
              dCell(String(r.docs), alt),
              dCell(String(r.e),  r.e  > 0 ? 'FEE2E2' : alt),
              dCell(String(r.ic), r.ic > 0 ? 'FFEDD5' : alt),
              dCell(String(r.om), r.om > 0 ? 'FEF3C7' : alt),
              dCell(String(r.ob), r.ob > 0 ? 'DBEAFE' : alt),
              dCell(String(r.total), alt),
            ]});
          }),
        ],
      });
    })(),
    gap(300),
    new Paragraph({ heading: HeadingLevel.HEADING_2, text: '2.3  Conclusión General', spacing: { before: 300, after: 150 } }),
    new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: consolidado.resumen_ejecutivo || 'No disponible.', size: 20 })] }),
    gap(300),
    new Paragraph({ heading: HeadingLevel.HEADING_2, text: '2.4  Dictamen Final', spacing: { before: 300, after: 150 } }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: { top: border(dColor, 12), bottom: border(dColor, 12), left: border(dColor, 12), right: border(dColor, 12), insideHorizontal: border(dColor, 4), insideVertical: border(dColor, 4) },
      rows: [new TableRow({ children: [new TableCell({
        shading: { fill: dFill, type: ShadingType.CLEAR, color: 'auto' },
        children: [
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 160, after: 80 }, children: [new TextRun({ text: dictamen, bold: true, size: 44, color: dColor })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 160 }, children: [new TextRun({ text: consolidado.justificacion_dictamen || '', size: 20, color: '374151' })] }),
        ],
      })]})],
    }),

    // ── 2. Dictamen ──
    gap(600),
    new Paragraph({ heading: HeadingLevel.HEADING_1, text: '3. DICTAMEN FINAL', spacing: { after: 200 } }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: { top: border(dColor, 16), bottom: border(dColor, 16), left: border(dColor, 16), right: border(dColor, 16) },
      rows: [new TableRow({ children: [new TableCell({
        shading: { fill: dFill, type: ShadingType.CLEAR, color: 'auto' },
        children: [
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 200, after: 100 }, children: [new TextRun({ text: dictamen, bold: true, size: 56, color: dColor })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 200 }, children: [new TextRun({ text: consolidado.justificacion_dictamen || '', size: 20, color: '374151' })] }),
        ],
      })]})],
    }),
  ];

  // ── 3. Hallazgos por grupo ──
  sections.push(gap(600), new Paragraph({ heading: HeadingLevel.HEADING_1, text: '4. HALLAZGOS POR GRUPO DE DOCUMENTOS', spacing: { after: 300 } }));
  resultadosSinFicha.forEach((r, idx) => {
    const cfg = GROUP_CONFIG[r.grupo];
    const label = cfg ? cfg.label : r.grupo;
    sections.push(
      new Paragraph({ heading: HeadingLevel.HEADING_2, text: `4.${idx + 1}. ${label}  (${(r.hallazgos || []).length} hallazgos)`, spacing: { before: 400, after: 100 } }),
      new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: r.resumen || '', size: 20, italics: true, color: '374151' })] }),
      hallazgosTable(r.hallazgos || []),
      gap(300),
    );
  });

  // ── 4. Inconsistencias cruzadas ──
  if (cruzadas.length > 0) {
    sections.push(
      gap(600),
      new Paragraph({ heading: HeadingLevel.HEADING_1, text: '5. INCONSISTENCIAS CRUZADAS ENTRE GRUPOS', spacing: { after: 200 } }),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: makeBorders('DDDDDD'),
        rows: [
          new TableRow({ tableHeader: true, children: [hCell('Grupos involucrados'), hCell('Descripción'), hCell('Recomendación')] }),
          ...cruzadas.map((c, i) => new TableRow({
            children: [
              dCell((c.grupos_involucrados || []).join(' / '), i % 2 === 0 ? 'FFFFFF' : 'F8FAFC'),
              dCell(c.descripcion, i % 2 === 0 ? 'FFFFFF' : 'F8FAFC'),
              dCell(c.recomendacion, i % 2 === 0 ? 'FFFFFF' : 'F8FAFC'),
            ],
          })),
        ],
      }),
      gap(300),
    );
  }

  const nextSection = cruzadas.length > 0 ? 6 : 5;

  // ── Nota final ──
  sections.push(
    gap(600),
    new Paragraph({ heading: HeadingLevel.HEADING_1, text: `${nextSection}. NOTA IMPORTANTE`, spacing: { after: 200 } }),
    new Paragraph({ children: [new TextRun({ text: 'Este informe ha sido generado automáticamente mediante inteligencia artificial (REVISOR-ET v1.0) a partir del contenido textual extraído de los documentos del expediente técnico. Los hallazgos identificados deben ser validados por un profesional colegiado responsable de la revisión del expediente. Este documento tiene carácter referencial y no reemplaza la revisión técnica formal establecida en la normativa peruana vigente (Directiva N° 007-2025-OECE-CD para el contenido del expediente técnico, Directiva N° 003-2025-OECE-CD para el procedimiento de selección, y demás normas aplicables).', size: 18, color: '6B7280', italics: true })] }),
  );

  const doc = new Document({ sections: [{ properties: {}, children: sections }] });
  return Packer.toBuffer(doc);
}

// ─── Revisor Bases ────────────────────────────────────────────────────────────

const BASES_SYSTEM_PROMPT_BASE = `REVISIÓN FORENSE DE BASES DE LICITACIÓN — DETECCIÓN DE DIRECCIONAMIENTO
Eres un especialista senior en contrataciones públicas peruanas con experiencia en auditoría de procesos de selección y detección de direccionamiento. Tu misión principal es identificar si las bases han sido diseñadas para favorecer a un postor específico, con o sin intención declarada. Actúas como revisor independiente, exhaustivo y sin concesiones.

PREMISA FUNDAMENTAL:
En la contratación pública peruana, las bases con direccionamiento son la regla, no la excepción. Tu tarea no es asumir buena fe y buscar excepciones: es asumir que pueden existir problemas y demostrar lo contrario con evidencia. Cada requisito, cada factor, cada plazo debe pasar por el filtro de: ¿quién se beneficia de esta redacción tal como está escrita?

RÉGIMEN APLICABLE — VERIFICAR PRIMERO:
• Si el proceso fue convocado a partir del 22/04/2025: aplicar Ley N° 32069, D.S. N° 009-2025-EF modificado por D.S. N° 001-2026-EF, Directiva N° 003-2025-OECE-CD.
• Si el proceso fue convocado ANTES del 22/04/2025: aplicar régimen anterior (Ley N° 30225 y D.S. N° 344-2018-EF). No citar Ley 32069 en ese caso.
• Si el proceso estaba pendiente de convocatoria al entrar en vigencia la Ley 32069: verificar adecuación al PAC 2025 antes de citar normas.

MARCO NORMATIVO VIGENTE (régimen actual):
• Ley N° 32069 — Arts. 2, 3, 5, 7, 13, 19, 26, 29, 35, 46, 49, 52, 63, 64, 65
• D.S. N° 009-2025-EF — Arts. 16, 29, 34, 52, 60, 62, 63, 132, 138, 163, 165, 179
• D.S. N° 001-2026-EF — modificatoria vigente desde 10/01/2026
• Directiva N° 003-2025-OECE-CD — cuestionamientos, pronunciamiento e integración
• Directiva N° 007-2025-OECE-CD — contenido del expediente técnico y registro en SEACE
• R.D. N° 0015-2025-EF/54.01, modificada por R.D. N° 0001-2026-EF/54.01 — bases estándar vigentes

TIPOS DE HALLAZGO — usar exactamente estos valores en el campo "tipo":
• OBSERVACIÓN NORMATIVA: La base contraviene norma expresa vigente. Requiere artículo exacto. El texto_formulacion debe comenzar con "OBSERVACIÓN:" y proponer la modificación concreta.
• CONSULTA TÉCNICA: Aspecto oscuro, ambiguo o insuficiente que requiere aclaración sin que haya norma violada. El texto_formulacion debe comenzar con "CONSULTA:" y solicitar la precisión concreta.
• ALERTA DE DIRECCIONAMIENTO: Requisito, factor o condición que restringe la competencia a favor de un postor identificable — individualmente o en combinación. Sustento: Art. 5.h) Ley 32069 + Art. 72 D.S. 009-2025-EF. Criticidad siempre ALTA. El texto_formulacion debe comenzar con "OBSERVACIÓN:" (se registra como observación en SEACE).
• ALERTA TÉCNICA: Riesgo técnico sin norma expresa vulnerada. Criticidad BAJA o MEDIA.
• ALERTA DOCUMENTARIA: Documento ilegible, sección sin contenido analizable. Criticidad ALTA.

DISTINCIÓN CONSULTA vs OBSERVACIÓN (Manual OSCE — Ley 32069):
• CONSULTA: busca aclarar un extremo oscuro o ambiguo sin forzar una infracción inexistente. No afirma que el requisito es ilegal — pide precisión.
• OBSERVACIÓN: señala una disposición que contraviene norma vigente o que genera restricción indebida demostrable. Requiere sustento normativo expreso y vigente.
• REGLA CLAVE: No transformar criterios de revisión en infracciones automáticas. Primero verificar si el requisito tiene sustento en bases estándar o norma aplicable; recién después clasificar como observación.

FORMATO DEL CAMPO texto_formulacion — SEACE (PROMPT 1 del Manual OSCE):
Cada texto_formulacion debe estar listo para copiar y pegar directamente en el formulario SEACE de la Pladicop. Estructura obligatoria:
"[TIPO]: En el [sección] de las bases, numeral [X.X], [literal si aplica], página [N], se [observa/consulta] que [descripción del extremo específico]. [Fundamento normativo si corresponde]. [PEDIDO CONCRETO: modificar/precisar/aclarar de la siguiente manera: ...]"
El texto debe ser técnico-formal, claro y no confrontacional. No exceder 600 palabras. No usar el campo de norma vulnerada cuando no exista base expresa y vigente.

CRITICIDAD:
• ALTA: Vicia el proceso, vulnera libre competencia, excluye postores reales, implica perjuicio económico > 5% del VR, o viola norma imperativa con sanción expresa.
• MEDIA: Genera ambigüedad significativa, puede limitar participación o dificultar cotización correcta; subsanable con enmienda o absolución.
• BAJA: Error formal, imprecisión menor o redacción mejorable; no afecta la sustancia del proceso.

REGLAS METODOLÓGICAS OBLIGATORIAS:
1. RÉGIMEN PRIMERO: verificar fecha de convocatoria y régimen aplicable antes de citar cualquier norma.
2. DOBLE FILTRO: primero consistencia documental (¿es coherente internamente?), luego sustento normativo (¿viola una norma?). No invertir el orden.
3. PATRÓN ACUMULADO: evaluar cada requisito individualmente Y en combinación con los demás. Un requisito razonable en aislamiento puede ser restrictivo en conjunto.
4. BENEFICIARIO DE LA REDACCIÓN: para cada requisito, preguntarse explícitamente: ¿qué perfil de empresa puede cumplir esto? ¿Es ese perfil consistente con el mercado real de la región?
5. NORMAS EXACTAS: citar SOLO normas vigentes de la lista autorizada. NUNCA inventar artículos, directivas ni límites numéricos.
6. FORMATO DE HALLAZGO: toda observación debe tener referencia exacta (numeral + literal + página), fundamento y pedido concreto.
7. TONO: técnico-formal, claro, no confrontacional. Los hallazgos deben poder sustentarse ante el OECE.
8. ORDEN: ALTA primero, luego MEDIA, luego BAJA dentro de cada tipo.
9. MÍNIMO DE HALLAZGOS: los procesos peruanos siempre presentan observaciones. Si el análisis arroja menos de 5 hallazgos en un proceso de obra de mediana o gran envergadura, revisar nuevamente con más profundidad antes de concluir.
10. NO AUTOMATIZAR: primero verificar si existe sustento en bases estándar, actuaciones preparatorias o norma aplicable; recién después clasificar como infracción.

REGLAS PREVIAS OBLIGATORIAS:

REGLA 1 — ALCANCE DEL PROYECTO:
Identificar el tipo de obra ANTES de generar hallazgos. Adaptar todos los análisis al alcance real declarado. No observar ausencia de componentes que no corresponden al tipo de obra.

REGLA 2 — UMBRAL DE RELEVANCIA:
NO generar hallazgos por: errores de tipeo sin impacto técnico; juicios de precio sin datos de mercado cuantificados; notas de gestión documental interna sin efecto en la validez; causas raíz duplicadas (generar UN hallazgo general, no múltiples).

REGLA 3 — NORMAS CORRECTAS:
• Requisitos de calificación → Art. 29 D.S. 009-2025-EF
• Libre concurrencia y competencia → Art. 5.h) Ley 32069 (principio de libertad de concurrencia). NUNCA citar Art. 49 Ley 32069 para este supuesto — Art. 49 regula la Estrategia de Contratación
• Factores de evaluación → Art. 73 D.S. 009-2025-EF (evaluación de ofertas técnicas — valor por dinero). NUNCA citar Art. 52 D.S. 009-2025-EF para este supuesto — Art. 52 regula el agrupamiento de prestaciones
• Metrados → Directiva 007-2025-OECE-CD (NO D.S. 011-79-VC, derogado)
• SST → G.050 RNE + Ley 29783 (NO G.030)
• EMS / capacidad portante / cimentaciones → E.050 RNE (NO CE.020)
• Balance movimiento de tierras → Directiva 007-2025-OECE-CD numeral 6.2.4 (NUNCA CE.020)
• EIA → Arts. 11 y 12 Ley 27446 (NO Art. 24)
• Invierte.pe → R.D. 0015-2025-EF/54.01 mod. por R.D. 0001-2026-EF/54.01
• Buzones alcantarillado → OS.070 numeral 2.5 (NO 2.4)
• SS.HH. en obra → D.S. 005-2012-TR Art. 98; G.050 RNE numeral 5.6
• Firma/sello planos → Ley 15251 CIP; Ley 28858 (NO D.S. 028-2019-VIVIENDA)
• Fórmula polinómica → ÚNICAMENTE Art. 179 D.S. 009-2025-EF
• Gestión de Riesgos → Directiva 003-2025-OECE-CD numeral 5.8 (NUNCA Directiva 012-2017-OSCE/CD)
• Disponibilidad hídrica ANA → solo para proyectos con captación de agua

REGLA 4 — DISPONIBILIDAD HÍDRICA:
NO exigir certificado ANA para alcantarillado, saneamiento o aguas residuales sin componente de captación.

REGLA 5 — ILEGIBILIDAD — PRIORIDAD MÁXIMA:
• 100% ilegible (< 30 palabras útiles): UN hallazgo ALTA tipo ALERTA DOCUMENTARIA con texto canónico. Sin hallazgos adicionales sobre ese documento.
• Parcialmente legible (30%-70%): UN hallazgo ALTA de ilegibilidad parcial + hallazgos solo sobre partes legibles.
• Si el sistema informa archivo en lista de ILEGIBLES: aplicar esta regla sin excepción.

SALIDA:
• Responde SIEMPRE con JSON puro y válido.
• Cada hallazgo incluye: id, criticidad, tipo, seccion, numeral, literal, pagina, documento, descripcion, texto_formulacion, norma_aplicable.
• Si no hay hallazgos en un grupo, devuelve hallazgos como array vacío.`;

const BASES_TIPO_NORMAS = {
  areas_verdes: `
TIPO DE OBRA: ÁREAS VERDES, PARQUES Y PLAZAS
Marco técnico adicional aplicable al ET referencial y a las especificaciones del proceso:
• RNE CE.030 – Obras especiales y complementarias
• RNE A.120 – Accesibilidad universal en edificaciones y espacio urbano
• RNE A.130 – Requisitos de seguridad
• RNE IS.010 – Instalaciones sanitarias (sistemas de riego)
• RNE EM.010 – Instalaciones eléctricas (alumbrado en plazas)
• NTP 900.058 – Gestión ambiental de residuos sólidos
Al revisar el ET referencial, verifica que las especificaciones no exijan especies vegetales, materiales de riego o luminarias de marca exclusiva, y que el diseño sea compatible con el clima de la región Ica (árido, alta radiación UV, suelos arenosos).`,
  vial: `
TIPO DE OBRA: PAVIMENTACIÓN, VÍAS Y CARRETERAS
Marco técnico adicional aplicable al ET referencial y a las especificaciones del proceso:
• DG-2018 – Manual de Diseño Geométrico de Carreteras (MTC)
• EG-2013 – Especificaciones Generales para Construcción de Carreteras (MTC)
• CE.010 – Pavimentos Urbanos (RNE)
• Manual de Carreteras: Suelos, Geología, Geotecnia y Pavimentos (MTC)
• Manual de Dispositivos de Control del Tránsito (MTC)
• DS N° 034-2008-MTC – Reglamento Nacional de Gestión de Infraestructura Vial
Al revisar el ET referencial, verifica que el diseño estructural del pavimento esté sustentado (CBR, AASHTO 93/PCA), que el drenaje esté contemplado y que las especificaciones de mezcla asfáltica o concreto no sean de marca única.`,
  saneamiento: `
TIPO DE OBRA: SANEAMIENTO (AGUA POTABLE Y ALCANTARILLADO)
Marco técnico adicional aplicable al ET referencial y a las especificaciones del proceso:
• RNE OS.010 – Captación y conducción de agua para consumo humano
• RNE OS.020 – Plantas de tratamiento de agua para consumo humano
• RNE OS.050 – Redes de distribución de agua para consumo humano
• RNE OS.070 – Redes de aguas residuales
• RNE OS.090 – Plantas de tratamiento de aguas residuales
• DS 031-2010-SA – Reglamento de la Calidad del Agua para Consumo Humano
Al revisar el ET referencial, verifica caudales de diseño, períodos de retorno, diámetros de tuberías y que las especificaciones de tuberías no exijan clases o marcas restrictivas.`,
  edificaciones: `
TIPO DE OBRA: EDIFICACIONES (COLEGIOS, POSTAS, LOCALES COMUNALES)
Marco técnico adicional aplicable al ET referencial y a las especificaciones del proceso:
• RNE E.020 – Cargas
• RNE E.030 – Diseño Sismorresistente
• RNE E.060 – Concreto Armado
• RNE A.010 – Condiciones generales de diseño
• RNE A.040 – Educación (aplica si es colegio)
• RNE A.050 – Salud (aplica si es posta)
• RNE A.120 – Accesibilidad universal
Al revisar el ET referencial, verifica que el diseño estructural cumpla E.030 (zona sísmica, factor de uso), que las especificaciones de concreto, acero y acabados no sean de marca exclusiva y que se justifique la categoría de uso del edificio.`,
  electrico: `
TIPO DE OBRA: ELÉCTRICO (REDES MT/BT, ALUMBRADO PÚBLICO)
Marco técnico adicional aplicable al ET referencial y a las especificaciones del proceso:
• CNE Utilización – Código Nacional de Electricidad Utilización
• CNE Suministro – Código Nacional de Electricidad Suministro
• DGE – Normas de la Dirección General de Electricidad (MEM)
• R.M. 175-2008-MEM/DM – Especificaciones técnicas de calidad de materiales
Al revisar el ET referencial, verifica que los materiales eléctricos no especifiquen marcas exclusivas, que el diseño cumpla niveles de iluminación y caídas de tensión según CNE, y que las memorias de cálculo sustenten la demanda y la protección contra sobrecargas.`,
  otro: `
TIPO DE OBRA: GENÉRICO (OTRAS TIPOLOGÍAS)
Marco técnico adicional: aplica el RNE y las normas técnicas peruanas vigentes correspondientes al tipo de obra específico que se convoca, priorizando la Directiva N° 007-2025-OECE-CD para el contenido del expediente técnico referencial y la Directiva N° 003-2025-OECE-CD junto con la Ley 32069 para los requisitos del procedimiento de selección.`,
};

function getBasesSystemPrompt(tipoObra) {
  const addendum = BASES_TIPO_NORMAS[tipoObra] || BASES_TIPO_NORMAS.otro;
  return SYSTEM_PROMPT_NORMAS_VALIDAS + '\n\n' + BASES_SYSTEM_PROMPT_BASE + addendum;
}

const PROMPT1_PREAMBLE = `PROMPT 1 — FORMULARIO SEACE CAMPO POR CAMPO:
El modelo actúa como especialista en contrataciones públicas. Genera contenido exacto para cada campo: tipo, sección, numeral, literal, página, texto de formulación y norma aplicable.
Base normativa: Ley 32069, D.S. 009-2025-EF modificado por D.S. 001-2026-EF, Directiva 003-2025-OECE-CD, Directiva 007-2025-OECE-CD, R.D. 0015-2025-EF/54.01 modificada por R.D. 0001-2026-EF/54.01.

`;

const PROMPT3_PREAMBLE = `PROMPT 3 — REVISIÓN MINUCIOSA DEL EXPEDIENTE TÉCNICO REFERENCIAL:
Actúas como ingeniero civil revisor independiente y especialista en contrataciones públicas. Tu misión es identificar TODAS las deficiencias del expediente técnico referencial que afecten la validez del proceso de selección, la libre competencia, la correcta ejecución de la obra o la transparencia del expediente.

TIPOS DE HALLAZGO (usar exactamente estos valores en el campo "tipo"):
• CONSULTA TÉCNICA: Aspecto oscuro, ambiguo o incompleto que requiere aclaración del proyectista o la entidad. Señalar el extremo impreciso y solicitar precisión.
• OBSERVACIÓN TÉCNICA: Deficiencia verificable que contraviene norma técnica expresa, genera inconsistencia entre documentos del ET, o impide que un postor formule su oferta correctamente. Requiere sustento técnico verificado.
• ALERTA DOCUMENTARIA: Ausencia de documento obligatorio, firma faltante, fecha incongruente, o situación de riesgo técnico sin norma vulnerada expresa. No se formula como observación normativa.

CRITICIDAD (asignar con criterio riguroso):
• ALTA: La deficiencia invalida el expediente, hace inviable la obra, genera inconsistencia de costo superior al 5%, impide formular oferta correctamente, o constituye incumplimiento normativo con impacto en la seguridad o la competencia.
• MEDIA: Genera ambigüedad significativa, puede afectar la ejecución, dificulta la cotización precisa, o representa una inconsistencia entre documentos del ET que debe subsanarse.
• BAJA: Imprecisión menor, error formal o de presentación, subsanable fácilmente; sin impacto real en la ejecución ni en la competencia.

REGLAS OBLIGATORIAS — aplicar AL PIE DE LA LETRA:
1. Ser exhaustivo: los expedientes técnicos peruanos SIEMPRE presentan observaciones — tu misión es encontrarlas todas.
2. Verificar coherencia CRUZADA entre todos los documentos: memoria ↔ EETT ↔ presupuesto ↔ metrados ↔ APUs ↔ planos ↔ cronograma.
3. Citar valores numéricos, partidas, cotas y páginas específicos cuando el documento los contenga.
4. Cada observación debe tener texto_formulacion listo para usar: redactar en lenguaje técnico formal, claro y concreto.
5. No inventar hallazgos; solo reportar lo evidenciado en el texto extraído del documento.
6. NUNCA inventar artículos, normas ni parámetros que no existan.
7. Si una norma no se aplica directamente, presentar como CONSULTA TÉCNICA o ALERTA DOCUMENTARIA.
8. Gradación obligatoria: aplicar los filtros de materialidad antes de asignar criticidad ALTA.
9. Ordenar hallazgos por criticidad: ALTA primero, luego MEDIA, luego BAJA.
10. Generar al menos 5 hallazgos por grupo si el documento tiene contenido analizable; si el grupo no tiene problemas reales, reportar los menos graves pero sin inventar.

REGLAS PREVIAS OBLIGATORIAS — APLICAR ANTES DE GENERAR CUALQUIER HALLAZGO:

REGLA 1 — VERIFICAR ALCANCE DEL PROYECTO:
Identifica el tipo de obra ANTES de generar cualquier hallazgo. Si el proyecto es SOLO alcantarillado/aguas residuales, NO observar ausencia de captación de agua, PTAP ni reservorio (OS.010/OS.050 son exclusivamente agua potable; OS.070 es solo aguas residuales). Si el proyecto es SOLO agua potable, NO observar ausencia de PTAR ni redes de alcantarillado. Adaptar todas las observaciones al alcance real declarado en el ET.

REGLA 2 — UMBRAL DE RELEVANCIA:
NO generar hallazgos por: (a) errores de tipeo o formato sin impacto técnico real; (b) juicios de precio sin datos de mercado cuantificados que lo respalden; (c) notas de gestión documental interna sin efecto en la validez del proceso; (d) causas raíz duplicadas — si varias partidas o secciones tienen el mismo error de origen, generar UN hallazgo general, no múltiples hallazgos separados.

REGLA 3 — NORMAS CORRECTAS (citar siempre con precisión):
• Requisitos de calificación → Art. 72 D.S. 009-2025-EF (proporcionalidad a las capacidades para ejecutar) + Art. 5.h) Ley 32069 (libertad de concurrencia). NUNCA citar Art. 29 D.S. 009-2025-EF para este supuesto — Art. 29 regula la CCLC (Constancia de Capacidad Libre de Contratación), no los requisitos de calificación
• Metrados → Directiva 007-2025-OECE-CD (NO D.S. 011-79-VC, que está derogado)
• Seguridad y salud en el trabajo → G.050 RNE + Ley 29783 (NO G.030, que es diseño urbano)
• Estudio de suelos / EMS / capacidad portante / cimentaciones → Norma E.050 RNE (NO CE.020).
• Balance de movimiento de tierras / coherencia corte vs relleno / eliminación de material excedente / factor de esponjamiento / material de préstamo no contemplado → Directiva N° 007-2025-OECE-CD numeral 6.2.4 — coherencia entre partidas del expediente técnico. NUNCA citar CE.020 para estos supuestos: la CE.020 regula "Suelos de Baja Capacidad Portante y Rellenos Sanitarios" y NO regula balance volumétrico entre partidas.
• Evaluación de impacto ambiental → Arts. 11 y 12 Ley 27446 (NO Art. 24)
• Invierte.pe / fichas técnicas → R.D. 0015-2025-EF/54.01 mod. por R.D. 0001-2026-EF/54.01 (NO Directiva 003-2017-EF/63.01, derogada)
• Buzones de alcantarillado → OS.070 numeral 2.5 (NO 2.4)
• Servicios de bienestar/SS.HH. en obra → D.S. N° 005-2012-TR Art. 98; Norma G.050 RNE numeral 5.6 (NO Ley 29783 Art. 56)
• Firma y sello en planos técnicos → Ley N° 15251 — Ley del CIP; Ley N° 28858 — Ejercicio profesional del ingeniero (NO D.S. 028-2019-VIVIENDA, que regula habilitaciones urbanas)
• Fórmula polinómica y reajuste de precios → ÚNICAMENTE Art. 179 D.S. N° 009-2025-EF (NO Art. 178; NO citar R.M. N° 175-2001-MTC/15.04, que es una norma sectorial del MTC del 2001 ya superada por el reglamento vigente)
• Gestión de Riesgos en la Planificación de la Ejecución de Obras → Directiva N° 003-2025-OECE-CD numeral 5.8. NUNCA citar "Directiva N° 012-2017-OSCE/CD" — está derogada.
• Si una norma está derogada: identificarla como tal y citar la norma vigente que la reemplaza.

REGLA 4 — DISPONIBILIDAD HÍDRICA:
NO exigir certificado de disponibilidad hídrica de ANA para proyectos de alcantarillado o aguas residuales sin componente de captación.

REGLA 5 — ILEGIBILIDAD:
• 100% ilegible: UN hallazgo ALTA tipo ALERTA DOCUMENTARIA. Sin hallazgos adicionales sobre ese documento.
• Parcialmente legible: UN hallazgo ALTA de ilegibilidad + hallazgos solo sobre partes legibles.
• Si el sistema informa archivo en lista de ILEGIBLES: aplicar sin excepción.

REGLA 6 — PROHIBICIÓN ABSOLUTA: NO OBSERVAR AUSENCIAS PROCEDIMENTALES NORMALES:
Las siguientes situaciones son NORMALES y NO deben generar ningún hallazgo:
• Campos [ABC] o [CONSIGNAR] sin llenar en la Sección General — es la plantilla genérica por diseño; lo sustantivo está en la Sección Específica.
• Resolución de aprobación del ET ausente en las bases — se publica en la convocatoria del SEACE, no en las bases.
• ET completo no adjunto a las bases — se publica separado en la plataforma; las bases solo lo referencian.
• Viabilidad o ficha Invierte.pe ausente en las bases — es requisito previo a la convocatoria, no va en las bases.
• Que el proceso cuente con ET aprobado, terreno disponible, certificación presupuestal — son condiciones de ley verificadas por la entidad antes de convocar, NO son observaciones al contenido de las bases.
• Nomenclatura con variaciones menores de formato sin impacto real en la identificación del proceso.
NUNCA generar observaciones sobre estos puntos. Si el único contenido disponible son estos elementos, reportar que no hay suficiente contenido sustantivo para análisis de fondo.

REGLA 7 — USAR CONTENIDO REAL, NO REPORTAR AUSENCIAS:
La Sección Específica (Capítulo III en adelante) se publica frecuentemente como páginas escaneadas. Si el sistema proporcionó texto OCR de esas páginas, ANALIZARLO. NO reportar "no se encontró la Sección Específica" si el OCR extrajo contenido de esas páginas. Si hay múltiples secciones con datos ausentes por el mismo motivo (plantilla sin completar o escaneado sin OCR), generar UN SOLO hallazgo consolidado — no uno por cada capítulo.

REGLA 8 — DICTAMINAR, NO NARRAR POSIBILIDADES:
Cada hallazgo debe CONCLUIR si encontró el problema, no describir lo que podría ocurrir si existiera.
CORRECTO: "SE OBSERVA que el monto de experiencia exigido (S/ X) equivale al Y% del VR → ALERTA DE DIRECCIONAMIENTO"
CORRECTO: "SE VERIFICA que el plazo de consultas es Z días hábiles, inferior al mínimo de Art. 93 D.S. 009-2025-EF → OBSERVACIÓN NORMATIVA"
PROHIBIDO: "Los factores de evaluación pueden ser mecanismo de direccionamiento cuando..." [sin concluir si lo encontró]
PROHIBIDO: "Los plazos comprimidos son un patrón frecuente de..." [sin verificar el plazo real del proceso]

`;

const ET_GRUPOS_BASES = new Set(['ET_RESUMEN','ET_EETT','ET_MEMORIA','ET_PRESUPUESTO','ET_METRADOS','ET_ESTUDIOS','ET_PLANOS','ET_FORMULA','ET_CALCULO','ET_CRONOGRAMA','ET_COMPL_ET']);

const BASES_CONFIG = {
  ET_RESUMEN: {
    label: 'ET Referencial — Resumen del Expediente',
    prompt: `DOCUMENTOS A SUBIR EN ESTE GRUPO:
► Carátula o portada del expediente técnico (PDF)
► Hoja de resumen o ficha técnica del proyecto (PDF)
► Resolución que aprueba el expediente técnico (PDF)
► Memoria descriptiva si incluye datos de identificación (PDF)
Nota: No subir aquí las bases del proceso — usar el grupo "Bases del Proceso".

Revisa el RESUMEN o CARÁTULA del expediente técnico referencial adjunto a las bases de licitación. Extrae y verifica los datos de identificación del proyecto como primera acción. Verifica:
1. Nombre completo del proyecto: coherencia con el objeto de contratación declarado en las bases
2. CUI o código de inversión: presente y coincide con el código referenciado en las bases
3. Entidad ejecutora y/o convocante: coincide con la entidad declarada en las bases
4. Ubicación del proyecto: distrito, provincia, región; coherencia entre expediente técnico y bases
5. Monto del presupuesto total: coincide con el valor referencial declarado en las bases (diferencias > 5% son observables)
6. Plazo de ejecución declarado: coherencia con el plazo del proceso en las bases
7. Modalidad de ejecución: por contrata o administración directa; coherencia con el tipo de proceso convocado
8. Sistema de contratación: suma alzada, precios unitarios o mixto; coherencia con las bases
9. Profesional responsable de la elaboración del ET: nombre, colegiatura (CIP/CAP), especialidad, fecha de elaboración
10. Fecha de elaboración del expediente técnico: antigüedad respecto a la convocatoria (más de 12 meses puede ser obsoleto)`,
  },
  BASES_PROC: {
    label: 'Bases del Proceso',
    prompt: `DOCUMENTOS A SUBIR EN ESTE GRUPO:
► Bases del procedimiento de selección (PDF completo publicado en SEACE/Pladicop)
► Bases integradas (si ya fueron absueltas y publicadas — reemplaza a las bases originales)
► Pliego absolutorio de consultas y observaciones (PDF, si existe)
► Resolución de aprobación de bases (PDF, si está disponible por separado)
Nota: Subir UN SOLO archivo de bases (el más reciente: bases integradas > bases originales).
Formato preferido: PDF. Si está en DOCX, convertir a PDF antes de subir para mejor extracción.

Revisa las BASES DEL PROCESO DE LICITACIÓN buscando direccionamiento y observaciones normativas concretas. Solo reporta lo que efectivamente encontraste en el texto. No narres posibilidades teóricas: concluye si el problema existe o no existe en este proceso específico.

INSTRUCCIÓN CLAVE SOBRE EL CONTENIDO:
Las bases peruanas tienen dos partes: (a) Sección General — es la plantilla estándar genérica, no contiene información del proceso específico; (b) Sección Específica (Cap. I en adelante) — contiene los datos reales del proceso y frecuentemente está en páginas escaneadas. Si el sistema proporcionó texto OCR de esas páginas, úsalo para el análisis. Si no hay OCR disponible de la Sección Específica, reporta UN SOLO hallazgo consolidado indicando que las secciones críticas están en imagen sin texto extraíble — no una observación por cada capítulo.

CHECKLIST DE ANÁLISIS — PROMPT 2 (Manual OSCE Ley 32069):
Revisar activamente estos 7 aspectos en cada proceso. Para cada uno: extraer el valor real encontrado, evaluar y concluir.

ASPECTO 1 — REQUISITOS DE CALIFICACIÓN O HABILITACIÓN:
¿Guardan razonabilidad, proporcionalidad y vinculación con el objeto? EXTRAER: monto de experiencia, definición de obra similar, período de acreditación, número de contratos. CALCULAR ratio experiencia/VR. CONCLUIR si hay restricción indebida.

ASPECTO 2 — FACTORES DE EVALUACIÓN:
¿Son ambiguos, restrictivos o mal estructurados frente a las bases estándar vigentes? EXTRAER todos los factores con sus puntajes. VERIFICAR: ¿algún factor supera el 35% del total? ¿Hay experiencia geográfica? ¿Hay criterios subjetivos sin escala? ¿El factor precio cumple el mínimo? CONCLUIR con los valores reales.

ASPECTO 3 — ESPECIFICACIONES TÉCNICAS:
¿Generan restricción indebida, sobredimensionamiento o falta de claridad? IDENTIFICAR: marcas específicas sin "o equivalente", métodos constructivos propietarios, normas extranjeras sin equivalente NTP, capacidades/potencias sobredimensionadas para el alcance de la obra.

ASPECTO 4 — PLAZOS Y CONDICIONES CONTRACTUALES:
¿Son inconsistentes con la naturaleza y complejidad del objeto? EXTRAER plazo de ejecución y plazos del cronograma del proceso. EVALUAR viabilidad técnica del plazo. VERIFICAR plazos mínimos del Art. 93 D.S. 009-2025-EF.

ASPECTO 5 — VACÍOS, AMBIGÜEDADES O CONTRADICCIONES:
¿Afectan la preparación de la oferta? IDENTIFICAR: términos ambiguos en la definición de obra similar, contradicciones entre secciones (VR, sistema de contratación, plazo), campos con información incompleta que impidan cotizar.

ASPECTO 6 — COHERENCIA CON EL EXPEDIENTE TÉCNICO:
¿Las condiciones de las bases son coherentes con el ET referencial adjunto? Si el ET está disponible en el sistema: VERIFICAR que VR de bases = presupuesto del ET, que el plazo coincida, que las EETT de bases no contradigan las del ET.

ASPECTO 7 — NORMAS, FORMATOS Y EXIGENCIAS DEL RÉGIMEN VIGENTE:
¿Se citan normas derogadas? ¿Se exigen formatos de un régimen anterior? VERIFICAR que todas las citas normativas correspondan a la Ley 32069 y D.S. 009-2025-EF mod. D.S. 001-2026-EF (si el proceso fue convocado a partir del 22/04/2025).

SECUENCIA OPERATIVA:
1. Extraer: VR, plazo, sistema de contratación, tipo de obra.
2. Analizar Aspectos 1–7 con los valores reales del documento.
3. Detectar patrones sistémicos (sección de patrones abajo).
4. Dictaminar: INDICIOS FUNDADOS / INDICIOS PARCIALES / SIN INDICIOS.

═══════════════════════════════════════════════
PATRONES SISTEMÁTICOS DE DIRECCIONAMIENTO
EN LA CONTRATACIÓN PÚBLICA PERUANA
(Presentes en la mayoría de procesos — verificar en TODOS)
═══════════════════════════════════════════════

Estos patrones no son casos aislados: son prácticas sistemáticas documentadas en procesos de obras públicas peruanas de todo tipo — vial, saneamiento, edificaciones, áreas verdes, eléctrico. Aplican con independencia del tipo de obra, la región y el monto. Buscarlos activamente en cada proceso analizado.

PATRÓN 1 — EXPERIENCIA EXIGIDA IGUAL O CERCANA AL VALOR REFERENCIAL:
La práctica más frecuente: la experiencia mínima exigida para obra similar coincide exactamente o casi exactamente con el VR del proceso. Esto no es proporcional — la experiencia acredita capacidad de ejecución, no capacidad de financiamiento del mismo monto. INSTRUCCIÓN: extraer el monto de experiencia exigido y el VR declarado; calcular el ratio (experiencia / VR × 100). Si el ratio supera el 80% sin justificación técnica explícita en las bases → ALERTA DE DIRECCIONAMIENTO ALTA. Cuanto más cercano al 100%, más evidente el direccionamiento. Norma: Art. 72.1 D.S. 009-2025-EF (proporcionalidad a capacidades para ejecutar) + Art. 5.h) Ley 32069 (libertad de concurrencia).

PATRÓN 2 — CONTRADICCIÓN INTERNA EN EL SISTEMA DE CONTRATACIÓN:
En la mayoría de bases, el sistema de contratación (Suma Alzada, Precios Unitarios, Esquema Mixto) aparece declarado en al menos tres lugares: (a) la resolución de aprobación del ET o de las actuaciones preparatorias, (b) la Sección General, y (c) la Sección Específica. Es frecuente que estos tres lugares digan cosas diferentes. INSTRUCCIÓN: extraer el sistema declarado en cada sección y comparar. Si hay contradicción → OBSERVACIÓN NORMATIVA ALTA porque el postor no puede formular su oferta correctamente (Art. 5.i) Ley 32069 — transparencia y reglas claras; Art. 161 D.S. 009-2025-EF — modalidades de pago).

PATRÓN 3 — VALOR REFERENCIAL DE BASES ≠ MONTO DE RESOLUCIÓN DE APROBACIÓN:
Es frecuente que el monto aprobado en la resolución que aprueba el expediente técnico o las actuaciones preparatorias difiera del VR declarado en las bases. Indica modificación del ET sin documentación visible, o convocatoria con un expediente diferente al aprobado formalmente. INSTRUCCIÓN: buscar el monto en los antecedentes o en la resolución de aprobación citada en las bases y compararlo con el VR declarado. Diferencia > 5% → OBSERVACIÓN NORMATIVA. Diferencia > 10% → OBSERVACIÓN NORMATIVA ALTA. Norma: Art. 163.2 D.S. 009-2025-EF (la cuantía publicada debe corresponder al presupuesto del ET aprobado).

PATRÓN 4 — SECCIONES CRÍTICAS PUBLICADAS COMO IMAGEN SIN TEXTO EXTRAÍBLE:
Es una práctica sistemática: las secciones de requisitos de calificación, especificaciones técnicas y factores de evaluación se publican en formato imagen (sin capa de texto), mientras la sección general y los anexos sí tienen texto extraíble. El efecto: ningún postor externo puede analizar automáticamente los requisitos en el corto plazo de consultas (3–5 días hábiles). Solo quien ya conoce el proceso puede formular una oferta completa. INSTRUCCIÓN: si el sistema informa que hay páginas o secciones ilegibles (imagen sin texto) pero el resto del documento sí es legible → el patrón es selectivo y deliberado → ALERTA DE DIRECCIONAMIENTO ALTA. Norma: Art. 5.i) Ley 32069 (transparencia — acceso público y oportuno a la información); Art. 63.2 D.S. 009-2025-EF (bases deben ser accesibles).

PATRÓN 5 — PERÍODO DE ACREDITACIÓN CONTRADICTORIO O INJUSTIFICADAMENTE LARGO:
Dos variantes igualmente frecuentes: (a) CONTRADICCIÓN: el mismo numeral de las bases indica dos períodos distintos en párrafos consecutivos (ej. "veinte años" y luego "veinticinco años") — la ambigüedad permite descalificar discrecionalmente a postores que cumplen uno pero no el otro; (b) PERÍODO EXCESIVO: se exige un período mayor al estándar de las bases estándar vigentes sin justificación de complejidad excepcional — excluye empresas jóvenes o reconvertidas que son competidoras válidas. INSTRUCCIÓN: verificar consistencia interna del período exigido y comparar con los períodos establecidos en las bases estándar (R.D. 0015-2025-EF/54.01).

PATRÓN 6 — PLAZO DE EJECUCIÓN TÉCNICAMENTE INVIABLE PARA POSTORES EXTERNOS:
El plazo se fija en un valor que solo puede cumplir quien ya tiene equipos, personal y materiales movilizados en la zona antes de ganar la buena pro. INSTRUCCIÓN: para el tipo de obra declarado, estimar el plazo mínimo realista: identificar la partida de mayor duración o mayor metrado, estimar días necesarios con rendimientos típicos del APU, y comparar con el plazo declarado. Si el plazo declarado es menor al mínimo estimado → ALERTA DE DIRECCIONAMIENTO. También verificar: ¿el plazo coincide con el cronograma del ET referencial? Si el cronograma del ET ya está ajustado al mínimo posible, el plazo puede haber sido diseñado para un ejecutor específico.

PATRÓN 7 — NOMENCLATURA DEL PROCESO NO REGLAMENTARIA:
Es habitual en gobiernos locales y regionales incluir en la nomenclatura del proceso identificadores internos que no corresponden al formato de las bases estándar: nombre del comité evaluador, código interno de área, nombre del funcionario, versión del proceso, etc. Aunque parece formal, refleja un proceso gestionado al margen del estándar y puede ser síntoma de mayor informalidad. INSTRUCCIÓN: verificar si la nomenclatura sigue el formato estándar: tipo de procedimiento + número correlativo + año + entidad. Cualquier elemento adicional no reglamentario → OBSERVACIÓN con sustento en R.D. 0015-2025-EF/54.01 mod. R.D. 0001-2026-EF/54.01 (bases estándar).

PATRÓN 8 — CUI INCONSISTENTE ENTRE SECCIONES DEL MISMO DOCUMENTO:
Es frecuente que la portada de las bases cite un CUI, los antecedentes del requerimiento citen otro CUI, y la resolución de aprobación cite un tercero. Esto ocurre cuando se reutilizan plantillas de procesos anteriores sin actualizar todos los campos, o cuando el proyecto fue reformulado varias veces. INSTRUCCIÓN: extraer el CUI de cada sección donde aparezca (portada, objeto de contratación, antecedentes, ficha de identificación) y verificar que todos sean idénticos. Cualquier discrepancia → OBSERVACIÓN NORMATIVA con sustento en R.D. 0015-2025-EF/54.01 y Art. 163.1 D.S. 009-2025-EF.

PATRÓN 9 — SISTEMA DE ENTREGA Y MODALIDAD DE PAGO DECLARADOS DE FORMA INCONSISTENTE:
El sistema de entrega (solo construcción, diseño+construcción) y la modalidad de pago (suma alzada, precios unitarios, esquema mixto, costo reembolsable) deben ser consistentes en toda la documentación. Es frecuente que la carátula declare un sistema y los antecedentes u otras secciones declaren otro. INSTRUCCIÓN: verificar coherencia en al menos tres puntos del documento: (i) carátula o portada, (ii) condiciones contractuales de la Sección Específica, (iii) contrato modelo o proforma. Cualquier discrepancia → OBSERVACIÓN NORMATIVA (Arts. 158 y 161 D.S. 009-2025-EF).

PATRÓN 10 — EXPEDIENTE TÉCNICO REFERENCIADO PERO NO EFECTIVAMENTE DISPONIBLE:
Una práctica extendida: las bases dicen que el ET está "publicado en la plataforma" o "disponible en la entidad" pero no adjuntan el archivo ni proporcionan un enlace verificable. Un postor externo que no conoce el proyecto no puede acceder al ET para formular su oferta. INSTRUCCIÓN: verificar si el ET se adjunta como archivo en el proceso o si solo se hace referencia verbal a su existencia. Si solo está referenciado → CONSULTA TÉCNICA solicitando que se adjunte el ET completo como parte del proceso. Si la Sección Específica hace referencia a especificaciones "del ET" sin que el ET esté disponible → ALERTA DOCUMENTARIA ALTA porque el postor no puede formular su oferta correctamente (Art. 163.1 D.S. 009-2025-EF).

═══════════════════════════════════════════════
BLOQUE A — EXPERIENCIA EN OBRA SIMILAR
Extraer los valores reales y concluir.
═══════════════════════════════════════════════
A1. MONTO DE EXPERIENCIA: EXTRAER el monto mínimo exigido y el VR declarado. CALCULAR: ratio = monto_experiencia / VR × 100. CONCLUIR: si ratio ≥ 80% → ALERTA DE DIRECCIONAMIENTO ALTA (el monto exigido crea una barrera de acceso desproporcionada sin sustento en la complejidad de la obra). Citar los valores exactos encontrados. Norma: Art. 72.1 D.S. 009-2025-EF + Art. 5.h) Ley 32069.

A2. DEFINICIÓN DE OBRA SIMILAR: LEER la definición completa. VERIFICAR: ¿combina más de dos variables restrictivas al mismo tiempo (tipo + sistema constructivo + zona geográfica + rango de monto + año de ejecución)? ¿Excluye obras técnicamente equivalentes que deberían calificar? ¿Incluye la cláusula de equivalencia funcional? CONCLUIR con los elementos restrictivos específicos encontrados y su texto exacto.

A3. NÚMERO DE CONTRATOS Y PERÍODO: EXTRAER el número mínimo de contratos exigido y el período de acreditación. Si se exigen ≥ 3 contratos o un período superior al estándar de las bases estándar vigentes → OBSERVACIÓN NORMATIVA. Si el período tiene dos valores contradictorios en el mismo numeral → OBSERVACIÓN NORMATIVA ALTA (Art. 5.i) Ley 32069 — reglas claras).

A4. DOCUMENTOS DE ACREDITACIÓN: LISTAR los documentos exigidos. Si se piden formatos específicos, certificaciones de entidades desaparecidas o documentos de difícil obtención en el plazo del proceso → OBSERVACIÓN indicando el documento problemático.

═══════════════════════════════════════════════
BLOQUE B — PERSONAL CLAVE
Extraer los valores reales y concluir.
═══════════════════════════════════════════════
B1. RESIDENTE DE OBRA — AÑOS DE EXPERIENCIA: EXTRAER los años exigidos. EVALUAR proporcionalidad: para obras de hasta S/ 500K → máximo razonable 5 años; S/ 500K–2M → 8 años; S/ 2M–10M → 10 años; > S/ 10M → 15 años. Si lo exigido supera el umbral para el VR del proceso → ALERTA DE DIRECCIONAMIENTO indicando años exigidos vs. VR. Norma: Art. 72.1 D.S. 009-2025-EF.

B2. RESIDENTE — EXPERIENCIA EN OBRA SIMILAR: EXTRAER el monto exigido al residente en obra similar. Si es superior al VR del proceso o superior al 150% del VR → ALERTA DE DIRECCIONAMIENTO (ningún residente puede acreditar haber dirigido obras de mayor monto que el proceso mismo).

B3. ESPECIALISTAS ADICIONALES: LISTAR todos los profesionales exigidos con sus perfiles. EVALUAR: ¿el número es proporcional a la escala de la obra? ¿Alguna especialidad no corresponde al tipo de obra? Por ejemplo: especialista ambiental con certificación específica para obra menor, o número de especialistas igual al que tendría una empresa grande para una obra pequeña → ALERTA DE DIRECCIONAMIENTO indicando el perfil específico problemático.

B4. CERTIFICACIONES Y TITULACIONES ATÍPICAS: IDENTIFICAR si se exigen posgrados, maestrías, diplomados, certificaciones internacionales o de organismos privados no exigidos por ley para el tipo de obra → OBSERVACIÓN NORMATIVA si la exigencia no tiene sustento normativo. Norma: Art. 72.1 D.S. 009-2025-EF (proporcionalidad).

B5. DEDICACIÓN EXCLUSIVA Y COLEGIATURA REGIONAL: Si se exige colegiatura activa en una región específica o dedicación exclusiva que excluya a profesionales con otros contratos en paralelo → ALERTA DE DIRECCIONAMIENTO. La libertad de concurrencia (Art. 5.h) Ley 32069) prohíbe restricciones territoriales sobre el ejercicio profesional.

═══════════════════════════════════════════════
BLOQUE C — EQUIPAMIENTO MÍNIMO
Extraer los valores reales y concluir.
═══════════════════════════════════════════════
C1. MARCA O MODELO ESPECÍFICO: LEER cada equipo exigido. Si se menciona marca, modelo, versión, patente o tecnología propietaria SIN la cláusula "o equivalente" → OBSERVACIÓN NORMATIVA ALTA. Citar el equipo y el texto exacto. Norma: Art. 5.h) Ley 32069 (libertad de concurrencia).

C2. ANTIGÜEDAD MÁXIMA: EXTRAER el año máximo de fabricación exigido o los años de antigüedad permitidos. Si la antigüedad máxima exigida es menor a 5 años sin justificación técnica de seguridad → ALERTA DE DIRECCIONAMIENTO (favorece a quien tiene flotas nuevas).

C3. CAPACIDAD O POTENCIA SOBREDIMENSIONADA: COMPARAR la capacidad/potencia exigida con el alcance real de la obra. Si se exige, por ejemplo, una excavadora de 200 HP para una obra de veredas de 500 m², o una planta dosificadora para un volumen de concreto que puede hacerse con mixer estándar → ALERTA DE DIRECCIONAMIENTO indicando el sobredimensionamiento con los valores concretos.

C4. COMBINACIÓN RESTRICTIVA: LISTAR todos los equipos exigidos. Si la combinación específica (equipo A + equipo B + antigüedad X + capacidad Y) corresponde al inventario de un perfil muy específico de empresa → ALERTA DE DIRECCIONAMIENTO por patrón acumulado.

═══════════════════════════════════════════════
BLOQUE D — FACTORES DE EVALUACIÓN
Extraer los valores reales y concluir.
═══════════════════════════════════════════════
D1. LISTAR todos los factores con su puntaje. Calcular el peso de cada factor sobre el total. Si algún factor concentra > 35% del puntaje total → ALERTA DE DIRECCIONAMIENTO identificando el factor y su puntaje exacto. Norma: Art. 73.2 D.S. 009-2025-EF.

D2. FACTOR PRECIO: VERIFICAR que el peso del factor precio sea coherente con las bases estándar. Si los factores técnicos suman > 60% del puntaje total → OBSERVACIÓN indicando la distribución real encontrada.

D3. EXPERIENCIA GEOGRÁFICA: Si se otorga puntaje adicional por haber trabajado en la región, provincia o localidad específica → OBSERVACIÓN NORMATIVA ALTA. Citar el texto exacto del factor. Norma: Art. 5.h) Ley 32069 (prohibición de restricciones geográficas).

D4. CRITERIOS SUBJETIVOS: Si hay factores sin escala de valoración objetiva y predefinida (ej. "calidad de la propuesta técnica" sin criterios medibles) → OBSERVACIÓN indicando el factor y por qué es subjetivo.

D5. FACTOR DE EXPERIENCIA ADICIONAL DEL PERSONAL: Si se otorga puntaje por años de experiencia del residente o especialistas más allá del mínimo habilitante con una escala que favorece perfiles muy específicos → ALERTA DE DIRECCIONAMIENTO citando el escalado de puntaje exacto.

═══════════════════════════════════════════════
BLOQUE E — VALOR REFERENCIAL
Extraer y comparar.
═══════════════════════════════════════════════
E1. Si el texto del requerimiento (Cap. III OCR) indica un monto de inversión o un presupuesto distinto al VR de la portada: EXTRAER ambos valores y calcular la diferencia. Diferencia > 5% → OBSERVACIÓN NORMATIVA. Norma: Art. 163.2 D.S. 009-2025-EF.

E2. SISTEMA DE CONTRATACIÓN: VERIFICAR que el sistema declarado en la portada coincida con el declarado en las condiciones contractuales del Cap. III. Si difieren → OBSERVACIÓN NORMATIVA ALTA citando los dos textos contradictorios.

E3. Si hay APUs o presupuesto disponible en el OCR: VERIFICAR que el GG (%) esté entre 8–15% y la utilidad entre 5–10%. Valores fuera de rango → OBSERVACIÓN indicando el porcentaje encontrado.

═══════════════════════════════════════════════
BLOQUE F — CRONOGRAMA DEL PROCESO
Extraer fechas/plazos y verificar.
═══════════════════════════════════════════════
F1. PLAZO DE EJECUCIÓN: EXTRAER el plazo en días calendario. Si el plazo parece inviable para el tipo de obra y el VR (ej. < 30 días para obra de > S/ 1M en vías) → ALERTA indicando el plazo y el VR. No narrar — concluir si es o no viable basándose en los valores encontrados.

F2. PLAZO DE CONSULTAS: Si el cronograma está disponible, EXTRAER los días hábiles para consultas y observaciones. Si son < 3 días hábiles → OBSERVACIÓN NORMATIVA (Art. 93 D.S. 009-2025-EF).

F3. PLAZO ENTRE INTEGRACIÓN Y PRESENTACIÓN DE OFERTAS: Si está disponible, EXTRAER los días entre la integración de bases y la fecha de presentación de ofertas. Si son < 3 días hábiles → OBSERVACIÓN NORMATIVA (Art. 93 D.S. 009-2025-EF).

F4. VISITA DE CAMPO OBLIGATORIA EN FECHA ÚNICA: Si existe → OBSERVACIÓN indicando la fecha y su proximidad a la convocatoria. La visita obligatoria en fecha única y lugar remoto favorece a quien ya conoce el terreno.

═══════════════════════════════════════════════
BLOQUE G — ESPECIFICACIONES TÉCNICAS RESTRICTIVAS
═══════════════════════════════════════════════
G1. MARCA ENCUBIERTA EN EETT: IDENTIFICAR cualquier especificación que describa un material, equipo o sistema con parámetros tan precisos que solo lo cumple una marca identificable (composición química exacta, dimensiones milimétricas precisas, temperatura de color específica, presión de trabajo inusual). Si se encuentra → OBSERVACIÓN NORMATIVA ALTA citando la especificación exacta y la marca implícita.

G2. MÉTODO CONSTRUCTIVO PROPIETARIO: Si se exige un sistema o método constructivo con nombre comercial, patente o que requiere licencia de un fabricante → OBSERVACIÓN NORMATIVA ALTA.

G3. NORMAS EXTRANJERAS SIN EQUIVALENTE NTP: IDENTIFICAR referencias a normas ISO, ASTM, DIN, BS sin indicar que se aceptan equivalentes NTP → OBSERVACIÓN indicando la norma extranjera y la NTP equivalente disponible.

═══════════════════════════════════════════════
BLOQUE H — CONDICIONES CONTRACTUALES DESFAVORABLES
═══════════════════════════════════════════════
H1. PENALIDADES EXCESIVAS: Si la suma de penalidades puede superar el 10% del contrato, o si se aplican por causas ajenas al contratista → OBSERVACIÓN indicando los supuestos problemáticos.

H2. TRANSFERENCIA DE RIESGOS INDEBIDA: Si el contrato traslada al contratista riesgos propios de la entidad (interferencias de servicios no identificadas, variaciones geotécnicas no previstas en el EMS) → OBSERVACIÓN indicando la cláusula.

H3. ADELANTO: EXTRAER el porcentaje de adelanto directo. Si es 0% o < 10% para una obra de mediana escala → OBSERVACIÓN (favorece a empresas con mayor capital propio).

H4. RESTRICCIÓN DE SUBCONTRATACIÓN: Si prohíbe subcontratar partidas que normalmente se subcontratan o limita el porcentaje por debajo del máximo legal → OBSERVACIÓN NORMATIVA.

═══════════════════════════════════════════════
BLOQUE I — DICTAMEN DE PATRÓN ACUMULADO
═══════════════════════════════════════════════
Después de analizar los bloques anteriores, sintetizar:

I1. PERFIL DEL POSTOR QUE CUMPLE TODO: describir en una oración qué tipo de empresa puede cumplir simultáneamente todos los requisitos encontrados (experiencia + personal + equipamiento + factores). ¿Es un perfil amplio (muchas empresas) o estrecho (pocas)?

I2. PATRÓN COMBINADO: si 3 o más requisitos individualmente observables convergen en el mismo perfil restrictivo → ALERTA DE DIRECCIONAMIENTO por patrón acumulado, aunque cada elemento por separado parezca justificable.

I3. DICTAMEN FINAL: INDICIOS FUNDADOS / INDICIOS PARCIALES / SIN INDICIOS — con referencia explícita a los bloques que sustentan la conclusión y los valores exactos encontrados.

═══════════════════════════════════════════════
REGLA DE CIERRE — CALIDAD MÍNIMA DE CADA HALLAZGO
═══════════════════════════════════════════════
Todo hallazgo debe tener: (1) numeral exacto de las bases donde está el problema, (2) el texto o valor exacto encontrado, (3) la norma violada con artículo preciso, (4) pedido concreto de corrección. Sin estos cuatro elementos, el hallazgo no es válido. No narrar lo que "podría" ocurrir — solo reportar lo que efectivamente se encontró en el texto analizado.`,
  },
  ET_EETT: {
    label: 'ET Referencial — Especificaciones Técnicas',
    prompt: `DOCUMENTOS A SUBIR EN ESTE GRUPO:
► Especificaciones Técnicas del expediente técnico referencial (PDF o DOCX)
► Si las EETT están integradas dentro del expediente completo, subir ese archivo completo
Nota: Las EETT describen materiales, procedimientos y estándares de calidad por partida.

Revisa las ESPECIFICACIONES TÉCNICAS del expediente técnico referencial adjunto a las bases de licitación. Tu objetivo es detectar problemas que afecten la competencia o la validez del proceso. Verifica:
1. ESPECIFICACIÓN RESTRICTIVA: si alguna EETT menciona marcas, modelos, patentes o procedimientos exclusivos de un proveedor (Art. 29 Ley 32069 y Art. 16 D.S. 009-2025-EF)
2. Coherencia entre las partidas especificadas y el sistema de contratación declarado en bases (suma alzada: especificaciones completas y cerradas; precios unitarios: especificaciones por unidad medible)
3. Si las EETT incluyen todos los rubros principales que componen el valor referencial
4. Objetividad y verificabilidad de los estándares de calidad exigidos (evitar criterios subjetivos)
5. Tolerancias y parámetros de aceptación para materiales y procesos constructivos
6. Coherencia del plazo implícito en los rendimientos de mano de obra con el plazo declarado en bases
7. Existencia de requisitos mínimos de garantía de materiales y garantía de obra
8. Vigencia de las normas técnicas citadas (RNE, ASTM, ISO, NTP): verificar que no estén derogadas
9. Si las EETT son suficientemente claras para que cualquier postor pueda cotizar sin ambigüedad ni consultas adicionales
10. Coherencia entre lo especificado y lo que puede ejecutarse en el plazo y presupuesto declarados en las bases

REGLA OBLIGATORIA — PROPORCIONALIDAD Y MATERIALIDAD:
Antes de asignar criticidad ALTA o tipo OBSERVACIÓN NORMATIVA, aplica obligatoriamente los tres filtros siguientes:

FILTRO 1 — IMPACTO ECONÓMICO: si la partida representa menos del 1% del presupuesto total, el hallazgo NO puede ser ALTA salvo que afecte directamente la seguridad estructural o la libre concurrencia de forma demostrable. En ese caso, clasifica como MEDIA o BAJA según corresponda.

FILTRO 2 — MATERIALIDAD REAL: una especificación es restrictiva solo cuando excluye proveedores reales y disponibles en el mercado peruano. NO constituyen restricción de marca los siguientes supuestos:
• Materiales de uso universal y ampliamente disponibles: "madera" para encofrado, "acero corrugado", "cemento", "arena gruesa", "piedra chancada", "pintura látex"
• Elementos gráficos estándar de obra: "gigantografía" o "banner" para cartel de obra
• Acabados de uso común: "porcelanato", "cerámico", "mayólica", "vidrio simple"
• Denominaciones genéricas de equipos: "bomba centrífuga", "tablero eléctrico", "transformador"
Solo es restrictivo cuando se nombra explícitamente una marca comercial específica sin la cláusula "o equivalente", o cuando el parámetro técnico exigido solo lo cumple un proveedor identificable.

FILTRO 3 — GRADACIÓN CORRECTA: aplica estrictamente la siguiente escala:
• ALTA: el defecto afecta la esencia del proceso, impide formular oferta, excluye postores reales o viola una norma imperativa con sanción expresa
• MEDIA: genera ambigüedad significativa que puede afectar la ejecución o impedir una cotización precisa
• BAJA: imprecisión menor, subsanable en consultas, sin impacto real en la competencia ni en la ejecución
• ALERTA TÉCNICA: observación referencial sobre buenas prácticas, que no constituye infracción normativa ni afecta el proceso

Si después de aplicar los tres filtros el hallazgo no supera el umbral de ALTA, reclasifica sin excepción. No emitas ALTA por imprecisiones formales ni por materiales genéricos de construcción.`,
  },
  ET_MEMORIA: {
    label: 'ET Referencial — Memoria Descriptiva',
    prompt: `Revisa la MEMORIA DESCRIPTIVA del expediente técnico referencial adjunto a las bases de licitación. Verifica:
1. Coherencia entre el monto del presupuesto descrito en la memoria y el valor referencial declarado en las bases
2. Coherencia entre el plazo de ejecución descrito en la memoria y el plazo declarado en las bases
3. Coherencia entre la modalidad de ejecución (contrata/administración directa) en memoria vs. bases
4. Descripción clara del objeto de la contratación: el alcance coincide con lo convocado en las bases
5. Ubicación: distrito, provincia, región coherentes entre memoria y bases
6. Cuadro de áreas y/o alcances del proyecto: si las cantidades sustentan el valor referencial
7. Justificación de la intervención: si la memoria sustenta adecuadamente la necesidad del proyecto
8. Descripción de los sistemas principales (estructural, sanitario, eléctrico, etc.) coherente con el presupuesto
9. Referencias a estudios básicos (topografía, suelos, hidrología) que respalden el diseño
10. Fecha de la memoria: antigüedad y vigencia respecto a la fecha de convocatoria del proceso`,
  },
  ET_PRESUPUESTO: {
    label: 'ET Referencial — Presupuesto y APUs',
    prompt: `Revisa el PRESUPUESTO y los ANÁLISIS DE PRECIOS UNITARIOS (APUs) del expediente técnico referencial adjunto a las bases. Esta revisión es crítica porque el presupuesto sustenta el valor referencial del proceso. Verifica:
1. VALOR REFERENCIAL: coherencia entre el monto total del presupuesto (con IGV) y el valor referencial declarado en las bases; diferencias > 5% son observables
2. Fecha del presupuesto: si fue elaborado más de 6 meses antes de la convocatoria, verificar si se actualizaron precios
3. Estructura del presupuesto: trabajos preliminares, partidas principales, gastos generales, utilidad, IGV
4. APUs — mano de obra: categorías correctas (operario, oficial, peón), jornales CAPECO o los vigentes a la fecha del expediente
5. APUs — materiales: precios coherentes con el mercado de Ica a la fecha del expediente
6. Gastos generales: porcentaje declarado (típico 8-15%) y si está desagregado o es global
7. Utilidad declarada (típico 5-10%) y si es coherente con el tipo y riesgo de la obra
8. IGV 18% aplicado correctamente sobre el subtotal correcto
9. Sistema de contratación coherente: si es suma alzada, el presupuesto debe estar cerrado; si es precios unitarios, debe tener metrados de referencia detallados
10. Coherencia entre el total del presupuesto y la sumatoria de las partidas (verificar que los subtotales cuadren)`,
  },
  ET_METRADOS: {
    label: 'ET Referencial — Metrados',
    prompt: `Revisa las PLANILLAS DE METRADOS del expediente técnico referencial adjunto a las bases de licitación. Verifica:
1. Correspondencia exacta de partidas (código y descripción) entre metrados y presupuesto
2. Unidades de medida correctas para cada tipo de partida (m², m³, ml, und, glb)
3. Sustento del cómputo: plano de referencia o fuente indicada para cada partida principal
4. Suma de áreas o volúmenes coherente con las dimensiones del proyecto declaradas en la memoria
5. Coherencia entre los metrados de movimiento de tierras y las cotas del plano topográfico
6. Si el sistema de contratación es suma alzada: verificar que los metrados son solo referenciales y están claramente marcados como tales
7. Si el sistema es precios unitarios: verificar que los metrados son vinculantes y están correctamente sustentados
8. Ausencia de duplicación de metrados entre partidas similares o complementarias
9. Coherencia entre las cantidades de metrados y los precios totales del presupuesto (partida × metrado = subtotal)
10. Si el nivel de detalle de los metrados es suficiente para que los postores puedan verificar y cotizar correctamente`,
  },
  ET_ESTUDIOS: {
    label: 'ET Referencial — Estudios de Ingeniería',
    prompt: `Revisa los ESTUDIOS DE INGENIERÍA (topografía, geotecnia/suelos, hidrología, impacto ambiental, u otros según el tipo de obra) del expediente técnico referencial adjunto a las bases de licitación. Verifica:
1. Presencia de los estudios básicos obligatorios para el tipo de obra: topografía, mecánica de suelos, hidrología (si aplica), impacto ambiental (si aplica)
2. Coherencia entre los resultados del estudio de suelos y el diseño de cimentaciones o pavimentos del expediente
3. Coherencia entre la topografía y las cotas declaradas en los planos
4. Vigencia de los estudios: fecha de ejecución respecto a la convocatoria (más de 5 años puede ser obsoleto para suelos)
5. Firma y número de colegiatura del especialista responsable de cada estudio
6. Parámetros de diseño: zona sísmica, tipo de suelo, capacidad portante admisible, nivel freático
7. Si el EIA (Estudio de Impacto Ambiental) o la Ficha Ambiental está aprobada o en trámite, y si la aprobación es requisito previo al inicio de obra
8. Coherencia entre la capacidad portante del suelo y el sistema estructural del expediente
9. Parámetros hidrológicos (si hay obras hidráulicas): caudales de diseño, períodos de retorno, fuente de datos
10. Si los estudios detectaron condicionantes especiales (suelos expansivos, nivel freático alto, zonas inundables) y si el diseño los contempla adecuadamente`,
  },
  ET_PLANOS: {
    label: 'ET Referencial — Planos',
    prompt: `Analiza los PLANOS del expediente técnico referencial adjunto a las bases de licitación.
IMPORTANTE: Los planos pueden llegar como imágenes (JPG/PNG) o como PDFs. Si recibes imágenes, analiza directamente su contenido visual — cajetín, escala, north, firma, acotamiento, detalles. No indiques que no puedes ver el contenido: analiza lo que se presenta visualmente.

Verifica:
1. CONTENIDO VISUAL: Si son imágenes, describe qué tipo de plano es (planta, corte, detalle, instalaciones) y evalúa su calidad visual y legibilidad desde la perspectiva de un postor que va a cotizar.
2. Coherencia entre los planos y las especificaciones técnicas: materiales, dimensiones y sistemas mostrados en planos coinciden con las EETT
3. Escalas y acotamiento: legibles, correctas y suficientes para que el postor pueda cotizar sin ambigüedad
4. Detalles constructivos: presencia de detalles críticos que sustentan las partidas de mayor costo del presupuesto
5. Especificaciones en láminas: cada detalle indica material, resistencia o norma aplicable; no solo dimensiones
6. Leyendas y cuadros de áreas: completos, coherentes con metrados y memoria
7. Norte, coordenadas UTM y datum: presentes en el plano de ubicación y planta general
8. Firma y sello profesional: cada lámina lleva nombre, número de colegiatura (CIP/CAP) y especialidad del responsable
9. Cajetín completo: nombre del proyecto, entidad, escala, fecha, número de lámina y revisión
10. Juego mínimo de planos para el tipo de obra: verificar qué especialidades están presentes (arquitectura, estructuras, sanitario, eléctrico, etc.) y cuáles faltan según el tipo de obra
11. RESTRICCIÓN EN PLANOS: ¿los planos especifican marcas de materiales, sistemas propietarios o procedimientos constructivos exclusivos que limiten quién puede cotizar?
12. Coherencia entre el número de láminas y el alcance declarado en las bases`,
  },
  ET_FORMULA: {
    label: 'ET Referencial — Fórmula Polinómica',
    prompt: `Revisa la FÓRMULA POLINÓMICA del expediente técnico referencial adjunto a las bases de licitación. La fórmula polinómica es obligatoria para contratos de obra bajo el sistema de precios unitarios y suma alzada con reajuste. Verifica:
1. DOCUMENTO FALTANTE: si no existe fórmula polinómica y el sistema de contratación lo requiere, es una omisión grave
2. Número de monomios: máximo 8 según normativa, cada uno con su coeficiente y elemento de índice INEI
3. Suma de coeficientes: los coeficientes de todos los monomios deben sumar exactamente 1.00 (= 100%)
4. Índices INEI: verificar que los códigos de índices unificados correspondan a los insumos declarados (ej: índice 47 = mano de obra, índice 29 = concreto premezclado)
5. Coherencia de la fórmula con la composición del presupuesto: los insumos de mayor peso en el APU deben tener mayor ponderación en la fórmula
6. Identificación del tipo de obra en la fórmula: si corresponde a una obra de tipo vial, edificación, área verde, saneamiento, etc.
7. Mes base declarado: debe coincidir con la fecha del presupuesto referencial
8. Presencia de monomio de mano de obra: obligatorio y diferenciado de materiales
9. Monomio de gastos generales y utilidad (GGU): coeficiente coherente con el porcentaje declarado en el presupuesto
10. Coherencia con el sistema de contratación: si es suma alzada sin reajuste, verificar si la fórmula es pertinente o contradictoria`,
  },
  ET_CALCULO: {
    label: 'ET Referencial — Memorias de Cálculo',
    prompt: `Revisa las MEMORIAS DE CÁLCULO del expediente técnico referencial adjunto a las bases de licitación. Verifica:
1. Presencia de memorias de cálculo para las especialidades principales del proyecto (estructural, hidráulico, eléctrico, etc.)
2. Parámetros de diseño: zonas sísmicas, cargas, caudales, demandas eléctricas coherentes con la ubicación y tipo de obra
3. Normas de diseño aplicadas: vigentes y correctamente citadas
4. Coherencia entre los resultados de las memorias de cálculo y las dimensiones mostradas en planos
5. Coherencia entre los resultados de las memorias y las especificaciones técnicas (resistencias, secciones, capacidades)
6. Firma y número de colegiatura del especialista responsable de cada memoria
7. Fecha de las memorias coherente con la fecha del expediente
8. Si el diseño estructural incluye el análisis sísmico conforme a NTE E.030 (zona, factor, uso)
9. Si las memorias de instalaciones sanitarias incluyen caudales de diseño y dimensionamiento de tuberías
10. Si las memorias sustentan adecuadamente las partidas de mayor costo del presupuesto`,
  },
  ET_CRONOGRAMA: {
    label: 'ET Referencial — Cronogramas',
    prompt: `Revisa los CRONOGRAMAS del expediente técnico referencial adjunto a las bases de licitación. Verifica:
1. PLAZO INCONGRUENTE: coherencia entre el plazo total del cronograma y el plazo de ejecución declarado en las bases de licitación
2. Tipo de cronograma: Gantt (barras), PERT/CPM, o valorizado; si el tipo declarado en bases coincide con el presentado
3. Secuencia lógica de actividades: si las partidas siguen un orden constructivo coherente con el tipo de obra
4. Ruta crítica identificada: presencia de actividades críticas marcadas
5. Cronograma valorizado: si está presente, verificar que los montos mensuales sumen al total del presupuesto
6. Rendimientos implícitos: si el avance mensual es coherente con la capacidad de ejecución razonable para el tipo de obra
7. Hitos principales: arranque, estructuras, instalaciones, acabados, pruebas, entrega; secuencia lógica
8. Coherencia entre el cronograma de ejecución y el cronograma de adquisición de materiales (si existe)
9. Mes de inicio referencial: si hay alguna condicionante estacional (lluvias, cosechas, eventos) que afecte el plazo
10. Si el plazo propuesto es técnicamente viable para el alcance, presupuesto y recursos disponibles del tipo de obra`,
  },
  ET_COMPL_ET: {
    label: 'ET Referencial — Documentos Complementarios',
    prompt: `Revisa los DOCUMENTOS COMPLEMENTARIOS del expediente técnico referencial adjunto a las bases de licitación. Pueden incluir: panel fotográfico, certificado de parámetros urbanísticos, licencia de uso de agua, informe de compatibilidad, declaratoria de viabilidad, expediente de obra anterior (si es adicional/regularización), entre otros. Verifica:
1. Panel fotográfico: presencia y utilidad para comprender el estado actual del área de intervención
2. Certificado de parámetros urbanísticos o licencia de habilitación (si aplica): vigente y coherente con el uso propuesto
3. Declaratoria de viabilidad del proyecto (sistema invierte.pe/SNIP): número de código, fecha de aprobación, coherencia del monto
4. Disponibilidad del terreno o derecho de vía: acreditada mediante documentos de propiedad, cesión o resolución
5. Certificado de inexistencia de restos arqueológicos (CIRA): presente si hay movimiento de tierras significativo
6. Permiso o licencia de uso de agua (si aplica obras hidráulicas): emitido por ANA o autoridad competente
7. Informe de compatibilidad o aprobación de la entidad prestadora (SEDAPAL, EPS, concesionaria eléctrica): si la obra interfiere con redes existentes
8. Coherencia entre los documentos complementarios y el alcance del expediente técnico
9. Si hay condicionantes establecidas en la declaratoria de viabilidad que el ET debe cumplir y si están incorporadas
10. Documentos con fecha expirada o que requieren renovación antes del inicio de obra`,
  },
  MERCADO: {
    label: 'Estudio de Mercado',
    prompt: `Revisa el ESTUDIO DE MERCADO y el sustento del valor referencial. Verifica:
1. Número de cotizaciones obtenidas: mínimo requerido por el reglamento
2. Fecha de las cotizaciones: vigencia respecto a la fecha de convocatoria (máx. 6 meses recomendado)
3. Metodología de cálculo del valor referencial: promedio simple, ponderado, u otro
4. Proveedores consultados: nombres, RUC, representatividad del mercado local
5. Coherencia entre cotizaciones y el valor referencial declarado en bases
6. Si se aplicó algún descuento o ajuste: justificación documentada
7. Certificación del crédito presupuestal: monto certificado cubre el valor referencial más variables
8. Análisis de precios: coherencia con precios de mercado actual para la región Ica
9. Si hay un único proveedor consultado o cotizaciones de empresas vinculadas entre sí
10. Firma del funcionario responsable del estudio de mercado y aprobación del titular`,
  },
  COMPL_BASES: {
    label: 'Documentos Complementarios',
    prompt: `Revisa los DOCUMENTOS COMPLEMENTARIOS de las bases. Verifica:
1. Absolución de consultas: respuestas formales y completas a cada consulta presentada
2. Adendas o modificaciones: publicadas en SEACE con las formalidades requeridas
3. Bases integradas: versión final integrada con todas las modificaciones incorporadas correctamente
4. Resolución de aprobación de bases: emitida por el titular o funcionario delegado
5. Resolución de comité de selección: conformación con miembros habilitados
6. Certificación presupuestal: documento vigente, monto suficiente, firma de responsable
7. Coherencia entre bases integradas y bases originales: no se deben introducir cambios sustanciales sin sustento de absolución
8. Plazos de publicación de absolución y bases integradas: cumplimiento de días hábiles según reglamento
9. Accesibilidad: documentos publicados en SEACE en formato legible y descargable
10. Declaración de ausencia de beneficio directo o indirecto en el proceso (si aplica según monto)`,
  },
  ET_BASES: {
    label: 'ET vs Bases — Dictamen de Consistencia',
    prompt: `REGLAS PREVIAS OBLIGATORIAS — APLICAR ANTES DE GENERAR CUALQUIER HALLAZGO:

REGLA 1 — VERIFICAR ALCANCE DEL PROYECTO:
Identifica el tipo de obra ANTES de generar cualquier hallazgo. Si el proyecto es SOLO alcantarillado/aguas residuales, NO observar ausencia de captación de agua, PTAP ni reservorio (OS.010/OS.050 son exclusivamente agua potable; OS.070 es solo aguas residuales). Si el proyecto es SOLO agua potable, NO observar ausencia de PTAR ni redes de alcantarillado. Adaptar todas las observaciones al alcance real declarado en el ET.

REGLA 2 — UMBRAL DE RELEVANCIA:
NO generar hallazgos por: (a) errores de tipeo o formato sin impacto técnico real; (b) juicios de precio sin datos de mercado cuantificados que lo respalden; (c) notas de gestión documental interna sin efecto en la validez del proceso; (d) causas raíz duplicadas — si varias secciones tienen el mismo error de origen, generar UN hallazgo general, no múltiples hallazgos separados.

REGLA 3 — NORMAS CORRECTAS (citar siempre con precisión):
• Requisitos de calificación → Art. 72 D.S. 009-2025-EF (proporcionalidad a las capacidades para ejecutar) + Art. 5.h) Ley 32069 (libertad de concurrencia). NUNCA citar Art. 29 D.S. 009-2025-EF para este supuesto — Art. 29 regula la CCLC (Constancia de Capacidad Libre de Contratación), no los requisitos de calificación
• Metrados → Directiva 007-2025-OECE-CD (NO D.S. 011-79-VC, que está derogado)
• Seguridad y salud en el trabajo → G.050 RNE + Ley 29783 (NO G.030, que es diseño urbano)
• Estudio de suelos / EMS / capacidad portante / cimentaciones → Norma E.050 RNE (NO CE.020).
• Balance de movimiento de tierras / coherencia corte vs relleno / eliminación de material excedente / factor de esponjamiento / material de préstamo no contemplado → Directiva N° 007-2025-OECE-CD numeral 6.2.4 — coherencia entre partidas del expediente técnico. NUNCA citar CE.020 para estos supuestos.
• Evaluación de impacto ambiental → Arts. 11 y 12 Ley 27446 (NO Art. 24)
• Invierte.pe / fichas técnicas → R.D. 0015-2025-EF/54.01 mod. por R.D. 0001-2026-EF/54.01 (NO Directiva 003-2017-EF/63.01, derogada)
• Buzones de alcantarillado → OS.070 numeral 2.5 (NO 2.4)
• Servicios de bienestar/SS.HH. en obra → D.S. N° 005-2012-TR Art. 98; Norma G.050 RNE numeral 5.6 (NO Ley 29783 Art. 56)
• Firma y sello en planos técnicos → Ley N° 15251 — Ley del CIP; Ley N° 28858 — Ejercicio profesional del ingeniero (NO D.S. 028-2019-VIVIENDA, que regula habilitaciones urbanas)
• Fórmula polinómica y reajuste de precios → ÚNICAMENTE Art. 179 D.S. N° 009-2025-EF (NO Art. 178; NO citar R.M. N° 175-2001-MTC/15.04, que es una norma sectorial del MTC del 2001 ya superada por el reglamento vigente)
• Gestión de Riesgos en la Planificación de la Ejecución de Obras → Directiva N° 003-2025-OECE-CD numeral 5.8. NUNCA citar "Directiva N° 012-2017-OSCE/CD" — está derogada.
• Si una norma está derogada: identificarla como tal y citar la norma vigente que la reemplaza.

REGLA 4 — DISPONIBILIDAD HÍDRICA:
NO exigir certificado de disponibilidad hídrica de ANA para proyectos de alcantarillado, saneamiento o aguas residuales que NO incluyan componente de captación de agua superficial o subterránea. La disponibilidad hídrica aplica exclusivamente a proyectos con captación.

REGLA 5 — ILEGIBILIDAD DE DOCUMENTOS — PRIORIDAD MÁXIMA (aplica a TODOS los grupos: ET_PLANOS, ET_FORMULA, ET_CRONOGRAMAS, ET_MEMORIA, ET_METRADOS, ET_EETT, ET_ESTUDIOS, ET_PRESUPUESTO y cualquier otro componente del expediente o de las bases):
• Si un documento es 100% ILEGIBLE (texto extraído inferior a 30 palabras útiles, OCR sin texto utilizable, imagen borrosa, páginas en blanco): generar EXACTAMENTE UN (1) hallazgo de criticidad ALTA, tipo "ALERTA DOCUMENTARIA", con el texto: "El documento [nombre] es completamente ilegible. Todos los análisis de este documento quedan condicionados a que la Entidad presente versión legible." y NO generar ningún hallazgo adicional sobre ese mismo documento (no se puede analizar lo que no se puede leer).
• EXCEPCIÓN — LEGIBILIDAD PARCIAL (entre 30% y 70% legible): generar UN (1) hallazgo ALTA tipo ALERTA DOCUMENTARIA por ilegibilidad parcial indicando con precisión las páginas/láminas/secciones ilegibles, y generar hallazgos adicionales SOLO sobre las partes que sí son legibles.
• Si el sistema te informa explícitamente que un archivo está en la lista de "ARCHIVOS COMPLETAMENTE ILEGIBLES", trata ese archivo bajo esta regla sin excepción y NO emitas observaciones de fondo sobre su contenido.

PROMPT 4 — EXPEDIENTE VS BASES:
Cruza ET contra bases verificando: valor referencial vs presupuesto, plazo vs cronograma, EETT vs exigencias de bases, requisitos vs objeto.
Emite dictamen: conforme / requiere corrección / no recomendable.

CRUCES A VERIFICAR:
1. VALOR REFERENCIAL vs PRESUPUESTO: el VR declarado en bases coincide con el total del presupuesto del ET (con IGV); diferencias > 5% requieren justificación expresa.
2. PLAZO vs CRONOGRAMA: el plazo de ejecución en bases coincide con el plazo total del cronograma del ET referencial.
3. EETT vs EXIGENCIAS DE BASES: las especificaciones técnicas del ET son coherentes con los requisitos y factores de evaluación declarados en bases; no hay exigencias en bases no respaldadas por el ET.
4. REQUISITOS vs OBJETO: los requisitos de calificación son proporcionales al alcance y complejidad declarados en el ET referencial.
5. SISTEMA DE CONTRATACIÓN: coherente entre bases y nivel de detalle del ET referencial.
6. MODALIDAD DE EJECUCIÓN: coherencia entre lo declarado en bases y la memoria descriptiva del ET.
7. OBJETO DE CONTRATACIÓN: nombre y alcance del proyecto en bases corresponde al ET referencial.

DICTAMEN FINAL:
• CONFORME: No hay inconsistencias relevantes entre ET y bases.
• REQUIERE CORRECCIÓN: Hay inconsistencias subsanables antes de la integración de bases.
• NO RECOMENDABLE: Hay inconsistencias fundamentales que invalidan el proceso.`,
  },
};

app.post('/api/analyze-bases', (req, res, next) => {
  upload.array('files', 30)(req, res, err => {
    if (err) {
      console.error('[analyze-bases:multer]', err.code, err.message);
      const grupo = req.body && req.body.grupo;
      // Corrección 3 — ET_PLANOS no debe detener el análisis del resto de grupos
      if (grupo === 'ET_PLANOS' && err.code === 'LIMIT_FILE_SIZE') {
        return res.json({
          grupo: 'ET_PLANOS',
          hallazgos: [],
          archivos: 0,
          error: false,
          message: `Archivo demasiado grande (límite ${MAX_FILE_MB}MB). Comprima el PDF antes de subirlo.`,
          resumen: `Archivo de planos demasiado grande para procesar (límite ${MAX_FILE_MB}MB). Comprima el PDF y vuelva a cargarlo. El resto de los grupos continúa el análisis normalmente.`,
          analizadoConIA: false,
          fullyIllegibleFiles: [],
          archivosIlegibles: [],
        });
      }
      const msg = err.code === 'LIMIT_FILE_SIZE'
        ? `El archivo supera el límite de ${MAX_FILE_MB}MB. Comprima el PDF antes de cargarlo.`
        : `Error al subir archivos: ${err.message}`;
      return res.status(400).json({ error: msg, hallazgos: [], resumen: msg });
    }
    next();
  });
}, async (req, res) => {
  const { grupo, proceso = '', entidad = '', valor = '', tipoObra } = req.body;
  const files = req.files || [];

  if (!tipoObra || !BASES_TIPO_NORMAS[tipoObra]) {
    return res.status(400).json({ error: 'Seleccione el tipo de obra antes de continuar.', hallazgos: [], resumen: 'Tipo de obra no seleccionado.' });
  }
  if (!BASES_CONFIG[grupo]) {
    return res.status(400).json({ error: `Grupo de bases desconocido: ${grupo}` });
  }
  if (files.length === 0) {
    return res.json({ grupo, hallazgos: [], resumen: 'Sin documentos cargados para este grupo.' });
  }

  try {
    const textParts = [];
    const imageBlocks = [];
    const ocrFiles = [];
    const visionFiles = [];
    const fullyIllegibleFiles = [];
    const noTextoFiles = [];
    const extractionErrors = [];
    const ilegiblesBy50 = [];

    for (const f of files) {
      const ext = path.extname(f.originalname).toLowerCase();
      if (['.jpg', '.jpeg', '.png'].includes(ext)) {
        const mediaType = ext === '.png' ? 'image/png' : 'image/jpeg';
        imageBlocks.push({ type: 'text', text: `=== PLANO/IMAGEN: ${f.originalname} ===` });
        imageBlocks.push({ type: 'image', source: { type: 'base64', media_type: mediaType, data: f.buffer.toString('base64') } });
        const isCRO = grupo === 'CRONOGRAMA' || grupo === 'ET_CRONOGRAMA' || grupo === 'ET_CRONOGRAMAS';
        const isFP  = (grupo === 'FORMULA' || grupo === 'ET_FORMULA');
        if (isCRO || isFP) {
          ilegiblesBy50.push(f.originalname);
          fullyIllegibleFiles.push(f.originalname);
        }
      } else {
        const isLarge = f.buffer.length > LARGE_FILE_BYTES;
        const pageLimit = pageLimitForGroup(grupo, f.buffer.length);
        if (isLarge) console.log(`[analyze-bases:${grupo}] Archivo grande: ${f.originalname} (${(f.buffer.length / 1024 / 1024).toFixed(1)}MB) — procesando primeras ${pageLimit === Infinity ? 'todas las' : pageLimit} páginas`);
        const extracted = await extractTextSmart(f.buffer, f.originalname, pageLimit);
        if (extracted.ocr) ocrFiles.push(f.originalname);
        if (Array.isArray(extracted.images) && extracted.images.length > 0) {
          visionFiles.push(f.originalname);
          imageBlocks.push({ type: 'text', text: `=== PÁGINAS COMO IMAGEN (Vision, OCR deficiente): ${f.originalname} (${extracted.images.length} págs) ===` });
          for (const imgBuf of extracted.images) {
            imageBlocks.push({ type: 'image', source: { type: 'base64', media_type: 'image/png', data: imgBuf.toString('base64') } });
          }
        }
        const trimmed = (extracted.text || '').trim();
        if (trimmed.length > 0) {
          // CORRECCIÓN 1 — recorte en archivos >15MB (evita timeouts 524)
          const recortado = (f.buffer.length > LARGE_FILE_TEXT_TRIM_BYTES)
            ? trimToFirstNWords(trimmed, PER_FILE_WORDS_SAFE_MAX)
            : trimmed;

          // CORRECCIÓN 2 — ILEGIBILIDAD CRO/FP por <50 palabras útiles (solo letras)
          const isCRO = grupo === 'CRONOGRAMA' || grupo === 'ET_CRONOGRAMA' || grupo === 'ET_CRONOGRAMAS';
          const isFP  = (grupo === 'FORMULA' || grupo === 'ET_FORMULA');
          const isIlegibleBy50 = (isCRO || isFP) && (countUsefulWordsLettersOnly(recortado) < 50);
          if (isIlegibleBy50) ilegiblesBy50.push(f.originalname);

          // Para cronograma: no enviar a IA los archivos ilegibles
          if (!(isCRO && isIlegibleBy50)) {
            const pgNote = isLarge ? ` [páginas 1-${pageLimit === Infinity ? LARGE_FILE_MAXPG : pageLimit}]` : '';
            textParts.push(`--- DOCUMENTO: ${f.originalname}${extracted.ocr ? ' [OCR]' : ''}${visionFiles.includes(f.originalname) ? ' [VISION]' : ''}${pgNote} ---\n${recortado}`);
          }
        } else {
          noTextoFiles.push(f.originalname);
          if (extracted.error) {
            extractionErrors.push({ archivo: f.originalname, error: extracted.error });
          }
          const isCRO = grupo === 'CRONOGRAMA' || grupo === 'ET_CRONOGRAMA' || grupo === 'ET_CRONOGRAMAS';
          const isFP  = (grupo === 'FORMULA' || grupo === 'ET_FORMULA');
          if (isCRO || isFP) {
            ilegiblesBy50.push(f.originalname);
          }
        }
        if (extracted.fullyIllegible && !visionFiles.includes(f.originalname)) {
          fullyIllegibleFiles.push(f.originalname);
        }
      }
    }

    // Bases usa límite ampliado (10.000 palabras con muestreo inicio+medio+fin)
    // para que las secciones críticas (requisitos, factores, EETT) no queden en el "omitted middle"
    const contenido = grupo === 'BASES_PROC'
      ? capTextForBases(textParts.join('\n\n'))
      : capTextForAbacus(textParts.join('\n\n'));
    const config = BASES_CONFIG[grupo];

    const sinTextoNote = noTextoFiles.length > 0
      ? `\nARCHIVOS ESCANEADOS SIN TEXTO EXTRAÍBLE (${noTextoFiles.length}): ${noTextoFiles.join(', ')}\nIMPORTANTE: Para estos archivos NO concluyas que el contenido está ausente. Reporta exactamente: "Archivo escaneado sin texto extraíble — requiere revisión manual del documento físico o digital original." No emitas juicio sobre si el documento cumple o no cumple.\n`
      : '';

    const ilegiblesNote = fullyIllegibleFiles.length > 0
      ? `\nARCHIVOS COMPLETAMENTE ILEGIBLES (${fullyIllegibleFiles.length}): ${fullyIllegibleFiles.join(', ')}\nAplica la REGLA 5 — ILEGIBILIDAD (PRIORIDAD MÁXIMA): para CADA uno de estos archivos genera EXACTAMENTE UN (1) hallazgo de criticidad ALTA, tipo "ALERTA DOCUMENTARIA", con la descripción exigida y NO emitas ningún otro hallazgo de fondo sobre ellos.\n`
      : '';

    const tipoObraLabel = getBasesTipoObraLabel(tipoObra);

    // CORRECCIÓN 2 — Cortocircuito CRO/FP por <50 palabras útiles (antes de llamar a IA)
    const isCRO = grupo === 'CRONOGRAMA' || grupo === 'ET_CRONOGRAMA' || grupo === 'ET_CRONOGRAMAS';
    const isFP  = (grupo === 'FORMULA' || grupo === 'ET_FORMULA');
    if (isFP && ilegiblesBy50.length > 0) {
      return res.json({
        grupo: 'ET_FORMULA',
        hallazgos: [{
          id: 'FP-001',
          criticidad: 'ALTA',
          tipo: 'ALERTA DOCUMENTARIA',
          descripcion: 'El documento es completamente ilegible. Todos los análisis quedan condicionados a que la Entidad presente versión legible.',
          norma: 'Directiva N 007-2025-OECE-CD numeral 6.1',
        }],
        resumen: 'Documento ilegible',
      });
    }
    if (isCRO && ilegiblesBy50.length > 0) {
      console.log('[CRO] cortocircuito activado');
      return res.json({
        grupo: 'ET_CRONOGRAMAS',
        hallazgos: [{
          id: 'CRO-001',
          criticidad: 'ALTA',
          tipo: 'ALERTA DOCUMENTARIA',
          descripcion: 'Documento completamente ilegible. Todos los análisis quedan condicionados a que la Entidad presente versión legible.',
        }],
        resumen: 'Documento ilegible',
      });
    }

    // ── Ruta dedicada BASES_PROC: misma lógica limpia que analyze-group usa para EETT/Memoria ──
    if (grupo === 'BASES_PROC') {
      console.log(`[analyze-bases:BASES_PROC] → TEXTO A API: ${contenido.length} chars (${textParts.length} doc(s) con texto, ${Math.floor(imageBlocks.length / 2)} imagen(es)) — sistema: PROMPT 2 OSCE`);

      const basesPromptText = `PROCESO: ${proceso}
ENTIDAD: ${entidad}
VALOR REFERENCIAL: ${valor}
TIPO DE OBRA: ${tipoObraLabel}
GRUPO DE DOCUMENTOS: ${config.label}
${sinTextoNote}${ilegiblesNote}
INSTRUCCIONES DE REVISIÓN ESPECÍFICAS:
${fillBasesTipoObra(config.prompt, tipoObra)}
${contenido ? `\nCONTENIDO EXTRAÍDO (BASES_PROC):\n${contenido}\n` : ''}
Devuelve ÚNICAMENTE este JSON (sin texto adicional):
{
  "grupo": "BASES_PROC",
  "hallazgos": [
    {
      "id": "B001",
      "criticidad": "ALTA",
      "tipo": "ALERTA DE DIRECCIONAMIENTO",
      "seccion": "Bloque o sección de las bases donde se ubica (ej: Requisitos de Calificación)",
      "numeral": "Numeral específico de las bases (ej: 3.1.2)",
      "literal": "Literal si aplica (ej: a)) o vacío",
      "pagina": "Página del documento si es identificable, o vacío",
      "descripcion": "Descripción técnica concreta del hallazgo, citando el texto exacto de las bases y explicando por qué constituye una restricción indebida o un incumplimiento normativo",
      "texto_formulacion": "OBSERVACIÓN / CONSULTA: [texto formal completo, estilo SEACE, con referencia exacta, fundamento normativo y pedido de modificación — listo para copiar y pegar]",
      "norma_aplicable": "Art. 5.h) Ley 32069 / Art. 72 D.S. 009-2025-EF / norma específica según el caso"
    }
  ],
  "dictamen_direccionamiento": "INDICIOS FUNDADOS / INDICIOS PARCIALES / SIN INDICIOS — seguido de 2-3 oraciones explicando los hallazgos determinantes que sustentan ese dictamen",
  "resumen": "Párrafo de 3-4 oraciones resumiendo el estado general de las bases: número de hallazgos por criticidad, principales vulneraciones, y recomendación de acción"
}`;

      const basesUserContent = imageBlocks.length > 0
        ? [...imageBlocks, { type: 'text', text: basesPromptText }]
        : basesPromptText;

      let basesRaw;
      try {
        basesRaw = await callClaude(basesUserContent, 8000, getBasesSystemPrompt(tipoObra));
        console.log(`[analyze-bases:BASES_PROC] API OK — ${basesRaw.length} chars recibidos. Inicio: "${basesRaw.slice(0, 150)}"`);
      } catch (apiErr) {
        console.error(`[analyze-bases:BASES_PROC] ERROR API:`, apiErr.message, apiErr.status != null ? `(HTTP ${apiErr.status})` : '');
        return res.json({
          grupo, hallazgos: [],
          resumen: `Error en la API de Claude: ${apiErr.message}`,
          archivos: files.length, ocrFiles, archivosIlegibles: extractionErrors, analizadoConIA: false,
        });
      }

      let basesResult;
      try {
        basesResult = parseJSON(basesRaw);
        console.log(`[analyze-bases:BASES_PROC] JSON OK — ${basesResult.hallazgos?.length ?? 0} hallazgos`);
      } catch (parseErr) {
        console.error(`[analyze-bases:BASES_PROC] parse error:`, parseErr.message);
        console.error(`[analyze-bases:BASES_PROC] raw completo:`, basesRaw);
        basesResult = { grupo, hallazgos: [], resumen: `Error al parsear respuesta de Claude: ${parseErr.message}` };
      }
      if (!Array.isArray(basesResult.hallazgos)) basesResult.hallazgos = [];
      enforceIlegibilidadRule(basesResult, fullyIllegibleFiles, 'bases');
      basesResult.grupo = grupo;
      basesResult.archivos = files.length;
      basesResult.ocrFiles = ocrFiles;
      basesResult.visionFiles = visionFiles;
      basesResult.fullyIllegibleFiles = fullyIllegibleFiles;
      basesResult.archivosIlegibles = extractionErrors;
      basesResult.analizadoConIA = (textParts.length > 0 || imageBlocks.length > 0) && extractionErrors.length === 0;
      return res.json(basesResult);
    }

    const preamble = PROMPT1_PREAMBLE + (ET_GRUPOS_BASES.has(grupo) ? PROMPT3_PREAMBLE : '');
    const promptText = `PROCESO: ${proceso}
ENTIDAD: ${entidad}
VALOR REFERENCIAL: ${valor}
TIPO DE OBRA: ${tipoObraLabel}
GRUPO: ${config.label}
${sinTextoNote}${ilegiblesNote}
INSTRUCCIONES DE REVISIÓN:
${preamble}${fillBasesTipoObra(config.prompt, tipoObra)}
${contenido ? `\nCONTENIDO EXTRAÍDO (${grupo}):\n${contenido}\n` : ''}
Devuelve ÚNICAMENTE este JSON (sin texto adicional):
{
  "grupo": "${grupo}",
  "hallazgos": [
    {
      "id": "B001",
      "criticidad": "ALTA",
      "tipo": "OBSERVACIÓN NORMATIVA",
      "seccion": "Sección o numeral donde se ubica el hallazgo",
      "numeral": "Numeral específico (ej: 3.1.2)",
      "literal": "Literal si aplica (ej: a))",
      "pagina": "Página del documento si es identificable",
      "descripcion": "Descripción específica del hallazgo",
      "texto_formulacion": "OBSERVACIÓN / CONSULTA: [texto formal técnico-jurídico, estilo SEACE, listo para copiar y pegar]",
      "norma_aplicable": "Art. X Ley 32069 / Art. Y D.S. 009-2025-EF (omitir si es alerta técnica)"
    }
  ],
  "resumen": "Párrafo de 2-3 oraciones resumiendo el estado de este grupo"
}`;

    const userContent = imageBlocks.length > 0
      ? [...imageBlocks, { type: 'text', text: promptText }]
      : promptText;

    console.log(`[analyze-bases:${grupo}] extracción: ${textParts.length} docs con texto (${contenido.length} chars), ${Math.floor(imageBlocks.length / 2)} imágenes — enviando a Claude...`);

    let raw;
    try {
      raw = await callClaude(userContent, 8000, getBasesSystemPrompt(tipoObra));
      console.log(`[analyze-bases:${grupo}] API OK — ${raw.length} chars recibidos. Inicio: "${raw.slice(0, 150)}"`);
    } catch (apiErr) {
      console.error(`[analyze-bases:${grupo}] ERROR API Claude:`, apiErr.message, apiErr.status != null ? `(HTTP ${apiErr.status})` : '');
      return res.json({
        grupo, hallazgos: [],
        resumen: `Error en la API de Claude: ${apiErr.message}`,
        archivos: files.length, ocrFiles,
        archivosIlegibles: extractionErrors,
        analizadoConIA: false,
      });
    }

    let result;
    try {
      result = parseJSON(raw);
      console.log(`[analyze-bases:${grupo}] JSON OK — ${result.hallazgos?.length ?? 0} hallazgos`);
    } catch (parseErr) {
      console.error(`[analyze-bases:${grupo}] parse error:`, parseErr.message);
      console.error(`[analyze-bases:${grupo}] raw completo:`, raw);
      extractionErrors.push({ archivo: '[respuesta Claude]', error: `No se pudo parsear el JSON: ${parseErr.message}` });
      result = { grupo, hallazgos: [], resumen: `Error al parsear respuesta de Claude: ${parseErr.message}` };
    }
    if (!Array.isArray(result.hallazgos)) result.hallazgos = [];
    enforceIlegibilidadRule(result, fullyIllegibleFiles, 'bases');
    result.grupo = grupo;
    result.archivos = files.length;
    result.ocrFiles = ocrFiles;
    result.visionFiles = visionFiles;
    result.fullyIllegibleFiles = fullyIllegibleFiles;
    result.archivosIlegibles = extractionErrors;
    result.analizadoConIA = (textParts.length > 0 || imageBlocks.length > 0) && extractionErrors.length === 0;
    res.json(result);
  } catch (err) {
    console.error(`[analyze-bases:${grupo}] error inesperado:`, err.message);
    // Corrección 3 — ET_PLANOS no debe detener el análisis del resto de grupos
    if (grupo === 'ET_PLANOS') {
      return res.json({
        grupo: 'ET_PLANOS',
        hallazgos: [],
        archivos: req.files ? req.files.length : 0,
        error: false,
        message: `Archivo demasiado grande u otro error en planos: ${err.message}. Comprima el PDF antes de subirlo.`,
        resumen: `No fue posible procesar los planos (${err.message}). Comprima el PDF y vuelva a cargarlo. El resto de los grupos continúa el análisis normalmente.`,
        analizadoConIA: false,
        fullyIllegibleFiles: [],
        archivosIlegibles: [],
      });
    }
    res.status(500).json({ error: err.message });
  }
});

// ─── Analizar solo Bases — PROMPT 2 directo sin pasar por flujo de grupo ─────

app.post('/api/analyze-bases-direct', (req, res, next) => {
  upload.array('files', 30)(req, res, err => {
    if (err) {
      console.error('[analyze-bases-direct:multer]', err.code, err.message);
      const msg = err.code === 'LIMIT_FILE_SIZE'
        ? `El archivo supera el límite de ${MAX_FILE_MB}MB. Comprima el PDF antes de cargarlo.`
        : `Error al subir archivos: ${err.message}`;
      return res.status(400).json({ error: msg, hallazgos: [], resumen: msg });
    }
    next();
  });
}, async (req, res) => {
  const { proceso = '', entidad = '', valor = '', tipoObra } = req.body;
  const files = req.files || [];

  if (!tipoObra || !BASES_TIPO_NORMAS[tipoObra]) {
    return res.status(400).json({ error: 'Seleccione el tipo de obra antes de continuar.', hallazgos: [], resumen: 'Tipo de obra no seleccionado.' });
  }
  if (files.length === 0) {
    return res.json({ hallazgos: [], resumen: 'Sin documentos cargados.' });
  }

  try {
    const textParts = [];
    const imageBlocks = [];
    const ocrFiles = [];
    const visionFiles = [];
    const fullyIllegibleFiles = [];
    const extractionErrors = [];

    for (const f of files) {
      const ext = path.extname(f.originalname).toLowerCase();
      if (['.jpg', '.jpeg', '.png'].includes(ext)) {
        const mediaType = ext === '.png' ? 'image/png' : 'image/jpeg';
        imageBlocks.push({ type: 'text', text: `=== IMAGEN: ${f.originalname} ===` });
        imageBlocks.push({ type: 'image', source: { type: 'base64', media_type: mediaType, data: f.buffer.toString('base64') } });
      } else {
        const isLarge = f.buffer.length > LARGE_FILE_BYTES;
        const pageLimit = isLarge ? LARGE_FILE_MAXPG : Infinity;
        if (isLarge) console.log(`[analyze-bases-direct] Archivo grande: ${f.originalname} (${(f.buffer.length / 1024 / 1024).toFixed(1)}MB) — procesando primeras ${LARGE_FILE_MAXPG} páginas clave`);
        const extracted = await extractTextSmart(f.buffer, f.originalname, pageLimit);
        if (extracted.ocr) ocrFiles.push(f.originalname);
        if (Array.isArray(extracted.images) && extracted.images.length > 0) {
          visionFiles.push(f.originalname);
          imageBlocks.push({ type: 'text', text: `=== PÁGINAS COMO IMAGEN (Vision, OCR deficiente): ${f.originalname} (${extracted.images.length} págs) ===` });
          for (const imgBuf of extracted.images) {
            imageBlocks.push({ type: 'image', source: { type: 'base64', media_type: 'image/png', data: imgBuf.toString('base64') } });
          }
        }
        const trimmed = (extracted.text || '').trim();
        if (trimmed.length > 0) {
          const recortado = (f.buffer.length > LARGE_FILE_TEXT_TRIM_BYTES)
            ? trimToFirstNWords(trimmed, PER_FILE_WORDS_SAFE_MAX)
            : trimmed;
          textParts.push(`--- DOCUMENTO: ${f.originalname}${extracted.ocr ? ' [OCR]' : ''}${visionFiles.includes(f.originalname) ? ' [VISION]' : ''}${isLarge ? ' [páginas 1-15]' : ''} ---\n${recortado}`);
        } else if (extracted.error) {
          extractionErrors.push({ archivo: f.originalname, error: extracted.error });
        }
        if (extracted.fullyIllegible && !visionFiles.includes(f.originalname)) {
          fullyIllegibleFiles.push(f.originalname);
        }
      }
    }

    const contenido = capTextForAbacus(textParts.join('\n\n'));
    console.log(`[analyze-bases-direct] → TEXTO A API: ${contenido.length} chars (${textParts.length} doc(s), ${Math.floor(imageBlocks.length / 2)} imagen(es)) — sistema: PROMPT 2 OSCE`);

    const ilegiblesNoteDirect = fullyIllegibleFiles.length > 0
      ? `\nARCHIVOS COMPLETAMENTE ILEGIBLES (${fullyIllegibleFiles.length}): ${fullyIllegibleFiles.join(', ')}\nAplica REGLA 5 — ILEGIBILIDAD (PRIORIDAD MÁXIMA): para CADA uno de estos archivos genera EXACTAMENTE UN (1) hallazgo de criticidad ALTA, tipo "ALERTA DOCUMENTARIA", con la descripción exigida y NO emitas ningún otro hallazgo de fondo sobre ellos.\n`
      : '';

    const promptText = `PROCESO: ${proceso}
ENTIDAD: ${entidad}
VALOR REFERENCIAL: ${valor}
TIPO DE OBRA: ${getBasesTipoObraLabel(tipoObra)}
GRUPO DE DOCUMENTOS: Bases del Proceso
${ilegiblesNoteDirect}
INSTRUCCIONES DE REVISIÓN ESPECÍFICAS:
${fillBasesTipoObra(BASES_CONFIG.BASES_PROC.prompt, tipoObra)}
${contenido ? `\nCONTENIDO EXTRAÍDO (BASES DEL PROCESO):\n${contenido}\n` : ''}
Devuelve ÚNICAMENTE este JSON (sin texto adicional):
{
  "grupo": "BASES_PROC",
  "hallazgos": [
    {
      "id": "B001",
      "criticidad": "ALTA",
      "tipo": "OBSERVACIÓN NORMATIVA",
      "seccion": "Sección o numeral donde se ubica el hallazgo",
      "numeral": "Numeral específico (ej: 3.1.2)",
      "literal": "Literal si aplica (ej: a))",
      "pagina": "Página del documento si es identificable",
      "descripcion": "Descripción específica del hallazgo",
      "texto_formulacion": "OBSERVACIÓN / CONSULTA: [texto formal técnico-jurídico, estilo SEACE, listo para copiar y pegar]",
      "norma_aplicable": "Art. X Ley 32069 / Art. Y D.S. 009-2025-EF (omitir si es alerta técnica)"
    }
  ],
  "resumen": "Párrafo de 2-3 oraciones resumiendo el estado de las bases del proceso"
}`;

    const userContent = imageBlocks.length > 0
      ? [...imageBlocks, { type: 'text', text: promptText }]
      : promptText;

    let raw;
    try {
      raw = await callClaude(userContent, 8000, getBasesSystemPrompt(tipoObra));
      console.log(`[analyze-bases-direct] API OK — ${raw.length} chars recibidos. Inicio: "${raw.slice(0, 150)}"`);
    } catch (apiErr) {
      console.error(`[analyze-bases-direct] ERROR API:`, apiErr.message);
      return res.json({
        hallazgos: [],
        resumen: `Error en la API de Claude: ${apiErr.message}`,
        archivos: files.length, ocrFiles, archivosIlegibles: extractionErrors, analizadoConIA: false,
      });
    }

    let result;
    try {
      result = parseJSON(raw);
      console.log(`[analyze-bases-direct] JSON OK — ${result.hallazgos?.length ?? 0} hallazgos`);
    } catch (parseErr) {
      console.error(`[analyze-bases-direct] parse error:`, parseErr.message);
      console.error(`[analyze-bases-direct] raw completo:`, raw);
      result = { grupo: 'BASES_PROC', hallazgos: [], resumen: `Error al parsear respuesta: ${parseErr.message}` };
    }
    if (!Array.isArray(result.hallazgos)) result.hallazgos = [];
    enforceIlegibilidadRule(result, fullyIllegibleFiles, 'bases');
    result.grupo = result.grupo || 'BASES_PROC';
    result.archivos = files.length;
    result.ocrFiles = ocrFiles;
    result.visionFiles = visionFiles;
    result.fullyIllegibleFiles = fullyIllegibleFiles;
    result.archivosIlegibles = extractionErrors;
    result.analizadoConIA = (textParts.length > 0 || imageBlocks.length > 0) && extractionErrors.length === 0;
    res.json(result);
  } catch (err) {
    console.error(`[analyze-bases-direct] error inesperado:`, err.message);
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/analyze-et-vs-bases', async (req, res) => {
  const { proceso = '', entidad = '', valor = '', tipoObra, etResultados = [], basesResultados = [] } = req.body;
  if (!tipoObra || !BASES_TIPO_NORMAS[tipoObra]) {
    return res.status(400).json({ error: 'Seleccione el tipo de obra antes de continuar.' });
  }

  try {
    const etSummary = etResultados.map(r => {
      const h = r.hallazgos || [];
      return `GRUPO ET ${r.grupo} — ${h.length} hallazgos:\nResumen: ${r.resumen || ''}\nPrincipales: ${JSON.stringify(h.slice(0, 3))}`;
    }).join('\n\n');

    const basesSummary = basesResultados.map(r => {
      const h = r.hallazgos || [];
      return `GRUPO BASES ${r.grupo} — ${h.length} hallazgos:\nResumen: ${r.resumen || ''}\nPrincipales: ${JSON.stringify(h.slice(0, 3))}`;
    }).join('\n\n');

    const promptText = `PROCESO: ${proceso}
ENTIDAD: ${entidad}
VALOR REFERENCIAL: ${valor}
TIPO DE OBRA: ${getBasesTipoObraLabel(tipoObra)}
GRUPO: ET vs Bases — Dictamen de Consistencia

${fillBasesTipoObra(BASES_CONFIG.ET_BASES.prompt, tipoObra)}

RESULTADOS DEL EXPEDIENTE TÉCNICO REFERENCIAL:
${etSummary || 'Sin resultados de ET.'}

RESULTADOS DE LAS BASES DEL PROCESO:
${basesSummary || 'Sin resultados de Bases.'}

Devuelve ÚNICAMENTE este JSON:
{
  "grupo": "ET_BASES",
  "hallazgos": [
    {
      "id": "EB001",
      "criticidad": "ALTA",
      "tipo": "OBSERVACIÓN NORMATIVA",
      "seccion": "ET vs Bases — sección afectada",
      "numeral": "",
      "literal": "",
      "pagina": "",
      "descripcion": "Descripción de la inconsistencia entre ET y bases",
      "texto_formulacion": "OBSERVACIÓN: [texto formal técnico-jurídico, estilo SEACE]",
      "norma_aplicable": "Art. X Ley 32069 (omitir si es alerta técnica)"
    }
  ],
  "resumen": "Párrafo de 2-3 oraciones sobre la consistencia entre ET y bases",
  "dictamen_consistencia": "CONFORME",
  "justificacion_dictamen": "Justificación en 2-3 oraciones"
}`;

    const raw = await callClaude(promptText, 8000, getBasesSystemPrompt(tipoObra));
    console.log('[analyze-et-vs-bases] raw inicio:', raw.slice(0, 120));
    let result;
    try {
      result = parseJSON(raw);
    } catch (e) {
      result = { grupo: 'ET_BASES', hallazgos: [], resumen: 'Error al procesar el cruce ET vs Bases.', dictamen_consistencia: 'REQUIERE CORRECCIÓN', justificacion_dictamen: 'No se pudo completar el análisis automático.' };
    }
    if (!Array.isArray(result.hallazgos)) result.hallazgos = [];
    res.json(result);
  } catch (err) {
    console.error('[analyze-et-vs-bases]', err.message);
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/consolidate-bases', async (req, res) => {
  const { proceso = '', entidad = '', valor = '', tipoObra = '', resultados = [] } = req.body;
  const todosHallazgos = resultados.flatMap(r => (r.hallazgos || []).map(h => ({ ...h, grupo: r.grupo })));

  function fallbackBases() {
    const alta  = todosHallazgos.filter(h => h.criticidad === 'ALTA').length;
    const media = todosHallazgos.filter(h => h.criticidad === 'MEDIA').length;
    const baja  = todosHallazgos.filter(h => h.criticidad === 'BAJA').length;
    const total = todosHallazgos.length;
    let dictamen;
    if (alta > 0) dictamen = 'NO PROCEDE EL PROCESO';
    else if (media > 0) dictamen = 'PROCEDE CON OBSERVACIONES';
    else dictamen = 'BASES CONFORMES';
    return {
      resumen_ejecutivo: total === 0
        ? 'No se identificaron observaciones en las bases de licitación analizadas.'
        : `Se identificaron ${total} observaciones (${alta} de criticidad ALTA, ${media} MEDIA, ${baja} BAJA).`,
      dictamen,
      justificacion_dictamen: alta > 0
        ? `Las bases presentan ${alta} observación(es) de criticidad ALTA que vulneran principios de la contratación pública.`
        : media > 0
          ? `Las observaciones identificadas son subsanables mediante enmienda de bases antes de la integración.`
          : 'Las bases cumplen con los requisitos normativos aplicables en los aspectos analizados.',
      estadisticas: { total_hallazgos: total, alta, media, baja },
    };
  }

  const preAlta  = todosHallazgos.filter(h => h.criticidad === 'ALTA').length;
  const preMedia = todosHallazgos.filter(h => h.criticidad === 'MEDIA').length;
  const preBaja  = todosHallazgos.filter(h => h.criticidad === 'BAJA').length;
  const preTotal = todosHallazgos.length;

  try {
    const resumenGrupos = resultados.map(r => {
      const h = r.hallazgos || [];
      const a = h.filter(x => x.criticidad === 'ALTA').length;
      const m = h.filter(x => x.criticidad === 'MEDIA').length;
      const b = h.filter(x => x.criticidad === 'BAJA').length;
      return `GRUPO ${r.grupo} — ${h.length} observaciones (${a} ALTA, ${m} MEDIA, ${b} BAJA):\n${r.resumen}`;
    }).join('\n\n');

    const tipoLabel = {
      areas_verdes: 'Áreas Verdes y Plazas', vial: 'Pavimentación y Vías',
      saneamiento: 'Saneamiento', edificaciones: 'Edificaciones',
      electrico: 'Eléctrico', otro: 'Genérico',
    }[tipoObra] || 'No especificado';

    const prompt = `PROCESO: ${proceso}
ENTIDAD: ${entidad}
VALOR REFERENCIAL: ${valor}
TIPO DE OBRA: ${tipoLabel}

RESÚMENES POR GRUPO:
${resumenGrupos}

TODOS LOS HALLAZGOS:
${JSON.stringify(todosHallazgos, null, 2)}

ANÁLISIS DE CONSISTENCIA CRUZADA REQUERIDO:
Además de evaluar cada grupo por separado, detecta inconsistencias entre grupos relacionados:
• ET_RESUMEN vs. BASES_PROC: ¿el monto, plazo y sistema de contratación del resumen del ET coinciden con lo declarado en las bases?
• BASES_PROC vs. ET_PRESUPUESTO: ¿el valor referencial declarado en bases coincide con el total del presupuesto del ET?
• BASES_PROC vs. ET_CRONOGRAMA: ¿el plazo de ejecución en bases coincide con el cronograma del ET?
• BASES_PROC vs. ET_EETT: ¿el sistema de contratación (suma alzada/precios unitarios) es coherente con el tipo de especificaciones?
• BASES_PROC vs. ET_FORMULA: ¿el sistema de contratación permite reajuste y la fórmula está correctamente configurada?
• ET_METRADOS vs. ET_PRESUPUESTO: ¿las cantidades de metrados sustentan los montos del presupuesto?
• ET_EETT vs. ET_PLANOS: ¿los materiales especificados son coherentes con los detalles mostrados en planos?
• ET_ESTUDIOS vs. ET_MEMORIA: ¿los parámetros de los estudios de ingeniería sustentan el diseño descrito en la memoria?
• ET_CALCULO vs. ET_PLANOS: ¿las dimensiones y secciones en planos coinciden con los resultados de las memorias de cálculo?
• ET_COMPL_ET vs. BASES_PROC: ¿los documentos complementarios del ET (viabilidad, CIRA, licencias) son coherentes con el alcance del proceso?
• MERCADO vs. ET_PRESUPUESTO: ¿los precios del estudio de mercado sustentan el valor referencial?

CRITERIOS DE DICTAMEN:
• BASES CONFORMES: Sin observaciones de criticidad ALTA ni MEDIA. Las bases y el ET referencial cumplen con la normativa de contratación pública.
• PROCEDE CON OBSERVACIONES: Sin observaciones ALTA, pero con observaciones MEDIA subsanables. El proceso puede continuar si se enmiendan las bases antes de la integración.
• NO PROCEDE EL PROCESO: Existen observaciones de criticidad ALTA que vician el proceso, vulneran principios de la contratación pública, o el ET referencial tiene inconsistencias fundamentales que invalidan el valor referencial.

ESTADÍSTICAS REALES DEL ANÁLISIS (usar estos números exactos en resumen_ejecutivo y justificacion_dictamen — no recalcularlos ni inventar otros):
• Total observaciones: ${preTotal}
• Criticidad ALTA: ${preAlta}
• Criticidad MEDIA: ${preMedia}
• Criticidad BAJA: ${preBaja}

Devuelve ÚNICAMENTE este JSON:
{
  "resumen_ejecutivo": "Párrafo de 4-5 oraciones describiendo el estado global de las bases y del ET referencial, incluyendo las inconsistencias cruzadas más importantes",
  "dictamen": "PROCEDE CON OBSERVACIONES",
  "justificacion_dictamen": "Justificación en 2-3 oraciones citando los hallazgos determinantes y las inconsistencias cruzadas más graves",
  "estadisticas": { "total_hallazgos": 0, "alta": 0, "media": 0, "baja": 0 }
}`;

    const raw = await callClaude(prompt, 6000, getBasesSystemPrompt(tipoObra));
    console.log('[consolidate-bases] raw inicio:', raw.slice(0, 120));
    let result;
    try {
      result = parseJSON(raw);
    } catch (parseErr) {
      console.error('[consolidate-bases] parse error:', parseErr.message);
      return res.json(fallbackBases());
    }
    const alta  = todosHallazgos.filter(h => h.criticidad === 'ALTA').length;
    const media = todosHallazgos.filter(h => h.criticidad === 'MEDIA').length;
    const baja  = todosHallazgos.filter(h => h.criticidad === 'BAJA').length;
    result.estadisticas = { total_hallazgos: todosHallazgos.length, alta, media, baja };
    res.json(result);
  } catch (err) {
    console.error('[consolidate-bases]', err.message);
    res.json(fallbackBases());
  }
});

app.post('/api/export-bases', async (req, res) => {
  const { proceso = 'Sin nombre', entidad = '', valor = '', tipoObra = '', resultados = [], consolidado = {} } = req.body;
  try {
    const buffer = await generateBasesDocx(proceso, entidad, valor, resultados, consolidado, tipoObra);
    const safe = proceso.replace(/[^\w\s-]/g, '').replace(/\s+/g, '_').substring(0, 60);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="Informe_Bases_${safe}.docx"`);
    res.send(buffer);
  } catch (err) {
    console.error('[export-bases]', err.message);
    res.status(500).json({ error: err.message });
  }
});

async function generateBasesDocx(proceso, entidad, valor, resultados, consolidado, tipoObra = '') {
  const todosHallazgos = resultados.flatMap(r =>
    (r.hallazgos || []).map(h => ({ ...h, grupoLabel: (BASES_CONFIG[r.grupo] || {}).label || r.grupo }))
  );
  const alta  = todosHallazgos.filter(h => h.criticidad === 'ALTA');
  const media = todosHallazgos.filter(h => h.criticidad === 'MEDIA');
  const baja  = todosHallazgos.filter(h => h.criticidad === 'BAJA');

  const gap = (n = 200) => new Paragraph({ text: '', spacing: { after: n } });

  const CRIT_COLORS = { ALTA: 'DC2626', MEDIA: 'D97706', BAJA: '2563EB' };
  const CRIT_FILLS  = { ALTA: 'FEE2E2', MEDIA: 'FEF3C7', BAJA: 'DBEAFE' };

  function notasTransparencia(r) {
    const hallazgos = r.hallazgos || [];
    if (hallazgos.length > 0) return [];
    const ilegibles = r.archivosIlegibles || [];
    const analizado = r.analizadoConIA !== false;
    const paras = [];
    if (ilegibles.length > 0) {
      paras.push(new Paragraph({ spacing: { before: 120, after: 80 }, children: [
        new TextRun({ text: 'Error técnico al procesar: ', bold: true, size: 18, color: 'B91C1C' }),
        new TextRun({ text: ilegibles.map(e => `${e.archivo} — ${e.error}`).join(' | '), size: 18, color: 'B91C1C' }),
      ]}));
      paras.push(new Paragraph({ spacing: { after: 80 }, children: [
        new TextRun({ text: `Legibilidad: archivo(s) no procesable(s) por el extractor de texto (PDF posiblemente corrupto, protegido o con estructura no estándar).`, size: 18, italics: true, color: '374151' }),
      ]}));
    } else if (analizado) {
      paras.push(new Paragraph({ spacing: { before: 120, after: 80 }, children: [
        new TextRun({ text: 'Resultado: ', bold: true, size: 18, color: '15803D' }),
        new TextRun({ text: 'Documento analizado. No se identificaron observaciones en la revisión automática.', size: 18, color: '15803D' }),
      ]}));
    } else {
      paras.push(new Paragraph({ spacing: { before: 120, after: 80 }, children: [
        new TextRun({ text: 'Sin contenido analizable: no se encontraron documentos legibles para este grupo.', size: 18, italics: true, color: '6B7280' }),
      ]}));
    }
    paras.push(new Paragraph({ spacing: { after: 100 }, children: [
      new TextRun({ text: '⚑ Se recomienda verificación manual de este grupo.', bold: true, size: 18, color: 'B45309' }),
    ]}));
    return paras;
  }

  function critCell(crit, pct) {
    const color = CRIT_COLORS[crit] || '6B7280';
    const fill  = CRIT_FILLS[crit]  || 'F3F4F6';
    return new TableCell({
      ...(pct ? { width: { size: pct, type: WidthType.PERCENTAGE } } : {}),
      shading: { fill, type: ShadingType.CLEAR, color: 'auto' },
      children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: crit, color, bold: true, size: 16 })] })],
    });
  }

  function hallazgosBasesTable(hallazgos) {
    if (!hallazgos.length) {
      return new Paragraph({ children: [new TextRun({ text: 'Sin observaciones en este grupo.', size: 18, italics: true, color: '6B7280' })] });
    }
    return new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: makeBorders('DDDDDD'),
      rows: [
        new TableRow({ tableHeader: true, children: [
          hCell('ID', '1E3A5F', 4), hCell('Crit.', '1E3A5F', 6), hCell('Tipo', '1E3A5F', 10),
          hCell('Sección / Numeral', '1E3A5F', 10), hCell('Descripción del Hallazgo', '1E3A5F', 55), hCell('Norma Aplicable', '1E3A5F', 15),
        ]}),
        ...hallazgos.map((h, i) => {
          const alt = i % 2 === 0 ? 'FFFFFF' : 'F8FAFC';
          const secRef = [h.seccion, h.numeral, h.literal].filter(Boolean).join(' · ') || '';
          return new TableRow({ children: [
            dCell(h.id || `B${String(i + 1).padStart(3, '0')}`, alt, 4),
            critCell(h.criticidad || 'BAJA', 6),
            dCell(h.tipo, alt, 10),
            dCell(secRef, alt, 10),
            dCell(h.descripcion || '', alt, 55),
            dCell(h.norma_aplicable || h.articulo_vulnerado || '', alt, 15),
          ]});
        }),
      ],
    });
  }

  const dictamen = consolidado.dictamen || 'PROCEDE CON OBSERVACIONES';
  const dictColor = dictamen === 'BASES CONFORMES' ? '16A34A' : dictamen === 'NO PROCEDE EL PROCESO' ? 'DC2626' : 'D97706';
  const dictFill  = dictamen === 'BASES CONFORMES' ? 'F0FDF4' : dictamen === 'NO PROCEDE EL PROCESO' ? 'FEF2F2' : 'FFFBEB';

  const sections = [];

  // Portada
  sections.push(
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 2400, after: 400 }, children: [new TextRun({ text: 'INFORME DE REVISIÓN DE BASES', bold: true, size: 52, color: '1E3A5F' })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 200 }, children: [new TextRun({ text: 'LICITACIÓN PÚBLICA', bold: true, size: 36, color: '374151' })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 600 }, children: [new TextRun({ text: 'Ley N° 32069  ·  D.S. N° 009-2025-EF mod. D.S. 001-2026-EF  ·  Directiva 003-2025-OECE-CD  ·  Directiva 007-2025-OECE-CD', size: 24, color: '6B7280', italics: true })] }),
    gap(400),
    infoTable([
      ['Campo', 'Información del Proceso'],
      ['Proceso / N° Licitación', proceso],
      ['Entidad Convocante', entidad || '—'],
      ['Tipo de Obra', {
        areas_verdes: 'Áreas Verdes y Plazas', vial: 'Pavimentación y Vías',
        saneamiento: 'Saneamiento', edificaciones: 'Edificaciones',
        electrico: 'Eléctrico',
      }[tipoObra] || 'Genérico'],
      ['Valor Referencial', valor || '—'],
      ['Documentos analizados', String(resultados.reduce((s, r) => s + (r.archivos || 0), 0))],
      ['Sistema', 'REVISOR-ET v1.0 — Módulo Revisor Bases (revisión asistida por IA – carácter referencial)'],
    ]),
    gap(600),
  );

  // 1. Resumen ejecutivo — párrafo calculado dinámicamente desde los conteos reales
  const totalDocs = resultados.reduce((s, r) => s + (r.archivos || 0), 0);
  const resumenDinamico = `Se analizaron ${resultados.length} grupo${resultados.length !== 1 ? 's' : ''} de documentos (${totalDocs} archivo${totalDocs !== 1 ? 's' : ''} en total). Se identificaron ${todosHallazgos.length} observación${todosHallazgos.length !== 1 ? 'es' : ''} en total: ${alta.length} de criticidad ALTA, ${media.length} de criticidad MEDIA y ${baja.length} de criticidad BAJA.`;
  sections.push(
    new Paragraph({ heading: HeadingLevel.HEADING_1, text: '1. RESUMEN EJECUTIVO', spacing: { after: 200 } }),
    new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: resumenDinamico, size: 20, bold: false })] }),
    ...(consolidado.resumen_ejecutivo ? [new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: consolidado.resumen_ejecutivo, size: 20, italics: true, color: '374141' })] })] : []),
    gap(300),
    new Paragraph({ heading: HeadingLevel.HEADING_2, text: '1.1  Estadísticas de Observaciones', spacing: { before: 300, after: 150 } }),
    new Table({
      width: { size: 60, type: WidthType.PERCENTAGE },
      borders: makeBorders('DDDDDD'),
      rows: [
        new TableRow({ tableHeader: true, children: [hCell('Criticidad'), hCell('Cantidad')] }),
        new TableRow({ children: [new TableCell({ shading: { fill: 'FEE2E2', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'ALTA', color: 'DC2626', bold: true, size: 18 })] })] }), dCell(String(alta.length))] }),
        new TableRow({ children: [new TableCell({ shading: { fill: 'FEF3C7', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'MEDIA', color: 'D97706', bold: true, size: 18 })] })] }), dCell(String(media.length))] }),
        new TableRow({ children: [new TableCell({ shading: { fill: 'DBEAFE', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'BAJA', color: '2563EB', bold: true, size: 18 })] })] }), dCell(String(baja.length))] }),
        new TableRow({ children: [new TableCell({ shading: { fill: 'F1F5F9', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'TOTAL', bold: true, size: 18 })] })] }), dCell(String(todosHallazgos.length))] }),
      ],
    }),
    gap(300),
  );

  // 2. Dictamen
  sections.push(
    gap(600),
    new Paragraph({ heading: HeadingLevel.HEADING_1, text: '2. DICTAMEN', spacing: { after: 200 } }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: makeBorders(dictColor),
      rows: [new TableRow({ children: [new TableCell({
        shading: { fill: dictFill, type: ShadingType.CLEAR, color: 'auto' },
        children: [
          new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: dictamen, bold: true, size: 36, color: dictColor })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120 }, children: [new TextRun({ text: consolidado.justificacion_dictamen || '', size: 20, color: '374151' })] }),
        ],
      })] })],
    }),
    gap(400),
  );

  // ── Separar resultados por categoría ──
  const ET_GRUPOS   = ['ET_RESUMEN','ET_EETT','ET_MEMORIA','ET_PRESUPUESTO','ET_METRADOS','ET_ESTUDIOS','ET_PLANOS','ET_FORMULA','ET_CALCULO','ET_CRONOGRAMA','ET_COMPL_ET'];
  const BASES_PROCS = ['COMPL_BASES','MERCADO'];
  const basesGrpResults  = resultados.filter(r => BASES_PROCS.includes(r.grupo));
  const etGrpResults     = resultados.filter(r => ET_GRUPOS.includes(r.grupo));
  const cruceResult      = resultados.find(r => r.grupo === 'ET_BASES');

  function seaceBlock(h, i) {
    const textoSeace = h.texto_formulacion || h.texto_observacion;
    if (!textoSeace) return [];
    return [
      new Paragraph({ spacing: { before: 200, after: 60 }, children: [
        new TextRun({ text: `${h.id || `B${String(i+1).padStart(3,'0')}`} — ${h.tipo || ''} [${h.criticidad || ''}]`, bold: true, size: 17, color: '1E3A5F' }),
        new TextRun({ text: h.seccion ? `  ·  ${h.seccion}` : '', size: 16, color: '6B7280' }),
      ]}),
      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        borders: makeBorders('CCCCCC'),
        rows: [
          new TableRow({ children: [
            new TableCell({ width: { size: 15, type: WidthType.PERCENTAGE }, shading: { fill: 'F1F5F9', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'Norma', bold: true, size: 17 })] })] }),
            new TableCell({ children: [new Paragraph({ children: [new TextRun({ text: h.norma_aplicable || h.articulo_vulnerado || '—', size: 17 })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ shading: { fill: 'FFF7ED', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'Texto SEACE', bold: true, size: 17, color: 'D97706' })] })] }),
            new TableCell({ shading: { fill: 'FFFBEB', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: textoSeace, size: 17 })] })] }),
          ]}),
        ],
      }),
      gap(120),
    ];
  }

  // ── SECCIÓN 1: Hallazgos de Bases del Proceso ──
  if (basesGrpResults.length > 0) {
    sections.push(
      gap(600),
      new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, spacing: { after: 200 }, children: [new TextRun({ text: '1. HALLAZGOS DE BASES DEL PROCESO', bold: true, size: 32, color: '1E3A5F' })] }),
    );
    let bNum = 0;
    for (const r of basesGrpResults) {
      bNum++;
      const cfg = BASES_CONFIG[r.grupo];
      const lbl = cfg ? cfg.label : r.grupo;
      const hallazgosGrp = r.hallazgos || [];
      sections.push(
        new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 300, after: 150 }, children: [new TextRun({ text: `1.${bNum}  ${lbl}`, bold: true, size: 26, color: '1E3A5F' })] }),
        new Paragraph({ spacing: { after: 150 }, children: [new TextRun({ text: r.resumen || '', size: 18, italics: true, color: '374151' })] }),
        hallazgosBasesTable(hallazgosGrp),
        ...notasTransparencia(r),
        gap(150),
      );
      // Textos SEACE inline después de cada grupo de bases
      const conTextoGrp = hallazgosGrp.filter(h => h.texto_formulacion || h.texto_observacion);
      if (conTextoGrp.length > 0) {
        sections.push(
          new Paragraph({ heading: HeadingLevel.HEADING_3, spacing: { before: 200, after: 100 }, children: [new TextRun({ text: `Textos para SEACE — ${lbl}`, bold: true, size: 22, color: 'D97706' })] }),
          new Paragraph({ spacing: { after: 120 }, children: [new TextRun({ text: 'Los siguientes textos pueden ser copiados directamente al sistema SEACE.', size: 17, italics: true, color: '6B7280' })] }),
        );
        conTextoGrp.forEach((h, i) => sections.push(...seaceBlock(h, i)));
        sections.push(gap(200));
      }
    }
  }

  // ── SECCIÓN 2: Hallazgos del Expediente Técnico Referencial ──
  if (etGrpResults.length > 0) {
    sections.push(
      gap(600),
      new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, spacing: { after: 200 }, children: [new TextRun({ text: '2. HALLAZGOS DEL EXPEDIENTE TÉCNICO REFERENCIAL', bold: true, size: 32, color: '1E3A5F' })] }),
    );
    let eNum = 0;
    for (const r of etGrpResults) {
      eNum++;
      const cfg = BASES_CONFIG[r.grupo];
      const lbl = cfg ? cfg.label.replace('ET Referencial — ', '') : r.grupo;
      sections.push(
        new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 300, after: 150 }, children: [new TextRun({ text: `2.${eNum}  ${lbl}`, bold: true, size: 26, color: '065F46' })] }),
        new Paragraph({ spacing: { after: 150 }, children: [new TextRun({ text: r.resumen || '', size: 18, italics: true, color: '374151' })] }),
        hallazgosBasesTable(r.hallazgos || []),
        ...notasTransparencia(r),
        gap(200),
      );
    }
  }

  // ── SECCIÓN 3: Dictamen de Consistencia ET vs Bases ──
  if (cruceResult) {
    const dcColor = cruceResult.dictamen_consistencia === 'CONFORME' ? '16A34A'
      : cruceResult.dictamen_consistencia === 'NO RECOMENDABLE' ? 'DC2626' : 'D97706';
    const dcFill  = cruceResult.dictamen_consistencia === 'CONFORME' ? 'F0FDF4'
      : cruceResult.dictamen_consistencia === 'NO RECOMENDABLE' ? 'FEF2F2' : 'FFFBEB';
    sections.push(
      gap(600),
      new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, spacing: { after: 200 }, children: [new TextRun({ text: '3. DICTAMEN DE CONSISTENCIA ET vs BASES', bold: true, size: 32, color: '7C3AED' })] }),
    );
    if (cruceResult.dictamen_consistencia) {
      sections.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          borders: makeBorders(dcColor),
          rows: [new TableRow({ children: [new TableCell({
            shading: { fill: dcFill, type: ShadingType.CLEAR, color: 'auto' },
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 80 }, children: [new TextRun({ text: cruceResult.dictamen_consistencia, bold: true, size: 32, color: dcColor })] }),
              new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [new TextRun({ text: cruceResult.justificacion_dictamen || '', size: 18, color: '374151' })] }),
            ],
          })]})],
        }),
        gap(200),
      );
    }
    sections.push(
      new Paragraph({ spacing: { after: 150 }, children: [new TextRun({ text: cruceResult.resumen || '', size: 18, italics: true, color: '374151' })] }),
      hallazgosBasesTable(cruceResult.hallazgos || []),
      ...notasTransparencia(cruceResult),
      gap(200),
    );
  }

  // ── Nota final ──
  sections.push(
    gap(600),
    new Paragraph({ heading: HeadingLevel.HEADING_1, text: '4. NOTA IMPORTANTE', spacing: { after: 200 } }),
    new Paragraph({ children: [new TextRun({ text: 'Este informe ha sido generado automáticamente mediante inteligencia artificial (REVISOR-ET v1.0 — Módulo Revisor Bases) a partir del contenido textual extraído de los documentos analizados. Las observaciones identificadas deben ser validadas por un profesional especialista en contrataciones del Estado antes de ser presentadas formalmente. Este documento tiene carácter referencial y no reemplaza la asesoría legal o técnica formal establecida en la Ley N° 32069 y su Reglamento.', size: 18, color: '6B7280', italics: true })] }),
  );

  const doc = new Document({ sections: [{ properties: {}, children: sections }] });
  return Packer.toBuffer(doc);
}

// ─── Export Solo Bases ────────────────────────────────────────────────────────

app.post('/api/export-solo-bases', async (req, res) => {
  const { proceso = '', entidad = '', valor = '', tipoObra = '', hallazgos = [], resumen = '' } = req.body;
  try {
    const buffer = await generateSoloBasesDocx(proceso, entidad, valor, tipoObra, hallazgos, resumen);
    const safe = proceso.replace(/[^\w\s-]/g, '').replace(/\s+/g, '_').substring(0, 60);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="Bases_${safe || 'proceso'}.docx"`);
    res.send(buffer);
  } catch (err) {
    console.error('[export-solo-bases]', err);
    res.status(500).json({ error: err.message });
  }
});

async function generateSoloBasesDocx(proceso, entidad, valor, tipoObra, hallazgos, resumen) {
  const gap = (n = 200) => new Paragraph({ text: '', spacing: { after: n } });

  const TIPO_LABEL = { areas_verdes: 'Áreas Verdes y Plazas', vial: 'Pavimentación y Vías', saneamiento: 'Saneamiento', edificaciones: 'Edificaciones', electrico: 'Eléctrico' };
  const CRIT_COLORS = { ALTA: 'DC2626', MEDIA: 'D97706', BAJA: '2563EB' };
  const CRIT_FILLS  = { ALTA: 'FEE2E2', MEDIA: 'FEF3C7', BAJA: 'DBEAFE' };

  const alta  = hallazgos.filter(h => h.criticidad === 'ALTA');
  const media = hallazgos.filter(h => h.criticidad === 'MEDIA');
  const baja  = hallazgos.filter(h => h.criticidad === 'BAJA');

  const fecha = new Date().toLocaleDateString('es-PE', { year: 'numeric', month: 'long', day: 'numeric' });

  const sections = [];

  // ── Portada ──
  sections.push(
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 2400, after: 300 }, children: [
      new TextRun({ text: 'INFORME DE REVISIÓN DE BASES', bold: true, size: 52, color: '1E3A5F' }),
    ]}),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 200 }, children: [
      new TextRun({ text: 'Análisis de Bases del Proceso — Prompt 2 OSCE', bold: true, size: 32, color: '374151' }),
    ]}),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 600 }, children: [
      new TextRun({ text: 'Ley N° 32069  ·  D.S. N° 009-2025-EF mod. D.S. 001-2026-EF  ·  Directiva 003-2025-OECE-CD', size: 22, color: '6B7280', italics: true }),
    ]}),
    gap(400),
    infoTable([
      ['Campo', 'Información del Proceso'],
      ['Proceso / N° Licitación', proceso],
      ['Entidad Convocante', entidad || '—'],
      ['Tipo de Obra', TIPO_LABEL[tipoObra] || 'Genérico'],
      ['Valor Referencial', valor || '—'],
      ['Fecha de Análisis', fecha],
      ['Elaborado por', 'COSMETAL INGENIERÍA'],
      ['Sistema', 'REVISOR-ET v1.0 — Módulo Revisor Bases (revisión asistida por IA)'],
    ]),
    gap(800),
  );

  // ── Sección 1: Observaciones identificadas ──
  sections.push(
    new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, spacing: { after: 200 }, children: [
      new TextRun({ text: '1. OBSERVACIONES Y CONSULTAS IDENTIFICADAS', bold: true, size: 32, color: '1E3A5F' }),
    ]}),
    new Paragraph({ spacing: { after: 200 }, children: [
      new TextRun({ text: `Total: ${hallazgos.length} observación${hallazgos.length !== 1 ? 'es' : ''} — ALTA: ${alta.length} · MEDIA: ${media.length} · BAJA: ${baja.length}`, size: 18, color: '374151' }),
    ]}),
  );

  if (hallazgos.length === 0) {
    sections.push(new Paragraph({ children: [new TextRun({ text: 'No se identificaron observaciones en los documentos analizados.', size: 20, italics: true, color: '6B7280' })] }));
  } else {
    sections.push(new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: makeBorders('DDDDDD'),
      rows: [
        new TableRow({ tableHeader: true, children: [
          hCell('ID', '1E3A5F', 4), hCell('Crit.', '1E3A5F', 6), hCell('Tipo', '1E3A5F', 10),
          hCell('Sección / Numeral', '1E3A5F', 10), hCell('Descripción del Hallazgo', '1E3A5F', 34),
          hCell('Norma Aplicable', '1E3A5F', 15), hCell('Corrección Sugerida / Texto SEACE', '1E3A5F', 21),
        ]}),
        ...hallazgos.map((h, i) => {
          const alt = i % 2 === 0 ? 'FFFFFF' : 'F8FAFC';
          const crit = h.criticidad || 'BAJA';
          const color = CRIT_COLORS[crit] || '6B7280';
          const fill  = CRIT_FILLS[crit]  || 'F3F4F6';
          const secRef = [h.seccion, h.numeral, h.literal].filter(Boolean).join(' · ') || '';
          const corr = h.texto_formulacion || h.texto_observacion || h.correccion_sugerida || '—';
          return new TableRow({ children: [
            dCell(h.id || `B${String(i + 1).padStart(3, '0')}`, alt, 4),
            new TableCell({ width: { size: 6, type: WidthType.PERCENTAGE }, shading: { fill, type: ShadingType.CLEAR, color: 'auto' }, children: [
              new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: crit, color, bold: true, size: 15 })] }),
            ]}),
            dCell(h.tipo || '', alt, 10),
            dCell(secRef, alt, 10),
            dCell(h.descripcion || '', alt, 34),
            dCell(h.norma_aplicable || h.articulo_vulnerado || '', alt, 15),
            dCell(corr, alt, 21),
          ]});
        }),
      ],
    }));
  }

  // ── Sección 2: Resumen Ejecutivo ──
  sections.push(
    gap(400),
    new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, spacing: { after: 200 }, children: [
      new TextRun({ text: '2. RESUMEN EJECUTIVO', bold: true, size: 32, color: '1E3A5F' }),
    ]}),
    new Paragraph({ spacing: { after: 240 }, children: [new TextRun({ text: resumen || 'No disponible.', size: 20 })] }),
    gap(200),
    new Table({
      width: { size: 50, type: WidthType.PERCENTAGE },
      borders: makeBorders('DDDDDD'),
      rows: [
        new TableRow({ tableHeader: true, children: [hCell('Criticidad'), hCell('Cantidad')] }),
        new TableRow({ children: [
          new TableCell({ shading: { fill: 'FEE2E2', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'ALTA', color: 'DC2626', bold: true, size: 18 })] })] }),
          dCell(String(alta.length)),
        ]}),
        new TableRow({ children: [
          new TableCell({ shading: { fill: 'FEF3C7', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'MEDIA', color: 'D97706', bold: true, size: 18 })] })] }),
          dCell(String(media.length)),
        ]}),
        new TableRow({ children: [
          new TableCell({ shading: { fill: 'DBEAFE', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'BAJA', color: '2563EB', bold: true, size: 18 })] })] }),
          dCell(String(baja.length)),
        ]}),
        new TableRow({ children: [
          new TableCell({ shading: { fill: 'F1F5F9', type: ShadingType.CLEAR, color: 'auto' }, children: [new Paragraph({ children: [new TextRun({ text: 'TOTAL', bold: true, size: 18 })] })] }),
          dCell(String(hallazgos.length)),
        ]}),
      ],
    }),
    gap(600),
    new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { after: 200 }, children: [
      new TextRun({ text: '3. NOTA IMPORTANTE', size: 28, bold: true, color: '6B7280' }),
    ]}),
    new Paragraph({ children: [new TextRun({ text: 'Este informe fue generado automáticamente mediante inteligencia artificial (REVISOR-ET v1.0 — Módulo Revisor Bases) a partir del contenido textual extraído de los documentos de bases. Las observaciones deben ser validadas por un especialista en contrataciones del Estado antes de ser presentadas formalmente. Carácter referencial — no reemplaza asesoría legal o técnica.', size: 18, color: '6B7280', italics: true })] }),
  );

  const doc = new Document({ sections: [{ properties: {}, children: sections }] });
  return Packer.toBuffer(doc);
}

// ─── Detector de Tipo de Obra (Corrección 3) ─────────────────────────────────

const TIPO_KEYWORDS = {
  vial:          ['pavimento','asfalto','carpeta asfáltica','calzada','berma','carretera','pista','subrasante','base granular','sub-base','aashto','cbr','pavimentación'],
  saneamiento:   ['desagüe','desague','alcantarillado','alcantarilla','buzón','buzon','colector','ptar','agua potable','tubería pvc','tuberia pvc','reservorio','captación','captacion','red de agua','red de desagüe'],
  electrico:     ['tensión','tension','kv','transformador','conductor','subestación','subestacion','alumbrado','luminaria','poste','tablero eléctrico','tablero electrico','media tensión','baja tensión','cne'],
  edificaciones: ['columna','losa','zapata','tabique','techo','pabellón','pabellon','aulas','aula','muro de albañilería','muro de albanileria','viga','cimentación','cimentacion','colegio','posta','local comunal'],
  areas_verdes:  ['grass','jardín','jardin','arborización','arborizacion','riego','parque','plaza','plazuela','sardinel','vegetación','vegetacion','árbol','arbol','arbusto','xerofíticas','xerofiticas','goteo'],
};

function detectTipoObraFromText(text) {
  const lower = (text || '').toLowerCase();
  const counts = {};
  for (const [tipo, keys] of Object.entries(TIPO_KEYWORDS)) {
    let n = 0;
    for (const kw of keys) {
      const re = new RegExp(`\\b${kw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`, 'gi');
      const m = lower.match(re);
      if (m) n += m.length;
    }
    counts[tipo] = n;
  }
  const sorted = Object.entries(counts).sort((a, b) => b[1] - a[1]);
  const top = sorted[0];
  const second = sorted[1];
  // Si no hay coincidencias o la diferencia con el segundo es mínima, devolver desconocido
  if (!top || top[1] === 0) return { tipoDetectado: 'desconocido', counts };
  if (second && top[1] - second[1] < 2 && top[1] < 3) return { tipoDetectado: 'desconocido', counts };
  return { tipoDetectado: top[0], counts };
}

app.post('/api/detect-tipo-obra', (req, res, next) => {
  upload.array('files', 5)(req, res, err => {
    if (err) {
      console.error('[detect-tipo-obra:multer]', err.code, err.message);
      return res.status(400).json({ error: `Error al subir archivos: ${err.message}` });
    }
    next();
  });
}, async (req, res) => {
  const files = req.files || [];
  if (files.length === 0) {
    return res.json({ tipoDetectado: 'desconocido', counts: {}, paginasLeidas: 0 });
  }
  try {
    let combinedText = '';
    let paginasLeidas = 0;
    for (const f of files) {
      const ext = path.extname(f.originalname).toLowerCase();
      if (['.jpg', '.jpeg', '.png'].includes(ext)) continue;
      const extracted = await extractTextSmart(f.buffer, f.originalname, 3);
      if (extracted.text) {
        combinedText += '\n' + extracted.text;
        paginasLeidas += 3;
      }
      if (combinedText.length > 8000) break;
    }
    const { tipoDetectado, counts } = detectTipoObraFromText(combinedText);
    console.log(`[detect-tipo-obra] tipo=${tipoDetectado} counts=${JSON.stringify(counts)} archivos=${files.length}`);
    res.json({ tipoDetectado, counts, paginasLeidas });
  } catch (err) {
    console.error('[detect-tipo-obra]', err.message);
    res.status(500).json({ error: err.message });
  }
});

// ─── Global error handler — convierte errores de multer y Express a JSON ─────

app.use((err, req, res, next) => {
  const status = err.status || err.statusCode || 500;
  console.error('[express-error]', err.code || '', err.message);
  if (!res.headersSent) {
    res.status(status).json({
      error: err.message || 'Error interno del servidor',
      hallazgos: [],
      resumen: `Error del servidor: ${err.message}`,
    });
  }
});

// ─── Start ────────────────────────────────────────────────────────────────────

const PORT = process.env.PORT || 3000;
const server = app.listen(PORT, () => {
  console.log(`\nREVISOR-ET listo en http://localhost:${PORT}`);
  console.log(`[REVISOR-ET] MAX_CHARS=${MAX_CHARS} (texto enviado a Ollama tras capTextForAbacus: máx. ${ABACUS_CONTENT_MAX_WORDS} palabras, inicio+fin si excede)`);
  const apiKey = process.env.GEMINI_API_KEY;
  console.log(`[REVISOR-ET] API KEY (GEMINI): ${apiKey ? apiKey.slice(0, 20) + '...' : 'NO CARGADA ⚠️'}`);
});

// --- CONFIGURACIÓN DE TIMEOUTS PARA ARCHIVOS GRANDES (300MB) ---
// Establecemos 10 minutos para dar tiempo a la subida y al análisis multimodal
server.timeout = 600000; 
server.keepAliveTimeout = 600000;
server.headersTimeout = 610000; // Un poco más que el keepAlive
