const sheetsService = require('../services/sheetsService');
const driveService = require('../services/driveService');
const dateUtils = require('../utils/dateUtils');
const progressService = require('../services/progressStateService'); // Añadir esta línea
const workflowNotificationService = require('../services/workflowNotificationService');

const ESTADOS_GENERALES = Object.freeze({
  EN_PROCESO: 'En proceso',
  TERMINADO: 'Terminado',
  ENVIADO_REVISION: 'Enviado a revisión',
  APROBADO_PARCIAL: 'Aprobado parcialmente',
  APROBADO: 'Aprobado'
});

const ESTADOS_FORMULARIO = Object.freeze({
  EN_PROGRESO: 'En progreso',
  COMPLETADO: 'Completado',
  ENVIADO_REVISION: 'Enviado a revisión',
  APROBADO: 'Aprobado',
  REQUIERE_CORRECCIONES: 'Requiere correcciones'
});

function getUploadedFile(req, fieldName) {
  if (req.files && Array.isArray(req.files[fieldName]) && req.files[fieldName].length > 0) {
    return req.files[fieldName][0];
  }

  if (req.file && req.file.fieldname === fieldName) {
    return req.file;
  }

  return null;
}

function isValidImage(file) {
  return Boolean(file && typeof file.mimetype === 'string' && file.mimetype.startsWith('image/'));
}

function isValidImageOrPdf(file) {
  if (!file) return false;
  const mime = typeof file.mimetype === 'string' ? file.mimetype.toLowerCase() : '';
  const name = typeof file.originalname === 'string' ? file.originalname.toLowerCase() : '';
  return Boolean(
    mime.startsWith('image/') ||
    mime === 'application/pdf' ||
    mime.includes('pdf') ||
    mime === 'application/x-pdf' ||
    (mime === 'application/octet-stream' && name.endsWith('.pdf')) ||
    name.endsWith('.pdf') ||
    name.endsWith('.jpg') ||
    name.endsWith('.jpeg') ||
    name.endsWith('.png')
  );
}

// Sistema de caché para ETAPAS
const etapasCache = {
  datos: null,
  ultimaActualizacion: null,
  ttl: 60000, // 1 minuto (en lugar de 5)

  valido() {
    return this.datos && (Date.now() - this.ultimaActualizacion < this.ttl);
  },

  async refresh() {
    try {
      console.log('🔄 Actualizando caché de ETAPAS...');
      const client = sheetsService.getClient();
      const response = await client.spreadsheets.values.get({
        spreadsheetId: sheetsService.spreadsheetId,
        range: 'ETAPAS!A:K'
      });
      this.datos = response.data.values || [];
      this.ultimaActualizacion = Date.now();
      console.log(`✅ Caché de ETAPAS actualizada con ${this.datos.length} filas`);
      return true;
    } catch (error) {
      console.error('❌ Error al actualizar caché de ETAPAS:', error);
      return false;
    }
  }
};

// Función para obtener datos de ETAPAS usando caché
async function getEtapas(fuerzaRefresh = false) {
  if (fuerzaRefresh || !etapasCache.valido()) {
    await etapasCache.refresh();
  }
  return etapasCache.datos;
}

async function appendWorkflowHistory({ idSolicitud, userId, role, action, previousStage, previousState }) {
  const fields = sheetsService.fieldDefinitions.HISTORIAL_ETAPAS;
  const row = {
    id_historial: await sheetsService.getLastId('HISTORIAL_ETAPAS') + 1,
    id_solicitud: idSolicitud,
    etapa: previousStage,
    accion: action,
    estado_anterior: previousState || 'borrador',
    estado_nuevo: 'pendiente',
    rol_actor: role || 'solicitante',
    fecha: new Date().toISOString(),
    comentario: '',
    id_usuario_actor: userId
  };

  await sheetsService.getClient().spreadsheets.values.append({
    spreadsheetId: sheetsService.spreadsheetId,
    range: 'HISTORIAL_ETAPAS!A2:J',
    valueInputOption: 'RAW',
    insertDataOption: 'INSERT_ROWS',
    resource: { values: [fields.map((field) => row[field] ?? '')] }
  });
}

async function getUserRoleInfo(userId) {
  if (!userId) {
    return { role: '', isAdmin: false, email: '' };
  }

  const rows = await sheetsService.getUsers();
  const normalizedUserId = String(userId).trim();
  const matchingRows = rows.filter(
    (row) => String(row[0] || '').trim() === normalizedUserId
  );

  const preferredRow = matchingRows.find(
    (row) => String(row[3] || '').trim().toLowerCase() === 'admin'
  ) || matchingRows[0];

  const role = String(preferredRow?.[3] || '').trim().toLowerCase();
  const email = String(preferredRow?.[1] || '').trim().toLowerCase();
  const dependencia = String(preferredRow?.[4] || '').trim();

  return {
    role,
    isAdmin: role.toLowerCase() === 'admin',
    email,
    dependencia
  };
}

function normalizeEmailValue(value) {
  return String(value || '').trim().toLowerCase();
}

function normalizeDependencyValue(value) {
  return String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .replace(/\s+/g, ' ')
    .toLowerCase();
}

function isCoordinatorRole(role) {
  return normalizeDependencyValue(role).includes('coordinador');
}

function extractSolicitudesMetaMap(solicitudesRows = []) {
  const fields = sheetsService.fieldDefinitions?.SOLICITUDES || [];
  const coordEmailIdx = fields.indexOf('correo_coordinador');
  const applicantEmailIdx = fields.indexOf('correo_solicitante');
  const dependencyTypeIdx = fields.indexOf('dependencia_tipo');
  const schoolIdx = fields.indexOf('nombre_escuela');
  const dependencyNameIdx = fields.indexOf('nombre_dependencia');
  const map = new Map();

  for (const row of solicitudesRows) {
    const id = String(row?.[0] || '').trim();
    if (!id) continue;
    map.set(id, {
      dependencia: dependencyNameIdx >= 0 ? row[dependencyNameIdx] || '' : '',
      dependencia_tipo: dependencyTypeIdx >= 0 ? row[dependencyTypeIdx] || '' : '',
      nombre_escuela: schoolIdx >= 0 ? row[schoolIdx] || '' : '',
      nombre_dependencia: dependencyNameIdx >= 0 ? row[dependencyNameIdx] || '' : '',
      correo_coordinador: coordEmailIdx >= 0 ? normalizeEmailValue(row[coordEmailIdx]) : '',
      correo_solicitante: applicantEmailIdx >= 0 ? normalizeEmailValue(row[applicantEmailIdx]) : '',
    });
  }
  return map;
}

function canUserAccessSolicitud({ userId, userEmail, userRole, userDependency, isAdmin, creatorId, solicitudMeta }) {
  if (isAdmin) return true;
  if (String(creatorId || '').trim() === String(userId || '').trim()) return true;
  if (
    isCoordinatorRole(userRole) &&
    normalizeDependencyValue(userDependency) &&
    solicitudMeta &&
    (normalizeDependencyValue(solicitudMeta.dependencia_tipo) === 'oficinas'
      ? [solicitudMeta.nombre_dependencia]
      : normalizeDependencyValue(solicitudMeta.dependencia_tipo) === 'escuelas'
        ? [solicitudMeta.nombre_escuela]
        : [solicitudMeta.nombre_escuela, solicitudMeta.nombre_dependencia])
      .some((value) => normalizeDependencyValue(value) === normalizeDependencyValue(userDependency))
  ) {
    return true;
  }
  const normalizedEmail = normalizeEmailValue(userEmail);
  if (!normalizedEmail || !solicitudMeta) return false;
  return (
    normalizedEmail === solicitudMeta.correo_solicitante ||
    normalizedEmail === solicitudMeta.correo_coordinador
  );
}

function getDefaultEstadoFormularios() {
  return {
    '1': 'En progreso',
    '2': 'En progreso',
    '3': 'En progreso',
    '4': 'En progreso'
  };
}

function normalizeEstadoFormulario(estadoFormulario) {
  const value = String(estadoFormulario || '').trim().toLowerCase();
  if (value === 'aprobado') {
    return ESTADOS_FORMULARIO.APROBADO;
  }

  if (value === 'enviado a revisión' || value === 'enviado a revision') {
    return ESTADOS_FORMULARIO.ENVIADO_REVISION;
  }

  if (value === 'requiere correcciones') {
    return ESTADOS_FORMULARIO.REQUIERE_CORRECCIONES;
  }

  if (value === 'completado' || value === 'terminado') {
    return ESTADOS_FORMULARIO.COMPLETADO;
  }

  return ESTADOS_FORMULARIO.EN_PROGRESO;
}

function parseEstadoFormularios(rawEstadoFormularios) {
  let parsed = getDefaultEstadoFormularios();

  if (rawEstadoFormularios) {
    try {
      const candidate = typeof rawEstadoFormularios === 'string'
        ? JSON.parse(rawEstadoFormularios)
        : rawEstadoFormularios;
      if (candidate && typeof candidate === 'object') {
        parsed = {
          ...parsed,
          ...candidate
        };
      }
    } catch (error) {
      console.warn('No se pudo parsear estado_formularios, usando valores por defecto.');
    }
  }

  return parsed;
}

function getEstadoGeneralLegacy(estadoGeneral) {
  return estadoGeneral === ESTADOS_GENERALES.EN_PROCESO ? 'En progreso' : 'Completado';
}

function calculateEstadoGeneral(estadoFormularios, estadoGeneralActual = '') {
  const keys = ['1', '2', '3', '4'];
  const normalized = keys.map((key) => normalizeEstadoFormulario(estadoFormularios[key]));

  const allAprobados = normalized.every((estado) => estado === ESTADOS_FORMULARIO.APROBADO);
  if (allAprobados) {
    return ESTADOS_GENERALES.APROBADO;
  }

  const hasAprobados = normalized.some((estado) => estado === ESTADOS_FORMULARIO.APROBADO);
  if (hasAprobados) {
    return ESTADOS_GENERALES.APROBADO_PARCIAL;
  }

  const hasEnRevision = normalized.some((estado) => estado === ESTADOS_FORMULARIO.ENVIADO_REVISION);
  if (hasEnRevision) {
    return ESTADOS_GENERALES.ENVIADO_REVISION;
  }

  const allCompletados = normalized.every(
    (estado) => estado === ESTADOS_FORMULARIO.COMPLETADO
  );
  if (allCompletados) {
    return ESTADOS_GENERALES.TERMINADO;
  }

  const hasInProgress = normalized.some((estado) => estado === ESTADOS_FORMULARIO.EN_PROGRESO);
  if (hasInProgress) {
    return ESTADOS_GENERALES.EN_PROCESO;
  }

  if (estadoGeneralActual === ESTADOS_GENERALES.APROBADO_PARCIAL) {
    return ESTADOS_GENERALES.APROBADO_PARCIAL;
  }

  return ESTADOS_GENERALES.EN_PROCESO;
}

function parseComentariosPorFormulario(rawComentarios) {
  if (!rawComentarios) {
    return {};
  }

  try {
    const parsed = typeof rawComentarios === 'string'
      ? JSON.parse(rawComentarios)
      : rawComentarios;

    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
      return parsed;
    }
  } catch (error) {
    // Compatibilidad: valor antiguo de texto libre.
  }

  return {
    general: String(rawComentarios)
  };
}

function getPendingWorkflowObservations(rawComentarios) {
  if (!rawComentarios) return [];
  try {
    const parsed = typeof rawComentarios === 'string'
      ? JSON.parse(rawComentarios)
      : rawComentarios;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return [];
    return Object.values(parsed)
      .filter(Array.isArray)
      .flat()
      .filter(item => String(item?.estado || 'pendiente').trim().toLowerCase() === 'pendiente');
  } catch (error) {
    return [];
  }
}

function stringifyComentariosPorFormulario(comentarios) {
  if (!comentarios || Object.keys(comentarios).length === 0) {
    return '';
  }

  return JSON.stringify(comentarios);
}

function sanitizeFormularios(formularios) {
  if (!Array.isArray(formularios)) {
    return [];
  }

  const unique = [...new Set(formularios
    .map((f) => parseInt(f, 10))
    .filter((f) => Number.isInteger(f) && f >= 1 && f <= 4))];

  return unique.sort((a, b) => a - b);
}

function getFormulariosByEstado(estadoFormularios, allowedStates) {
  return Object.entries(estadoFormularios)
    .filter(([, estado]) => allowedStates.includes(normalizeEstadoFormulario(estado)))
    .map(([formulario]) => parseInt(formulario, 10));
}

function isFormularioRealizado(estadoFormulario) {
  const normalized = normalizeEstadoFormulario(estadoFormulario);
  return normalized !== ESTADOS_FORMULARIO.EN_PROGRESO;
}

function setEstadoFormulario(estadoFormularios, formularioId, estado) {
  estadoFormularios[String(formularioId)] = estado;
}

// Sincroniza el flujo nuevo sin eliminar los estados heredados de ETAPAS.
async function syncWorkflowStage(idSolicitud, changes = {}) {
  const client = sheetsService.getClient();
  const response = await client.spreadsheets.values.get({
    spreadsheetId: sheetsService.spreadsheetId,
    range: 'ETAPAS!A2:U'
  });
  const rows = response.data.values || [];
  const index = rows.findIndex(row => String(row[0] || '').trim() === String(idSolicitud).trim());
  if (index < 0) return false;
  const row = index + 2;
  const currentStage = rows[index][12] ?? 'solicitud';
  const nextStage = changes.etapa_codigo ?? currentStage;
  const values = {
    M: nextStage,
    N: changes.rol_responsable ?? rows[index][13] ?? 'solicitante',
    O: changes.usuario_asignado ?? rows[index][14] ?? '',
    P: changes.estado_etapa ?? rows[index][15] ?? 'borrador',
    Q: changes.fecha_inicio ?? rows[index][16] ?? new Date().toISOString(),
    R: changes.fecha_fin ?? rows[index][17] ?? '',
    S: changes.etapa_anterior ?? (nextStage !== currentStage ? currentStage : rows[index][18] ?? ''),
    T: changes.updated_at ?? new Date().toISOString(),
    U: changes.version ?? Number(rows[index][20] || 0) + 1
  };
  await client.spreadsheets.values.batchUpdate({
    spreadsheetId: sheetsService.spreadsheetId,
    resource: {
      valueInputOption: 'RAW',
      data: Object.entries(values).map(([column, value]) => ({
        range: `ETAPAS!${column}${row}`,
        values: [[value]]
      }))
    }
  });
  return true;
}

function getEstadoGeneralFromRow(row = []) {
  const rowEstadoGeneral = String(row[9] || '').trim();
  if (Object.values(ESTADOS_GENERALES).includes(rowEstadoGeneral)) {
    return rowEstadoGeneral;
  }

  const estadoFormularios = parseEstadoFormularios(row[5]);
  return calculateEstadoGeneral(estadoFormularios);
}

async function userIsAdmin(userId) {
  const { isAdmin } = await getUserRoleInfo(userId);
  return isAdmin;
}

function buildEtapaSummary(row) {
  const estadoFormularios = parseEstadoFormularios(row[5]);
  const comentariosPorFormulario = parseComentariosPorFormulario(row[10] || '');
  return {
    id_solicitud: row[0] || '',
    id_usuario: row[1] || '',
    fecha: row[2] || '',
    name: row[3] || '',
    etapa_actual: parseInt(row[4], 10) || 1,
    estado: row[9] || 'En proceso',
    nombre_actividad: row[6] || '',
    paso: parseInt(row[7], 10) || 1,
    estado_formularios: estadoFormularios,
    estado_general: getEstadoGeneralFromRow(row),
    comentarios: row[10] || '',
    comentarios_por_formulario: comentariosPorFormulario,
    formularios_en_revision: getFormulariosByEstado(estadoFormularios, [ESTADOS_FORMULARIO.ENVIADO_REVISION]),
    formularios_aprobados: getFormulariosByEstado(estadoFormularios, [ESTADOS_FORMULARIO.APROBADO]),
    formularios_con_correcciones: getFormulariosByEstado(estadoFormularios, [ESTADOS_FORMULARIO.REQUIERE_CORRECCIONES])
  };
}

/**
 * Guarda el progreso de un formulario
*/

const guardarProgreso = async (req, res) => {
  let requestData = req.body || {};
  if (typeof requestData.formData === 'string') {
    try {
      requestData = {
        ...requestData,
        ...JSON.parse(requestData.formData)
      };
    } catch (error) {
      console.warn('No se pudo parsear formData en guardarProgreso, se usarán campos directos de req.body');
    }
  } else if (requestData.formData && typeof requestData.formData === 'object') {
    requestData = {
      ...requestData,
      ...requestData.formData
    };
  }

  // Extraer nombre_actividad explícitamente para asegurar que se capture correctamente
  const { id_solicitud, paso, hoja, id_usuario, name, nombre_actividad, ...restFormData } = requestData;
  // Reconstruir formData incluyendo nombre_actividad explícitamente
  const formData = { nombre_actividad, ...restFormData };

  // Compatibilidad de nombres para el nuevo campo de programa
  // Frontend puede enviar tipo_programa/proceso mientras el modelo usa programa
  if (!formData.programa) {
    formData.programa = formData.tipo_programa || formData.proceso || '';
  }

  if (!formData.entradas_diseño) {
    formData.entradas_diseño = formData.entradas_diseño ||  formData.entrada_diseno || '';
  }

  // Compatibilidad de nombres para valor de inscripción
  if (!formData.valor_inscripcion) {
    formData.valor_inscripcion =
      formData.valorInscripcion ||
      formData.inscripcion ||
      formData.valor_inscripcion_individual ||
      formData.valorInscripcionIndividual ||
      '';
  }

  // Compatibilidad de nombres para imprevistos_porcentaje (typo histórico: imprevistos_procentaje)
  if (
    formData.imprevistos_porcentaje === undefined ||
    formData.imprevistos_porcentaje === null ||
    formData.imprevistos_porcentaje === ''
  ) {
    formData.imprevistos_porcentaje =
      formData.imprevistos_procentaje ||
      formData.imprevistosPorcentaje ||
      '';
  }


  const piezaGrafica = getUploadedFile(req, 'pieza_grafica');
  const archivoFondoComun = getUploadedFile(req, 'soporte') || getUploadedFile(req, 'url_soporte_fondo') || getUploadedFile(req, 'archivo_fondo_comun');

  console.log('Recibiendo datos para guardar progreso:', { id_solicitud, paso, hoja, id_usuario, name });
  console.log('Datos del formulario:', formData);
  console.log('Archivo adjunto (legacy req.file):', req.file);
  console.log('Archivos recibidos (req.files):', req.files ? Object.keys(req.files) : []);
  console.log('pieza_grafica detectada:', piezaGrafica ? {
    originalname: piezaGrafica.originalname,
    mimetype: piezaGrafica.mimetype,
    size: piezaGrafica.size
  } : null);
  console.log('archivo_fondo_comun detectado:', archivoFondoComun ? {
    originalname: archivoFondoComun.originalname,
    mimetype: archivoFondoComun.mimetype,
    size: archivoFondoComun.size
  } : null);

  const parsedPaso = parseInt(paso, 10);
  const parsedHoja = parseInt(hoja, 10);

  if (isNaN(parsedPaso) || isNaN(parsedHoja)) {
    console.error('Paso u Hoja no válida: no son números');
    return res.status(400).json({ error: 'Paso u Hoja no válida' });
  }

  const sheetName = getSheetName(parsedHoja);
  if (!sheetName) {
    return res.status(400).json({ error: 'Hoja no válida' });
  }

  try {
    // Obtener la definición del modelo para la hoja específica
    const model = sheetsService.models[sheetName];
    if (!model) {
      return res.status(400).json({ error: `Modelo no encontrado para la hoja ${sheetName}` });
    }

    // Obtener las columnas específicas para el paso actual
    const columnasPaso = model.columnMappings[parsedPaso];
    if (!columnasPaso || columnasPaso.length === 0) {
      console.warn(`No hay mapeo de columnas definido para la hoja ${sheetName}, paso ${parsedPaso}`);
      // Considerar si se debe devolver un error o simplemente no hacer nada
      return res.status(200).json({ success: true, message: 'No hay columnas definidas para este paso.' });
    }

    const allFields = model.fields;
    const columnaInicialLetra = columnasPaso[0];
    const columnaFinalLetra = columnasPaso[columnasPaso.length - 1];

    // Convertir letras de columna a índices (0-based)
    const colIndexToLetter = (index) => {
      let temp, letter = '';
      while (index >= 0) {
        temp = index % 26;
        letter = String.fromCharCode(temp + 65) + letter;
        index = Math.floor(index / 26) - 1;
      }
      return letter;
    };
    const letterToColIndex = (letter) => {
      let index = 0, length = letter.length;
      for (let i = 0; i < length; i++) {
        index = index * 26 + letter.charCodeAt(i) - 64;
      }
      return index - 1;
    };

    const columnaInicialIndex = letterToColIndex(columnaInicialLetra);
    const columnaFinalIndex = letterToColIndex(columnaFinalLetra);

    // Crear un array de valores ordenado según las columnas definidas en allFields
    // Incluirá celdas vacías para las columnas no relevantes para este paso
    const valoresOrdenados = [];
    for (let i = columnaInicialIndex; i <= columnaFinalIndex; i++) {
      const fieldName = allFields[i]; // Obtener el nombre del campo esperado para esta columna
      // Buscar el valor correspondiente en formData
      const value = formData.hasOwnProperty(fieldName) ? (formData[fieldName] ?? '').toString() : ''; 
      valoresOrdenados.push(value);
    }
    
    // Manejar pieza gráfica si existe y si la columna está en el rango actual
    const piezaGraficaFieldName = 'pieza_grafica'; 
    const piezaGraficaColIndex = allFields.indexOf(piezaGraficaFieldName);
    let piezaGraficaUrl = '';
    if (piezaGrafica) {
      try {
        console.log('🖼️ Procesando pieza_grafica para subida a Drive...');
        if (!isValidImage(piezaGrafica)) {
          return res.status(400).json({
            success: false,
            error: 'El campo pieza_grafica solo acepta imágenes'
          });
        }

        piezaGraficaUrl = await driveService.uploadFile(piezaGrafica);
        console.log('✅ pieza_grafica subida a Drive:', piezaGraficaUrl);
        // Si la columna de pieza gráfica está dentro del rango de este paso, actualizar el valor
        if (piezaGraficaColIndex >= columnaInicialIndex && piezaGraficaColIndex <= columnaFinalIndex) {
          valoresOrdenados[piezaGraficaColIndex - columnaInicialIndex] = piezaGraficaUrl;
          console.log(`✅ URL pieza_grafica escrita en índice relativo ${piezaGraficaColIndex - columnaInicialIndex}`);
        } else {
          console.log(`ℹ️ pieza_grafica subida pero no escrita en este paso. Columna absoluta=${piezaGraficaColIndex}, rango actual=${columnaInicialIndex}-${columnaFinalIndex}`);
        }
      } catch (error) {
        console.error('Error al subir la pieza gráfica a Google Drive:', error);
        // Considerar si devolver un error o continuar sin la URL
        // return res.status(500).json({ error: 'Error al subir la pieza gráfica' });
      }
    } else if (sheetName === 'SOLICITUDES') {
      console.log('ℹ️ No se recibió archivo en el campo pieza_grafica para esta solicitud/paso.');
    }

    // Manejar archivo de fondo común / soporte (imagen/pdf) y guardar URL en archivo_fondo_comun y url_soporte_fondo
    let uploadedArchivoFondoComunUrl = null;
    const archivoFondoComunFieldName = 'archivo_fondo_comun';
    const archivoFondoComunColIndex = allFields.indexOf(archivoFondoComunFieldName);
    const urlSoporteFondoColIndex = allFields.indexOf('url_soporte_fondo');
    if (archivoFondoComun) {
      try {
        console.log('📎 Procesando archivo soporte fondo común para subida a Drive...', {
          originalname: archivoFondoComun.originalname,
          mimetype: archivoFondoComun.mimetype,
          size: archivoFondoComun.size
        });
        if (!isValidImageOrPdf(archivoFondoComun)) {
          return res.status(400).json({
            success: false,
            error: 'El campo soporte solo acepta archivos PDF o imágenes'
          });
        }

        const archivoFondoComunUrl = await driveService.uploadFile(archivoFondoComun);
        uploadedArchivoFondoComunUrl = archivoFondoComunUrl;
        console.log('✅ Soporte fondo común subido a Drive:', archivoFondoComunUrl);
        if (archivoFondoComunColIndex >= columnaInicialIndex && archivoFondoComunColIndex <= columnaFinalIndex) {
          valoresOrdenados[archivoFondoComunColIndex - columnaInicialIndex] = archivoFondoComunUrl;
          console.log(`✅ URL archivo_fondo_comun escrita en índice relativo ${archivoFondoComunColIndex - columnaInicialIndex}`);
        }
        if (urlSoporteFondoColIndex >= columnaInicialIndex && urlSoporteFondoColIndex <= columnaFinalIndex) {
          valoresOrdenados[urlSoporteFondoColIndex - columnaInicialIndex] = archivoFondoComunUrl;
          console.log(`✅ URL url_soporte_fondo escrita en índice relativo ${urlSoporteFondoColIndex - columnaInicialIndex}`);
        }
      } catch (error) {
        console.error('Error al subir soporte fondo común a Google Drive:', error);
      }
    } else {
      // Si no se adjuntó archivo nuevo, asegurar sincronización si vino URL existente
      const incomingSoporteUrl = (formData.url_soporte_fondo || formData.archivo_fondo_comun || (typeof formData.soporte === 'string' ? formData.soporte : '') || '').trim();
      if (incomingSoporteUrl) {
        if (archivoFondoComunColIndex >= columnaInicialIndex && archivoFondoComunColIndex <= columnaFinalIndex && !valoresOrdenados[archivoFondoComunColIndex - columnaInicialIndex]) {
          valoresOrdenados[archivoFondoComunColIndex - columnaInicialIndex] = incomingSoporteUrl;
        }
        if (urlSoporteFondoColIndex >= columnaInicialIndex && urlSoporteFondoColIndex <= columnaFinalIndex && !valoresOrdenados[urlSoporteFondoColIndex - columnaInicialIndex]) {
          valoresOrdenados[urlSoporteFondoColIndex - columnaInicialIndex] = incomingSoporteUrl;
        }
      }
    }

    console.log(`Actualizando ${sheetName}, Paso ${parsedPaso}`);
    console.log(`  Rango de columnas: ${columnaInicialLetra} a ${columnaFinalLetra} (Índices ${columnaInicialIndex} a ${columnaFinalIndex})`);
    console.log('  Valores ordenados para enviar:', valoresOrdenados);

    // DEBUG: Log específico para paso 2 y metodología
    if (parsedPaso === 2) {
      console.log('🔍 DEBUG PASO 2:');
      console.log('  allFields completo:', allFields);
      console.log('  metodologia en posición:', allFields.indexOf('metodologia'));
      console.log('  formData recibido:', formData);
      console.log('  Mapeo detallado por índice:');
      for (let i = columnaInicialIndex; i <= columnaFinalIndex; i++) {
        const fieldName = allFields[i];
        const value = formData.hasOwnProperty(fieldName) ? formData[fieldName] : '[NO ENCONTRADO]';
        console.log(`    Índice ${i} -> Campo '${fieldName}' -> Valor: '${value}'`);
      }
    }

    // DEBUG: Log específico para paso 3 y cupos
    if (parsedPaso === 3) {
      console.log('🔍 DEBUG PASO 3:');
      console.log('  allFields completo:', allFields);
      console.log('  cupo_min en posición:', allFields.indexOf('cupo_min'));
      console.log('  cupo_max en posición:', allFields.indexOf('cupo_max'));
      console.log('  formData recibido:', formData);
      console.log('  Campos específicos:');
      console.log('    cupo_min:', formData.cupo_min);
      console.log('    cupo_max:', formData.cupo_max);
      console.log('  Mapeo detallado por índice:');
      for (let i = columnaInicialIndex; i <= columnaFinalIndex; i++) {
        const fieldName = allFields[i];
        const value = formData.hasOwnProperty(fieldName) ? formData[fieldName] : '[NO ENCONTRADO]';
        console.log(`    Índice ${i} -> Campo '${fieldName}' -> Valor: '${value}'`);
      }
    }

    // DEBUG: Log específico para paso 5 y campos AU/AV
    if (parsedPaso === 5) {
      console.log('🔍 DEBUG PASO 5:');
      console.log('  allFields completo:', allFields);
      console.log('  pieza_grafica en posición:', allFields.indexOf('pieza_grafica'));
      console.log('  observaciones_cambios en posición:', allFields.indexOf('observaciones_cambios'));
      console.log('  formData recibido:', formData);
      console.log('  Campos específicos:');
      console.log('    pieza_grafica:', formData.pieza_grafica);
      console.log('    observaciones_cambios:', formData.observaciones_cambios);
      console.log('  Mapeo detallado por índice:');
      for (let i = columnaInicialIndex; i <= columnaFinalIndex; i++) {
        const fieldName = allFields[i];
        const value = formData.hasOwnProperty(fieldName) ? formData[fieldName] : '[NO ENCONTRADO]';
        console.log(`    Índice ${i} -> Campo '${fieldName}' -> Valor: '${value}'`);
      }
    }

    // Encontrar o crear fila para la solicitud
    const rowInfo = await sheetsService.findOrCreateRequestRow(sheetName, id_solicitud);
    if (!rowInfo || !rowInfo.rowIndex) {
        throw new Error('No se pudo obtener el índice de la fila.');
    }

    // Garantizar que el id_solicitud siempre quede en la columna A de SOLICITUDES2
    if (sheetName === 'SOLICITUDES2') {
      await sheetsService.getClient().spreadsheets.values.update({
        spreadsheetId: sheetsService.spreadsheetId,
        range: `SOLICITUDES2!A${rowInfo.rowIndex}`,
        valueInputOption: 'RAW',
        resource: { values: [[String(id_solicitud)]] }
      });
    }

    console.log(`  Fila encontrada/creada: ${rowInfo.rowIndex}`);

    // Actualizar datos en Google Sheets usando sheetsService
    await sheetsService.updateRequestProgress({
      sheetName,
      rowIndex: rowInfo.rowIndex,
      startColumn: columnaInicialLetra, // Usar letra de columna inicial
      endColumn: columnaFinalLetra,     // Usar letra de columna final
      values: valoresOrdenados         // Usar el array ordenado
    });

    // Guardar aplica_creditos en columna BB de SOLICITUDES si viene en formData
    if (sheetName === 'SOLICITUDES' && formData.hasOwnProperty('aplica_creditos')) {
      const val = ['si', 'sí', 'true', '1'].includes(String(formData.aplica_creditos || '').trim().toLowerCase()) ? 'sí' : 'no';
      try {
        await sheetsService.updateRequestProgress({
          sheetName: 'SOLICITUDES',
          rowIndex: rowInfo.rowIndex,
          startColumn: 'BB',
          endColumn: 'BB',
          values: [val]
        });
        console.log(`✅ aplica_creditos guardado en columna BB: ${val}`);
      } catch (colBbError) {
        console.error('Error al actualizar columna BB (aplica_creditos):', colBbError);
      }
    }

    // Guardar correo_solicitante en columna BC de SOLICITUDES si viene en formData
    if (sheetName === 'SOLICITUDES' && Object.prototype.hasOwnProperty.call(formData, 'correo_solicitante')) {
      const correoSolicitante = normalizeEmailValue(formData.correo_solicitante);
      try {
        await sheetsService.updateRequestProgress({
          sheetName: 'SOLICITUDES',
          rowIndex: rowInfo.rowIndex,
          startColumn: 'BC',
          endColumn: 'BC',
          values: [correoSolicitante]
        });
        console.log(`✅ correo_solicitante guardado en columna BC: ${correoSolicitante}`);
      } catch (colBcError) {
        console.error('Error al actualizar columna BC (correo_solicitante):', colBcError);
      }
    }

    console.log(`✅ Progreso guardado para ${sheetName}, Solicitud ${id_solicitud}, Paso ${parsedPaso}`);

    // --- Lógica para actualizar ETAPAS ---
    const maxPasos = { 1: 5, 2: 3, 3: 6, 4: 5 };
    let estadoFormularios = getDefaultEstadoFormularios();

    const client = sheetsService.getClient();
    const etapasResponse = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A:K'
    });
    const etapasRows = etapasResponse.data.values || [];
    const filaExistenteIndex = etapasRows.findIndex(row => row[0] === id_solicitud.toString());
    const filaExistente = filaExistenteIndex !== -1 ? etapasRows[filaExistenteIndex] : null;
    const estadoGeneralActual = filaExistente ? String(filaExistente[9] || '').trim() : '';
    const comentariosActuales = filaExistente ? String(filaExistente[10] || '') : '';

    if (filaExistente) {
      estadoFormularios = parseEstadoFormularios(filaExistente[5]);
    }

    for (let i = 1; i < parsedHoja; i++) {
      if (normalizeEstadoFormulario(estadoFormularios[i.toString()]) === ESTADOS_FORMULARIO.EN_PROGRESO) {
        estadoFormularios[i.toString()] = ESTADOS_FORMULARIO.COMPLETADO;
      }
    }
    estadoFormularios[parsedHoja.toString()] = (parsedPaso >= maxPasos[parsedHoja])
      ? ESTADOS_FORMULARIO.COMPLETADO
      : ESTADOS_FORMULARIO.EN_PROGRESO;

    const estadoFormulariosJSON = JSON.stringify(estadoFormularios);
    const estadoGeneral = calculateEstadoGeneral(estadoFormularios, estadoGeneralActual);
    const estadoGlobal = getEstadoGeneralLegacy(estadoGeneral);
    const etapaActual = (parsedPaso >= maxPasos[parsedHoja] && parsedHoja < 4) ? parsedHoja + 1 : parsedHoja;
    const etapaActualAjustada = etapaActual > 4 ? 4 : etapaActual;
    
    // Usar directamente el nombre_actividad de formData si existe (ya que lo extrajimos explícitamente al inicio)
    // y está en el formulario 1, paso 1
    let nombreActividadActual;
    
    if (parsedHoja === 1 && parsedPaso === 1 && formData.nombre_actividad) {
      // Usar el valor actualizado de nombre_actividad
      nombreActividadActual = formData.nombre_actividad;
      console.log(`⭐ Actualizando nombre de actividad en ETAPAS: "${nombreActividadActual}"`);
    } else {
      // Usar el valor existente o el que viene en la solicitud
      nombreActividadActual = filaExistente ? 
        (filaExistente[6] || formData.nombre_actividad || 'N/A') : 
        (formData.nombre_actividad || 'N/A');
    }

    if (filaExistenteIndex === -1) {
      const fechaActual = dateUtils.getCurrentDate();
      const nuevaFila = [
        id_solicitud,
        id_usuario || 'N/A',
        fechaActual,
        name || 'N/A',
        etapaActualAjustada,
        estadoGlobal,
        nombreActividadActual,
        parsedPaso,
        estadoFormulariosJSON,
        estadoGeneral,
        ''
      ];
      await client.spreadsheets.values.append({
        spreadsheetId: sheetsService.spreadsheetId,
        range: 'ETAPAS!A:K',
        valueInputOption: 'RAW',
        insertDataOption: 'INSERT_ROWS',
        resource: { values: [nuevaFila] }
      });
    } else {
      const filaEtapas = filaExistenteIndex + 1; // Ajustar índice a 1-based
      const updateRequests = [
        { range: `ETAPAS!E${filaEtapas}`, values: [[etapaActualAjustada]] },
        { range: `ETAPAS!F${filaEtapas}`, values: [[estadoFormulariosJSON]] },
        { range: `ETAPAS!H${filaEtapas}`, values: [[parsedPaso]] },
        { range: `ETAPAS!I${filaEtapas}`, values: [[estadoGlobal]] },
        { range: `ETAPAS!J${filaEtapas}`, values: [[estadoGeneral]] },
        { range: `ETAPAS!K${filaEtapas}`, values: [[comentariosActuales]] },
        { range: `ETAPAS!B${filaEtapas}`, values: [[id_usuario || filaExistente[1]]] }, // Actualizar si viene, si no mantener
        { range: `ETAPAS!G${filaEtapas}`, values: [[nombreActividadActual]] }, // Actualizar nombre actividad
        { range: `ETAPAS!D${filaEtapas}`, values: [[name || filaExistente[3]]] } // Actualizar si viene, si no mantener
      ];
      await client.spreadsheets.values.batchUpdate({
        spreadsheetId: sheetsService.spreadsheetId,
        resource: { data: updateRequests, valueInputOption: 'RAW' }
      });
    }
    // --- Fin lógica ETAPAS ---

    res.status(200).json({
      success: true,
      ...(uploadedArchivoFondoComunUrl ? {
        url_soporte_fondo: uploadedArchivoFondoComunUrl,
        archivo_fondo_comun: uploadedArchivoFondoComunUrl
      } : {})
    });
  } catch (error) {
    console.error("Error en guardarProgreso:", error);
    res.status(500).json({
      success: false,
      error: 'Error de conexión con Google Sheets',
      details: error.message
    });
  }
};

/**
 * Crea una nueva solicitud
*/
const createNewRequest = async (req, res) => {
  try {
    // 1. Primero obtener el último ID existente en SOLICITUDES
    const lastId = await sheetsService.getLastId('SOLICITUDES');
    const id_solicitud = lastId + 1;
    
    // 2. Extraer resto de datos del body (sin id_solicitud)
    const { fecha_solicitud, nombre_actividad, nombre_solicitante, dependencia_tipo, nombre_dependencia } = req.body;
    
    // Asegurar que nombre_actividad tenga un valor, con un mensaje claro si no se proporciona
    const activityName = nombre_actividad || 'Actividad sin nombre';
    
    const client = sheetsService.getClient();
    const fechaActual = dateUtils.getCurrentDate();
    
    // 3. Crear entrada en SOLICITUDES
    const range = 'SOLICITUDES!A2:F2';
    // Orden correcto según modelo SOLICITUDES: A=id, B=nombre_actividad, C=fecha_solicitud
    const values = [[id_solicitud, activityName, fecha_solicitud, nombre_solicitante, dependencia_tipo, nombre_dependencia]];

    await client.spreadsheets.values.append({
      spreadsheetId: sheetsService.spreadsheetId,
      range,
      valueInputOption: 'RAW',
      insertDataOption: 'INSERT_ROWS',
      resource: { values },
    });
    
    // 4. Crear entrada en ETAPAS con el mismo ID
    const estadoFormularios = getDefaultEstadoFormularios();
    
    // Usar el mismo nombre de actividad para ETAPAS que fue guardado en SOLICITUDES
    const nuevaFila = [
      id_solicitud,
      req.body.id_usuario || 'N/A',
      fechaActual,
      req.body.name || 'N/A',
      1,                          // etapa_actual inicial
      JSON.stringify(estadoFormularios), // estado_formularios
      activityName,              // Usar la misma variable validada, no un valor por defecto
      1,                          // paso inicial
      ESTADOS_GENERALES.EN_PROCESO, // estado_formulario legado
      ESTADOS_GENERALES.EN_PROCESO,
      '',
      '',                         // comentarios_por_formulario
      'solicitud',                // etapa_codigo
      'solicitante',              // rol_responsable
      '',                         // usuario_asignado
      'borrador',                 // estado_etapa
      fechaActual,
      '',
      '',
      fechaActual,
      1
    ];
    
    await client.spreadsheets.values.append({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A:U',
      valueInputOption: 'RAW',
      insertDataOption: 'INSERT_ROWS',
      resource: { values: [nuevaFila] }
    });

    console.log(`✅ Nueva solicitud "${activityName}" guardada en Sheets con ID: ${id_solicitud}`);
    
    // 5. Solo ahora enviamos la respuesta exitosa
    res.status(200).json({ success: true, id_solicitud });
    
  } catch (error) {
    console.error('🚨 Error al crear la nueva solicitud en Sheets:', error);
    res.status(500).json({ error: 'Error al crear la nueva solicitud' });
  }
};

/**
 * Obtiene todas las solicitudes de un usuario
*/
const getRequests = async (req, res) => {
  try {
    const { userId } = req.query;

    if (!userId) {
      return res.status(400).json({ error: 'Se requiere userId' });
    }

    const client = sheetsService.getClient();
    const { role, isAdmin, email: userEmail, dependencia: userDependency } = await getUserRoleInfo(userId);

    const activeResponse = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A2:U',
    });

    const rows = activeResponse.data.values;
    if (!rows || rows.length === 0) {
      return res.status(404).json({ error: 'No se encontraron solicitudes activas o terminadas' });
    }

    // ETAPAS no contiene la dependencia ni correos de solicitante/coordinador; se completan desde SOLICITUDES.
    const solicitudesResponse = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'SOLICITUDES!A2:BC',
    });
    const solicitudMetaById = extractSolicitudesMetaMap(solicitudesResponse.data.values || []);
    const rowsWithDependency = rows.map((row) => {
      const paddedRow = Array(21).fill('');
      row.forEach((cell, idx) => {
        if (idx < 21) paddedRow[idx] = cell;
      });
      const meta = solicitudMetaById.get(String(row[0] || '').trim());
        return [
        ...paddedRow,
        meta?.dependencia || '',
      ];
    });
    const cortesResponse = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'CORTES_DECANATO!A2:K',
    });
    const latestCorteBySolicitud = new Map();
    (cortesResponse.data.values || []).forEach((row) => {
      const id = String(row[2] || '');
      const current = latestCorteBySolicitud.get(id);
      if (!current || Number(row[0] || 0) > Number(current[0] || 0)) {
        latestCorteBySolicitud.set(id, row);
      }
    });

    const firmasResponse = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'FIRMAS!A2:H',
    }).catch(() => ({ data: { values: [] } }));
    const firmasBySolicitud = new Map();
    (firmasResponse.data.values || []).forEach((row) => {
      const id = String(row[1] || '').trim();
      const tipo = String(row[2] || '').trim().toLowerCase();
      const nombreFirmante = String(row[4] || '').trim();
      const estado = String(row[5] || '').trim().toLowerCase();
      const fechaFirma = String(row[6] || '').trim();
      const evidenciaFirma = String(row[7] || '').trim();
      if (estado === 'firmada') {
        const current = firmasBySolicitud.get(id) || {
          solicitante: false,
          director: false,
          solicitanteInfo: null,
          directorInfo: null,
        };
        const info = {
          nombre_firmante: nombreFirmante,
          fecha_firma: fechaFirma,
          evidencia_firma: evidenciaFirma,
        };
        if (tipo === 'solicitante') {
          current.solicitante = true;
          current.solicitanteInfo = info;
        }
        if (tipo === 'director_escuela' || tipo === 'director') {
          current.director = true;
          current.directorInfo = info;
        }
        firmasBySolicitud.set(id, current);
      }
    });

    const currentUserIsDirector = ['director', 'director_escuela'].includes(String(role || '').trim().toLowerCase()) || String(role || '').toLowerCase().includes('director');
    const rowsWithCompletion = rowsWithDependency.map((row) => {
      const solId = String(row[0] || '').trim();
      const corte = latestCorteBySolicitud.get(solId) || [];
      const meta = solicitudMetaById.get(solId) || {};
      const directorOwnRequest = currentUserIsDirector && String(row[1] || '').trim() === String(userId).trim();
      const firmas = firmasBySolicitud.get(solId) || {
        solicitante: false,
        director: false,
        solicitanteInfo: null,
        directorInfo: null,
      };
      return [
        ...row,
        corte[6] || '',
        corte[7] || '',
        corte[8] || '',
        corte[9] || '',
        firmas.solicitante,
        firmas.director,
        firmas.director && (directorOwnRequest || firmas.solicitante),
        firmas.solicitanteInfo,
        firmas.directorInfo,
        meta.correo_solicitante || '',
        meta.correo_coordinador || '',
      ];
    });

    const canAccessRow = (row) => canUserAccessSolicitud({
      userId,
      userEmail,
      userRole: role,
      userDependency,
      isAdmin,
      creatorId: row[1],
      solicitudMeta: solicitudMetaById.get(String(row[0] || '').trim()),
    });
    const visibleRows = rowsWithCompletion.filter((row) => canAccessRow(row));

    const activeRequests = visibleRows.filter((row) => getEstadoGeneralFromRow(row) === ESTADOS_GENERALES.EN_PROCESO);
    const completedRequests = visibleRows.filter((row) => getEstadoGeneralFromRow(row) !== ESTADOS_GENERALES.EN_PROCESO);
    const adminReviewRequests = isAdmin
      ? visibleRows.filter((row) => {
        if (row[1] === userId) return false;
        const estadoFormularios = parseEstadoFormularios(row[5]);
        return getFormulariosByEstado(estadoFormularios, [ESTADOS_FORMULARIO.ENVIADO_REVISION]).length > 0;
      })
      : [];

    res.status(200).json({
      role,
      isAdmin,
      activeRequests,
      completedRequests,
      adminReviewRequests
    });
  } catch (error) {
    console.error('Error al obtener las etapas:', error);
    res.status(500).json({ error: 'Error al obtener las etapas' });
  }
};

/**
 * Obtiene solicitudes activas de un usuario
*/
const getActiveRequests = async (req, res) => {
  try {
    const { userId } = req.query;
    console.log('Obteniendo solicitudes activas para:', userId);
    
    if (!userId) {
      return res.status(400).json({ error: 'Se requiere el ID de usuario' });
    }
    
    const client = sheetsService.getClient();
    const { role, isAdmin, email: userEmail, dependencia: userDependency } = await getUserRoleInfo(userId);

    // 1. Obtener datos de ETAPAS con manejo de errores mejorado
    const [etapasResponse, solicitudesResponse] = await Promise.all([
      client.spreadsheets.values.get({
        spreadsheetId: sheetsService.spreadsheetId,
        range: 'ETAPAS!A2:K',
      }).catch(err => {
        console.error(`Error al acceder a ETAPAS: ${err.message}`);
        throw new Error(`Error al acceder a ETAPAS: ${err.message}`);
      }),
      client.spreadsheets.values.get({
        spreadsheetId: sheetsService.spreadsheetId,
        range: 'SOLICITUDES!A2:BC',
      }).catch(() => ({ data: { values: [] } })),
    ]);

    const etapasRows = etapasResponse.data.values || [];
    const solicitudMetaById = extractSolicitudesMetaMap(solicitudesResponse.data.values || []);
    
    // 2. Filtrar y mapear con validación robusta de datos
    const activeRequests = etapasRows
      .filter(row => {
        const estadoGeneral = getEstadoGeneralFromRow(row);
        const meta = solicitudMetaById.get(String(row[0] || '').trim());
        return row.length >= 9 && 
               canUserAccessSolicitud({ userId, userEmail, userRole: role, userDependency, isAdmin, creatorId: row[1], solicitudMeta: meta }) && 
               estadoGeneral === ESTADOS_GENERALES.EN_PROCESO;
      })
      .map(row => {
        // Añadir chequeos de valores
        const etapa = row[4] ? parseInt(row[4], 10) : 1;
        const paso = row[7] ? parseInt(row[7], 10) : 1;
        const estadoGeneral = getEstadoGeneralFromRow(row);
        const meta = solicitudMetaById.get(String(row[0] || '').trim());
        
        // Parsing seguro de JSON
        const estadoFormularios = parseEstadoFormularios(row[5]);
        
        return {
          idSolicitud: row[0] || 'N/A',
          id_usuario: row[1] || 'N/A',
          nombre_usuario: row[3] || 'N/A',
          fecha_solicitud: row[2] || '',
          formulario: isNaN(etapa) ? 1 : etapa,
          paso: isNaN(paso) ? 1 : paso,
          estadoFormularios,
          estado_general: estadoGeneral,
          comentarios: row[10] || '',
          nombre_actividad: row[6]?.trim() || 'Sin nombre',
          correo_solicitante: meta?.correo_solicitante || '',
          correo_coordinador: meta?.correo_coordinador || '',
        };
      });

    res.status(200).json(activeRequests);
  } catch (error) {
    console.error('Error en getActiveRequests:', error);
    res.status(500).json({ 
      error: 'Error al obtener solicitudes activas',
      details: error.message 
    });
  }
};

/**
 * Obtiene solicitudes completadas de un usuario
*/
const getCompletedRequests = async (req, res) => {
  try {
    const { userId } = req.query;

    if (!userId) {
      return res.status(400).json({ error: 'Se requiere userId' });
    }

    console.log('Obteniendo solicitudes completadas para el usuario:', userId);
    const client = sheetsService.getClient();
    const { role, isAdmin, email: userEmail, dependencia: userDependency } = await getUserRoleInfo(userId);

    const [etapasResponse, solicitudesResponse] = await Promise.all([
      client.spreadsheets.values.get({
        spreadsheetId: sheetsService.spreadsheetId,
        range: 'ETAPAS!A2:K',
      }),
      client.spreadsheets.values.get({
        spreadsheetId: sheetsService.spreadsheetId,
        range: 'SOLICITUDES!A2:BC',
      }).catch(() => ({ data: { values: [] } })),
    ]);

    const rows = etapasResponse.data.values;
    if (!rows || rows.length === 0) {
      return res.status(404).json({ error: 'No se encontraron solicitudes completadas' });
    }

    const solicitudMetaById = extractSolicitudesMetaMap(solicitudesResponse.data.values || []);

    const completedRequests = rows
      .filter((row) => {
        const estadoGeneral = getEstadoGeneralFromRow(row);
        const meta = solicitudMetaById.get(String(row[0] || '').trim());
        return canUserAccessSolicitud({ userId, userEmail, userRole: role, userDependency, isAdmin, creatorId: row[1], solicitudMeta: meta }) && estadoGeneral !== ESTADOS_GENERALES.EN_PROCESO;
      })
      .map((row) => {
        const meta = solicitudMetaById.get(String(row[0] || '').trim());
        return {
          idSolicitud: row[0],
          id_usuario: row[1] || 'N/A',
          fecha_solicitud: row[2] || '',
          nombre_usuario: row[3] || 'N/A',
          formulario: parseInt(row[4]),
          etapa_actual: parseInt(row[4]),
          paso: parseInt(row[7]),
          estado_general: getEstadoGeneralFromRow(row),
          comentarios: row[10] || '',
          nombre_actividad: row[6],
          correo_solicitante: meta?.correo_solicitante || '',
          correo_coordinador: meta?.correo_coordinador || '',
        };
      });

    console.log('Solicitudes completadas:', completedRequests);
    res.status(200).json(completedRequests);
  } catch (error) {
    console.error('Error al obtener solicitudes completadas:', error);
    res.status(500).json({ error: 'Error al obtener solicitudes completadas' });
  }
};

/**
 * Obtiene datos específicos del formulario 2
*/
const getFormDataForm2 = async (req, res) => {
  try {
    const { id_solicitud } = req.query;
    const client = sheetsService.getClient();
    
    const range = 'SOLICITUDES2!A2:CL';
    const response = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range,
    });

    const rows = response.data.values || [];
    const solicitudData = rows.find(row => row[0] === id_solicitud);

    if (!solicitudData) {
      return res.status(404).json({ error: 'Solicitud no encontrada en Formulario 2' });
    }

    // Mapear los campos según la estructura de SOLICITUDES2
    const fields = sheetsService.fieldDefinitions.SOLICITUDES2;

    const formData = {};
    fields.forEach((field, index) => {
      formData[field] = solicitudData[index] || '';
    });

    res.status(200).json(formData);
  } catch (error) {
    console.error('Error al obtener datos del Formulario 2:', error);
    res.status(500).json({ error: 'Error interno del servidor' });
  }
};

/**
 * Guarda información de gastos
*/
const guardarGastos = async (req, res) => {
  try {
    console.log('📝 Payload en guardarGastos:', JSON.stringify(req.body, null,2));
    const { id_solicitud, gastos, actualizarConceptos = true } = req.body;

    if (!id_solicitud || !gastos?.length) {
      return res.status(400).json({
        success: false,
        error: 'Se requiere id_solicitud y al menos un concepto'
      });
    }

    // Usar el servicio de sheetsService para guardar gastos - pasar el tercer parámetro
    const success = await sheetsService.saveGastos(id_solicitud, gastos, actualizarConceptos);
    
    if (success) {
      res.status(200).json({ success: true });
    } else {
      res.status(400).json({ 
        success: false, 
        error: 'No se pudo guardar ningún gasto'
      });
    }
  } catch (error) {
    console.error("Error en guardarGastos:", error);
    res.status(500).json({
      success: false,
      error: 'Error de conexión con Google Sheets',
      details: error.message
    });
  }
};

/**
 * Obtiene los gastos asociados a una solicitud
 * @param {Object} req - Objeto de solicitud Express
 * @param {Object} res - Objeto de respuesta Express
 */
const getGastos = async (req, res) => {
  try {
    const { id_solicitud } = req.query;
    
    if (!id_solicitud) {
      return res.status(400).json({
        success: false,
        error: 'Se requiere id_solicitud'
      });
    }
    
    console.log(`Obteniendo gastos para solicitud ${id_solicitud}`);
    
    const client = sheetsService.getClient();
    const targetSolicitudId = String(id_solicitud).trim();

    const [gastosResponse, conceptosResponse] = await Promise.all([
      client.spreadsheets.values.get({
        spreadsheetId: sheetsService.spreadsheetId,
        range: 'GASTOS!A2:F'
      }),
      client.spreadsheets.values.get({
        spreadsheetId: sheetsService.spreadsheetId,
        range: 'CONCEPTO$!A2:F'
      }).catch(() => ({ data: { values: [] } }))
    ]);

    const conceptosByKey = new Map();
    (conceptosResponse.data.values || []).forEach((row) => {
      if (String(row[5] || '').trim() !== targetSolicitudId) return;
      const normalizedConceptId = String(row[0] || '').trim().replace(/,/g, '.');
      const nombreConcepto = String(row[3] || row[1] || '').trim();
      if (normalizedConceptId && nombreConcepto) {
        conceptosByKey.set(normalizedConceptId, nombreConcepto);
      }
    });

    const rows = gastosResponse.data.values || [];
    const solicitudGastos = rows.filter(
      (row) => String(row[1] || '').trim() === targetSolicitudId
    );

    console.log(`Se encontraron ${solicitudGastos.length} gastos para la solicitud ${id_solicitud}`);

    const gastos = solicitudGastos.map((row) => {
      const idConceptos = String(row[0] || '').trim();
      const normalizedConceptId = idConceptos.replace(/,/g, '.');
      return {
        id_conceptos: idConceptos,
        id_solicitud: String(row[1] || '').trim(),
        concepto: conceptosByKey.get(normalizedConceptId) || '',
        cantidad: parseFloat(row[2]) || 0,
        valor_unit: parseFloat(row[3]) || 0,
        valor_total: parseFloat(row[4]) || 0,
        concepto_padre: row[5] || ''
      };
    });
    
    res.status(200).json({
      success: true,
      data: gastos
    });
    
  } catch (error) {
    console.error('Error al obtener gastos:', error);
    res.status(500).json({
      success: false,
      error: 'Error al obtener gastos',
      details: error.message
    });
  }
};

/**
 * Actualiza el paso máximo para una solicitud
 * @param {Object} req - Objeto de solicitud Express
 * @param {Object} res - Objeto de respuesta Express
 */
const actualizarPasoMaximo = async (req, res) => {
  try {
    const { id_solicitud, etapa_actual, paso } = req.body;
    
    // Validación más estricta de parámetros
    if (!id_solicitud) {
      return res.status(400).json({
        success: false,
        error: 'El ID de solicitud es requerido'
      });
    }
    
    // Validar cada campo individualmente para mensajes de error más específicos
    if (etapa_actual === undefined || etapa_actual === null) {
      return res.status(400).json({
        success: false,
        error: 'El campo etapa_actual es requerido'
      });
    }
    
    if (paso === undefined || paso === null) {
      return res.status(400).json({
        success: false,
        error: 'El campo paso es requerido'
      });
    }
    
    // Convertir y validar tipos
    const parsedEtapa = parseInt(etapa_actual);
    const parsedPaso = parseInt(paso);
    
    if (isNaN(parsedEtapa)) {
      return res.status(400).json({
        success: false,
        error: 'etapa_actual debe ser un valor numérico'
      });
    }
    
    if (isNaN(parsedPaso)) {
      return res.status(400).json({
        success: false,
        error: 'paso debe ser un valor numérico'
      });
    }
    
    // Validación de rango
    if (parsedEtapa < 1 || parsedEtapa > 4) {
      return res.status(400).json({
        success: false,
        error: 'etapa_actual debe estar entre 1 y 4'
      });
    }
    
    if (parsedPaso < 1) {
      return res.status(400).json({
        success: false,
        error: 'paso debe ser mayor o igual a 1'
      });
    }
    
    // Obtener los datos actuales de ETAPAS
    const client = sheetsService.getClient();
    const etapasResponse = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A:K'
    });
    const etapasRows = etapasResponse.data.values || [];
    
    // Buscar la fila que corresponde al id_solicitud
    let filaEtapas = etapasRows.findIndex(row => row[0] === id_solicitud.toString());
    
    if (filaEtapas === -1) {
      return res.status(404).json({
        success: false,
        error: `No se encontró la solicitud con ID ${id_solicitud}`
      });
    }
    
    filaEtapas += 1; // Ajustar índice a 1-based para Google Sheets
    
    const rowActual = etapasRows[filaEtapas - 1];
    const estadoFormularios = parseEstadoFormularios(rowActual[5]);
    
    // Actualizar estados según etapa_actual
    // Si el formulario es menor que etapa_actual, se considera completado
    for (let i = 1; i <= 4; i++) {
      if (i < parsedEtapa) {
        estadoFormularios[i.toString()] = ESTADOS_FORMULARIO.COMPLETADO;
      }
    }
    
    const estadoGeneral = calculateEstadoGeneral(estadoFormularios, String(rowActual[9] || '').trim());
    const estadoLegacy = getEstadoGeneralLegacy(estadoGeneral);

    // Actualizar la hoja con la nueva información
    await client.spreadsheets.values.update({
      spreadsheetId: sheetsService.spreadsheetId,
      range: `ETAPAS!E${filaEtapas}:K${filaEtapas}`,
      valueInputOption: 'RAW',
      resource: {
        values: [[
          parsedEtapa,
          JSON.stringify(estadoFormularios),
          rowActual[6] || 'N/A', // Mantener el nombre_actividad
          parsedPaso,
          estadoLegacy,
          estadoGeneral,
          rowActual[10] || ''
        ]]
      }
    });

    // Actualizar el estado en Redis
    const progressData = {
      etapa_actual: parsedEtapa,
      paso: parsedPaso,
      estadoFormularios: estadoFormularios
    };
    await progressService.setProgress(id_solicitud, progressData);

    // Actualizar el estado en la sesión
    req.session.progressState = {
      etapa_actual: parsedEtapa,
      paso: parsedPaso,
      estadoFormularios: estadoFormularios
    };
    
    res.status(200).json({
      success: true,
      message: 'Paso máximo actualizado correctamente',
      data: {
        estado_general: estadoGeneral
      }
    });
  } catch (error) {
    // Log más detallado para depuración
    console.error('Error detallado en actualizarPasoMaximo:', {
      mensaje: error.message,
      stack: error.stack,
      cuerpoSolicitud: req.body
    });
    
    res.status(500).json({
      success: false,
      error: 'Error al actualizar paso máximo',
      details: error.message
    });
  }
};

/**
 * Valida si un usuario puede avanzar a un paso/etapa específico
 * @param {Object} req - Objeto de solicitud Express
 * @param {Object} res - Objeto de respuesta Express
 */
const validarProgresion = async (req, res) => {
  try {
    const { id_solicitud, etapa_destino, paso_destino } = req.body;
    const id_usuario = req.body.id_usuario || 'N/A';
    const name = req.body.name || 'N/A';

    // Validaciones básicas
    if (!id_solicitud || etapa_destino === undefined || paso_destino === undefined) {
      return res.status(400).json({
        success: false,
        error: 'Se requieren id_solicitud, etapa_destino y paso_destino'
      });
    }

    const client = sheetsService.getClient();
    
    // Obtener datos de ETAPAS con manejo de creación de fila
    const etapasResponse = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A:K'
    });

    let etapasRows = etapasResponse.data.values || [];
    let filaExistente = etapasRows.find(row => row[0] === id_solicitud.toString());

    // Si no existe la solicitud, crear registro inicial
    if (!filaExistente) {
      console.log(`No se encontró registro para solicitud ${id_solicitud}. Creando registro inicial...`);
      const fechaActual = dateUtils.getCurrentDate();
      const estadoFormularios = getDefaultEstadoFormularios();
      
      const nuevaFila = [
        id_solicitud,
        req.body.id_usuario || 'N/A',  // Usar datos del request
        fechaActual,
        req.body.name || 'N/A',        // Usar datos del request
        1,                             // etapa_actual inicial
        'En progreso',
        req.body.nombre_actividad || 'Nueva solicitud', 
        1,                             // paso inicial
        JSON.stringify(estadoFormularios),
        ESTADOS_GENERALES.EN_PROCESO,
        ''
      ];

      try {
        await client.spreadsheets.values.append({
          spreadsheetId: sheetsService.spreadsheetId,
          range: 'ETAPAS!A:K',
          valueInputOption: 'RAW',
          insertDataOption: 'INSERT_ROWS',
          resource: { values: [nuevaFila] }
        });
        
        console.log(`✅ Registro inicial creado para solicitud ${id_solicitud}`);
        
        // Actualizar lista de filas para continuar el proceso
        filaExistente = nuevaFila;
        
        // También guardar en progressState si está disponible
        if (req.session) {
          req.session.progressState = {
            etapa_actual: 1,
            paso: 1,
            estado: 'En progreso',
            estado_formularios: estadoFormularios,
            id_solicitud: id_solicitud
          };
        }
      } catch (appendError) {
        console.error(`Error al crear registro inicial para solicitud ${id_solicitud}:`, appendError);
        return res.status(500).json({
          success: false,
          error: 'Error al crear registro inicial para la solicitud',
          details: appendError.message
        });
      }
    }

    // Continuar con el resto de la lógica normal de validarProgresion
    // Extraer datos actuales
    const etapaActual = parseInt(filaExistente[4]) || 1;
    const pasoActual = parseInt(filaExistente[7]) || 1;
    
    // Extraer estado de formularios con manejo de errores
    const estadoFormularios = parseEstadoFormularios(filaExistente[5]);
    
    // Resto de la lógica de validación...
    // Simplificamos la validación para permitir navegación flexible
    const formulariosIniciados = Object.entries(estadoFormularios)
      .filter(([_, estado]) => isFormularioRealizado(estado) || normalizeEstadoFormulario(estado) === ESTADOS_FORMULARIO.EN_PROGRESO)
      .map(([num, _]) => parseInt(num));
      
    let puedeAvanzar = true;
    let mensaje = '';
    
    // ÚNICA RESTRICCIÓN: No permitir saltar a formularios futuros no iniciados
    if (etapa_destino > etapaActual && !formulariosIniciados.includes(etapa_destino)) {
      puedeAvanzar = false;
      mensaje = 'No puede acceder a formularios futuros sin completar los anteriores';
    } else {
      mensaje = etapa_destino < etapaActual 
        ? 'Navegando a un formulario anterior' 
        : etapa_destino === etapaActual 
          ? 'Continuando en el formulario actual' 
          : 'Avanzando al siguiente formulario';
    }
    
    return res.status(200).json({
      success: true,
      puedeAvanzar,
      mensaje,
      estado: {
        etapaActual,
        pasoActual,
        estadoGeneral: getEstadoGeneralFromRow(filaExistente),
        comentarios: filaExistente[10] || '',
        estadoFormularios,
        etapaDestino: parseInt(etapa_destino),
        pasoDestino: parseInt(paso_destino),
        formulariosIniciados
      }
    });
    
  } catch (error) {
    console.error('Error en validarProgresion:', error);
    res.status(500).json({
      success: false,
      error: 'Error al validar progresión',
      details: error.message
    });
  }
};

/**
 * Actualiza de manera centralizada el progreso de una solicitud
 * @param {Object} req - Objeto de solicitud Express
 * @param {Object} res - Objeto de respuesta Express
 */
const actualizarProgresoGlobal = async (req, res) => {
  try {
    const { 
      id_solicitud, 
      etapa_actual, 
      paso_actual,
      estadoFormularios,
      estadoGlobal,
      actualizar_formularios_previos = true
    } = req.body;
    
    // Validación básica
    if (!id_solicitud || etapa_actual === undefined || paso_actual === undefined) {
      return res.status(400).json({
        success: false,
        error: 'Se requieren id_solicitud, etapa_actual y paso_actual'
      });
    }
    
    // Convertir a enteros
    const parsedEtapa = parseInt(etapa_actual);
    const parsedPaso = parseInt(paso_actual);
    
    if (isNaN(parsedEtapa) || isNaN(parsedPaso)) {
      return res.status(400).json({
        success: false,
        error: 'etapa_actual y paso_actual deben ser valores numéricos'
      });
    }
    
    // Validar rangos
    if (parsedEtapa < 1 || parsedEtapa > 4) {
      return res.status(400).json({
        success: false,
        error: 'etapa_actual debe estar entre 1 y 4'
      });
    }
    
    if (parsedPaso < 1) {
      return res.status(400).json({
        success: false,
        error: 'paso_actual debe ser mayor o igual a 1'
      });
    }
    
    // Pasos máximos por formulario
    const maxPasos = {
      1: 5,
      2: 3,
      3: 5,
      4: 5
    };
    
    // Obtener datos actuales
    const client = sheetsService.getClient();
    const etapasResponse = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A:K'
    });
    
    const etapasRows = etapasResponse.data.values || [];
    let filaEtapas = etapasRows.findIndex(row => row[0] === id_solicitud.toString());
    
    if (filaEtapas === -1) {
      return res.status(404).json({
        success: false,
        error: `No se encontró la solicitud con ID ${id_solicitud}`
      });
    }
    
    filaEtapas += 1; // Ajustar índice a 1-based para Google Sheets
    
    // Recuperar el estado de formularios existente o usar el proporcionado
    let nuevoEstadoFormularios = {};
    const rowActual = etapasRows[filaEtapas - 1];
    
    if (estadoFormularios) {
      // Usar el estado proporcionado
      nuevoEstadoFormularios = parseEstadoFormularios(estadoFormularios);
    } else {
      // Recuperar estado existente o crear uno nuevo
      nuevoEstadoFormularios = parseEstadoFormularios(rowActual[5]);
      
      // Actualizar el estado del formulario actual
      nuevoEstadoFormularios[parsedEtapa.toString()] = 
        (parsedPaso >= maxPasos[parsedEtapa]) ? ESTADOS_FORMULARIO.COMPLETADO : ESTADOS_FORMULARIO.EN_PROGRESO;
      
      // Marcar formularios anteriores como completados si se solicita
      if (actualizar_formularios_previos) {
        for (let i = 1; i < parsedEtapa; i++) {
          nuevoEstadoFormularios[i.toString()] = ESTADOS_FORMULARIO.COMPLETADO;
        }
      }
    }
    
    // Determinar el estado global legacy (col F) y estado general (col J)
    const estadoGeneralActual = String(rowActual[9] || '').trim();
    const nuevoEstadoGeneral = Object.values(ESTADOS_GENERALES).includes(estadoGlobal)
      ? estadoGlobal
      : calculateEstadoGeneral(nuevoEstadoFormularios, estadoGeneralActual);
    const nuevoEstadoGlobal = getEstadoGeneralLegacy(nuevoEstadoGeneral);
    
    // Actualizar la hoja
    await client.spreadsheets.values.update({
      spreadsheetId: sheetsService.spreadsheetId,
      range: `ETAPAS!E${filaEtapas}:K${filaEtapas}`,
      valueInputOption: 'RAW',
      resource: {
        values: [[
          parsedEtapa,
          JSON.stringify(nuevoEstadoFormularios),
          rowActual[6] || 'N/A', // Mantener nombre_actividad
          parsedPaso,
          nuevoEstadoGlobal,
          nuevoEstadoGeneral,
          rowActual[10] || ''
        ]]
      }
    });

    // Actualizar el estado en la sesión
    req.session.progressState = {
      etapa_actual: parsedEtapa,
      paso: parsedPaso,
      estadoFormularios: nuevoEstadoFormularios
    };
    
    res.status(200).json({
      success: true,
      message: 'Progreso actualizado correctamente',
      data: {
        etapa_actual: parsedEtapa,
        paso_actual: parsedPaso,
        estado_global: nuevoEstadoGlobal,
        estado_general: nuevoEstadoGeneral,
        estado_formularios: nuevoEstadoFormularios
      }
    });
    
  } catch (error) {
    console.error('Error en actualizarProgresoGlobal:', {
      mensaje: error.message,
      stack: error.stack,
      cuerpoSolicitud: req.body
    });
    
    res.status(500).json({
      success: false,
      error: 'Error al actualizar el progreso global',
      details: error.message
    });
  }
};

/**
 * Obtiene el último ID de una hoja de cálculo
 * @param {Object} req - Objeto de solicitud Express
 * @param {Object} res - Objeto de respuesta Express
 */
const getLastId = async (req, res) => {
  try {
    const { sheetName } = req.query;

    if (!sheetName) {
      return res.status(400).json({ error: 'El nombre de la hoja es requerido' });
    }
    
    // Utilizar el método mejorado de sheetsService para obtener el último ID
    const lastId = await sheetsService.getLastId(sheetName);
    
    res.status(200).json({ lastId });
  } catch (error) {
    console.error('Error al obtener el último ID:', error);
    res.status(500).json({ error: 'Error al obtener el último ID', details: error.message });
  }
};

// Función auxiliar para obtener el nombre de la hoja según el ID
function getSheetName(hojaId) {
  switch (hojaId) {
    case 1: return 'SOLICITUDES';
    case 2: return 'SOLICITUDES2';
    case 3: return 'SOLICITUDES3';
    case 4: return 'SOLICITUDES4';
    case 5: return 'GASTOS';
    default: return null;
  }
}

/**
 * Guarda datos del Paso 1 del Formulario 2 en SOLICITUDES2
 * @param {Object} req - Objeto de solicitud Express
 * @param {Object} res - Objeto de respuesta Express
 */
const guardarForm2Paso1 = async (req, res) => {
  try {
    const { id_solicitud, nombre_actividad, fecha_solicitud } = req.body;

    if (!id_solicitud) {
      return res.status(400).json({ error: 'El ID de solicitud es obligatorio' });
    }

    console.log("📝 Datos recibidos para guardar en SOLICITUDES2 (Paso 1):", req.body);

    // Buscar la fila de la solicitud en SOLICITUDES2
    const resultado = await sheetsService.findOrCreateRequestRow('SOLICITUDES2', id_solicitud);
    
    if (!resultado || !resultado.rowIndex) {
      return res.status(404).json({ error: 'No se pudo encontrar o crear la fila para la solicitud' });
    }

    // Mapear los campos al modelo correspondiente en Sheets
    const modelo = sheetsService.models.SOLICITUDES2;
    const modelFields = modelo.fields || [];
    const updateValues = [];
    const columnas = [];
    
    // Datos básicos del paso 1
    const campos = ['nombre_actividad', 'fecha_solicitud'];

    // Mapear cada campo al modelo y añadir a la actualización
    campos.forEach(campo => {
      const fieldIndex = modelFields.indexOf(campo);
      if (fieldIndex !== -1) {
        const colIndex = fieldIndex + 1; // Columnas 1-based
        columnas.push(colIndex);
        updateValues.push(req.body[campo] !== undefined ? req.body[campo].toString() : '');
      }
    });

    // Si hay campos para actualizar
    if (columnas.length > 0) {
      // Calcular columna de inicio y fin para la actualización
      const startColumn = Math.min(...columnas);
      const endColumn = Math.max(...columnas);
      
      // Crear un array lleno de valores vacíos para todas las columnas en el rango
      const rangeValues = Array(endColumn - startColumn + 1).fill('');
      
      // Colocar los valores en las posiciones correctas
      columnas.forEach((col, index) => {
        rangeValues[col - startColumn] = updateValues[index];
      });
      
      // Actualizar la hoja
      await sheetsService.updateRequestProgress({
        sheetName: 'SOLICITUDES2',
        rowIndex: resultado.rowIndex,
        startColumn,
        endColumn,
        values: rangeValues
      });

      console.log(`✅ Datos Paso 1 guardados en SOLICITUDES2 para solicitud ${id_solicitud}`);
      
      // Actualizar el progreso global
      await progressService.updateRequestProgress(id_solicitud, 2, 1);
      
      return res.status(200).json({ success: true, message: 'Datos básicos guardados correctamente' });
    } else {
      return res.status(400).json({ error: 'No hay campos válidos para actualizar' });
    }
  } catch (error) {
    console.error('Error al guardar datos del Formulario 2 Paso 1:', error);
    return res.status(500).json({ error: 'Error al guardar datos básicos', details: error.message });
  }
};

/**
 * Guarda datos específicos del Formulario 2 Paso 2 en SOLICITUDES2
 * @param {Object} req - Objeto de solicitud Express
 * @param {Object} res - Objeto de respuesta Express
 */
const guardarForm2Paso2 = async (req, res) => {
  try {
    const { id_solicitud, formData } = req.body;
    let payloadData = formData;
    if (typeof payloadData === 'string') {
      try {
        payloadData = JSON.parse(payloadData);
      } catch (error) {
        payloadData = {};
      }
    }

    if (!payloadData || typeof payloadData !== 'object') {
      payloadData = req.body || {};
    }

    // Compatibilidad de nombres para imprevistos_porcentaje
    if (
      payloadData.imprevistos_porcentaje === undefined ||
      payloadData.imprevistos_porcentaje === null ||
      payloadData.imprevistos_porcentaje === ''
    ) {
      payloadData.imprevistos_porcentaje =
        payloadData.imprevistos_procentaje ||
        payloadData.imprevistosPorcentaje ||
        '';
    }
    
    if (!id_solicitud) {
      return res.status(400).json({
        success: false,
        error: 'Se requiere id_solicitud'
      });
    }

    console.log('📝 DATOS RECIBIDOS:', payloadData);
    
    // 1. Buscar la fila de la solicitud
    const resultado = await sheetsService.findOrCreateRequestRow('SOLICITUDES2', id_solicitud);
    if (!resultado) {
      return res.status(404).json({ 
        error: 'No se pudo encontrar o crear la fila para la solicitud' 
      });
    }
    
    // 2. Preparar datos del paso 2 (columnas D-K)
    const campos = [
      'ingresos_cantidad',
      'ingresos_vr_unit',
      'total_ingresos',
      'subtotal_gastos',
      'imprevistos_porcentaje',
      'imprevistos_3',
      'total_gastos_imprevistos',
      'diferencia'
    ];
    
    // 3. Crear array de valores
    const valores = [];
    
    // Mapear campos del formData a sus valores
    campos.forEach(campo => {
      // Para el caso especial de imprevistos_3
      if (campo === 'imprevistos_3' && payloadData['imprevistos_3%'] !== undefined) {
        valores.push(payloadData['imprevistos_3%'] || '');
      }
      // Para el resto de campos
      else {
        valores.push(payloadData[campo] || '');
      }
    });

    // 4. Actualizar en Google Sheets (D-K)
    await sheetsService.client.spreadsheets.values.update({
      spreadsheetId: sheetsService.spreadsheetId,
      range: `SOLICITUDES2!D${resultado.rowIndex}:K${resultado.rowIndex}`,
      valueInputOption: 'USER_ENTERED',
      resource: {
        values: [valores]
      }
    });
    
    // 5. Actualizar el progreso global IMPORTANTE
    try {
      // Actualizar estado de formularios
      const etapasResponse = await sheetsService.client.spreadsheets.values.get({
        spreadsheetId: sheetsService.spreadsheetId,
        range: 'ETAPAS!A:K'
      });
      
      const etapasRows = etapasResponse.data.values || [];
      let filaEtapa = etapasRows.findIndex(row => row[0] === id_solicitud.toString());
      
      if (filaEtapa !== -1) {
        filaEtapa += 1;
        
        const rowActual = etapasRows[filaEtapa - 1];
        const estadoFormularios = parseEstadoFormularios(rowActual[5]);
        
        // Actualizar formulario 2 como "En progreso"
        estadoFormularios['2'] = ESTADOS_FORMULARIO.EN_PROGRESO;
        const estadoGeneral = calculateEstadoGeneral(estadoFormularios, String(rowActual[9] || '').trim());
        const estadoLegacy = getEstadoGeneralLegacy(estadoGeneral);
        
        // Guardar en ETAPAS
        await sheetsService.client.spreadsheets.values.batchUpdate({
          spreadsheetId: sheetsService.spreadsheetId,
          resource: {
            valueInputOption: 'RAW',
            data: [
              { range: `ETAPAS!F${filaEtapa}`, values: [[JSON.stringify(estadoFormularios)]] },
              { range: `ETAPAS!I${filaEtapa}`, values: [[estadoLegacy]] },
              { range: `ETAPAS!J${filaEtapa}`, values: [[estadoGeneral]] }
            ]
          }
        });
        
        // Actualizar en sesión
        if (req.session) {
          req.session.progressState = {
            ...req.session.progressState,
            estado_formularios: estadoFormularios
          };
        }
      }
    } catch (error) {
      console.error("Error al actualizar estado de progreso:", error);
      // Continuar aunque haya error en el progreso
    }
    
    console.log('✅ Datos del formulario 2 paso 2 guardados');
    res.status(200).json({ 
      success: true, 
      message: 'Datos del formulario 2 paso 2 guardados correctamente'
    });
    
  } catch (error) {
    console.error('❌ Error en guardarForm2Paso2:', error);
    res.status(500).json({
      success: false,
      error: 'Error al guardar los datos del formulario 2',
      details: error.message
    });
  }
};

/**
 * Guarda los datos del paso 3 del formulario 2 (aportes y resumen financiero)
 * @param {Object} req - Solicitud HTTP
 * @param {Object} res - Respuesta HTTP
 */
const guardarForm2Paso3 = async (req, res) => {
  try {
    const archivoFondoComunFile = getUploadedFile(req, 'soporte') || getUploadedFile(req, 'url_soporte_fondo') || getUploadedFile(req, 'archivo_fondo_comun');

    let requestData = req.body || {};
    if (typeof requestData.formData === 'string') {
      try {
        requestData = {
          ...requestData,
          ...JSON.parse(requestData.formData)
        };
      } catch (error) {
        console.warn('No se pudo parsear formData en guardarForm2Paso3, se usarán campos directos de req.body');
      }
    }

    const { 
      id_solicitud, 
      id_usuario, // Capturar explícitamente id_usuario del request
      name,       // Capturar explícitamente el nombre del request
      fondo_comun_porcentaje, 
      fondo_comun,
      archivo_fondo_comun,
      soporte,
      url_soporte_fondo,
      facultad_instituto_porcentaje, // Campo editable
      facultad_instituto, 
      escuela_departamento_porcentaje, 
      escuela_departamento,
      total_recursos,
      ingresos_cantidad,
      ingresos_vr_unit,
      total_ingresos,
      subtotal_gastos,
      imprevistos_porcentaje,
      imprevistos_3,
      total_gastos_imprevistos,
      observaciones, // Campo de observaciones
      diferencia
    } = requestData;

    const imprevistosPorcentajeInput =
      requestData.imprevistos_porcentaje ??
      requestData.imprevistos_procentaje ??
      requestData.imprevistosPorcentaje;

    console.log('Datos recibidos en guardarForm2Paso3:', requestData);

    if (!id_solicitud) {
      return res.status(400).json({ error: 'ID de solicitud no proporcionado' });
    }

    // Establecer valores por defecto si no se proporcionan
    const fondoComunPorcentaje = parseFloat(fondo_comun_porcentaje) || 0;
    const facultadInstitutoPorcentaje = parseFloat(facultad_instituto_porcentaje) || 5; // Ahora editable
    const escuelaDepartamentoPorcentaje = parseFloat(escuela_departamento_porcentaje) || 0;

    // Recalcular valores si es necesario
    let totalIngresos = parseFloat(total_ingresos) || 0;
    if (!totalIngresos && ingresos_cantidad && ingresos_vr_unit) {
      totalIngresos = parseFloat(ingresos_cantidad) * parseFloat(ingresos_vr_unit);
    }

    // Calcular valores derivados
    const fondoComun = parseFloat(fondo_comun) || (totalIngresos * fondoComunPorcentaje / 100);
    const facultadInstitutoValor = parseFloat(facultad_instituto) || (totalIngresos * facultadInstitutoPorcentaje / 100); // Usar porcentaje editable
    const escuelaDepartamentoValor = parseFloat(escuela_departamento) || (totalIngresos * escuelaDepartamentoPorcentaje / 100);
    const totalRecursosValor = parseFloat(total_recursos) || (fondoComun + facultadInstitutoValor + escuelaDepartamentoValor);
    const diferenciaValor = parseFloat(diferencia) || (totalIngresos - (parseFloat(total_gastos_imprevistos) || 0));

    const subtotalGastosValor = parseFloat(subtotal_gastos) || 0;
    let imprevistosPorcentajeValor = parseFloat(imprevistosPorcentajeInput);
    if (isNaN(imprevistosPorcentajeValor)) {
      const imprevistos3Raw = parseFloat(imprevistos_3);
      imprevistosPorcentajeValor = subtotalGastosValor > 0 && !isNaN(imprevistos3Raw)
        ? (imprevistos3Raw * 100) / subtotalGastosValor
        : 3;
    }

    let imprevistos3Valor = parseFloat(imprevistos_3);
    if (isNaN(imprevistos3Valor)) {
      imprevistos3Valor = subtotalGastosValor * (imprevistosPorcentajeValor / 100);
    }

    let totalGastosImprevistosValor = parseFloat(total_gastos_imprevistos);
    if (isNaN(totalGastosImprevistosValor)) {
      totalGastosImprevistosValor = subtotalGastosValor + imprevistos3Valor;
    }

    let archivoFondoComunUrl = url_soporte_fondo || archivo_fondo_comun || (typeof soporte === 'string' ? soporte : '') || '';
    if (archivoFondoComunFile) {
      console.log('📎 Procesando archivo soporte fondo común en guardarForm2Paso3:', {
        originalname: archivoFondoComunFile.originalname,
        mimetype: archivoFondoComunFile.mimetype,
        size: archivoFondoComunFile.size
      });
      if (!isValidImageOrPdf(archivoFondoComunFile)) {
        return res.status(400).json({
          success: false,
          error: 'El campo soporte solo acepta archivos PDF o imágenes'
        });
      }
      archivoFondoComunUrl = await driveService.uploadFile(archivoFondoComunFile);
      console.log('✅ Soporte fondo común subido con éxito a Drive:', archivoFondoComunUrl);
    }
    
    // Asegurar que observaciones tenga valor
    const observacionesValor = observaciones || '';

    try {
      // 1. Encontrar o crear la fila para esta solicitud
      const rowInfo = await sheetsService.findOrCreateRequestRow('SOLICITUDES2', id_solicitud);
      if (!rowInfo || !rowInfo.rowIndex) {
        throw new Error(`No se pudo encontrar o crear fila para solicitud ${id_solicitud}`);
      }

      // 2. Actualizar la hoja SOLICITUDES2 con los valores calculados
      // Actualizar las columnas L-U que corresponden al paso 3
      const valoresAportes = [
        fondoComunPorcentaje.toString(), // Columna L: fondo_comun_porcentaje
        fondoComun.toString(), // Columna M: fondo_comun
        archivoFondoComunUrl, // Columna N: archivo_fondo_comun
        facultadInstitutoPorcentaje.toString(), // Columna O: facultad_instituto_porcentaje (editable)
        facultadInstitutoValor.toString(), // Columna P: facultad_instituto
        escuelaDepartamentoPorcentaje.toString(), // Columna Q: escuela_departamento_porcentaje
        escuelaDepartamentoValor.toString(), // Columna R: escuela_departamento
        totalRecursosValor.toString(), // Columna S: total_recursos
        observacionesValor, // Columna T: observaciones
        archivoFondoComunUrl // Columna U: url_soporte_fondo
      ];

      console.log(`Actualizando datos de aportes en SOLICITUDES2 para la solicitud ${id_solicitud}: `, valoresAportes);

      // 4. Actualizar las columnas L a U (correspondiente al paso 3)
      await sheetsService.updateRequestProgress({
        sheetName: 'SOLICITUDES2',
        rowIndex: rowInfo.rowIndex,
        startColumn: 'L',    // Columna inicial para el paso 3
        endColumn: 'U',      // Columna final para el paso 3 (url_soporte_fondo)
        values: valoresAportes
      });

      // Asegurar persistencia de campos de imprevistos (H:J) aunque el front salte/mezcle rutas.
      await sheetsService.updateRequestProgress({
        sheetName: 'SOLICITUDES2',
        rowIndex: rowInfo.rowIndex,
        startColumn: 'H',
        endColumn: 'J',
        values: [
          imprevistosPorcentajeValor.toString(),
          imprevistos3Valor.toString(),
          totalGastosImprevistosValor.toString()
        ]
      });
      console.log('✅ Campos de imprevistos (H:J) actualizados en paso 3:', {
        imprevistos_porcentaje: imprevistosPorcentajeValor,
        imprevistos_3: imprevistos3Valor,
        total_gastos_imprevistos: totalGastosImprevistosValor
      });

      // Preservar diferencia (columna K) cuando venga en el request
      await sheetsService.updateRequestProgress({
        sheetName: 'SOLICITUDES2',
        rowIndex: rowInfo.rowIndex,
        startColumn: 'K',
        endColumn: 'K',
        values: [diferenciaValor.toString()]
      });
      
      // 5. Actualizar el progreso global de la solicitud
      await progressService.updateRequestProgress(id_solicitud, 2, 3); // Formulario 2, Paso 3 (completado)
      
      // 7. Actualizar estado de formularios en ETAPAS
      const etapasResponse = await sheetsService.getClient().spreadsheets.values.get({
        spreadsheetId: sheetsService.spreadsheetId,
        range: 'ETAPAS!A:K'
      });
      const etapasRows = etapasResponse.data.values || [];
      const filaEtapaIndex = etapasRows.findIndex(row => row[0] === id_solicitud.toString());
      if (filaEtapaIndex !== -1) {
        const filaEtapa = filaEtapaIndex + 1; // Ajustar a 1-based para Sheets
        
        // Obtener valores actuales para preservarlos
        const currentUserId = etapasRows[filaEtapaIndex][1] || 'N/A';
        const currentUserName = etapasRows[filaEtapaIndex][3] || 'N/A';
        
        // Usar los valores del request o mantener los existentes
        const userIdToUpdate = id_usuario || currentUserId;
        const nameToUpdate = name || currentUserName;
        
        let estadoFormularios = {
          '1': ESTADOS_FORMULARIO.COMPLETADO,
          '2': ESTADOS_FORMULARIO.COMPLETADO,
          '3': ESTADOS_FORMULARIO.EN_PROGRESO,
          '4': ESTADOS_FORMULARIO.EN_PROGRESO
        };
        try {
          if (etapasRows[filaEtapaIndex][8]) {
            const parsedEstado = JSON.parse(etapasRows[filaEtapaIndex][8]);
            if (parsedEstado) {
              estadoFormularios = parsedEstado;
              estadoFormularios['2'] = ESTADOS_FORMULARIO.COMPLETADO; // Marcar formulario 2 como completado
            }
          }
        } catch (e) {
          console.error("Error al parsear estado_formularios:", e);
        }

        const estadoGeneral = calculateEstadoGeneral(estadoFormularios, String(etapasRows[filaEtapaIndex][9] || '').trim());
        const estadoLegacy = getEstadoGeneralLegacy(estadoGeneral);
        
        // Actualizar etapa, estado formulario, y PRESERVAR id_usuario y name
        await sheetsService.getClient().spreadsheets.values.batchUpdate({
          spreadsheetId: sheetsService.spreadsheetId,
          resource: {
            data: [
              { range: `ETAPAS!B${filaEtapa}`, values: [[userIdToUpdate]] }, // Preservar id_usuario
              { range: `ETAPAS!D${filaEtapa}`, values: [[nameToUpdate]] },   // Preservar name
              { range: `ETAPAS!E${filaEtapa}`, values: [[3]] }, // Avanzar a etapa 3
              { range: `ETAPAS!F${filaEtapa}`, values: [[JSON.stringify(estadoFormularios)]] },
              { range: `ETAPAS!I${filaEtapa}`, values: [[estadoLegacy]] },
              { range: `ETAPAS!J${filaEtapa}`, values: [[estadoGeneral]] }
            ],
            valueInputOption: 'RAW'
          }
        });
      }
      console.log('✅ Datos del formulario 2 paso 3 guardados correctamente');
      res.status(200).json({
        success: true,
        message: 'Datos de aportes guardados correctamente',
        url_soporte_fondo: archivoFondoComunUrl,
        archivo_fondo_comun: archivoFondoComunUrl
      });
    } catch (sheetsError) {
      console.error('❌ Error al guardar datos en Google Sheets:', sheetsError);
      res.status(500).json({ 
        error: 'Error al guardar datos en Google Sheets',
        details: sheetsError.message 
      });
    }
  } catch (error) {
    console.error('❌ Error en guardarForm2Paso3:', error);
    res.status(500).json({ 
      error: 'Error al guardar datos del paso 3',
      details: error.message 
    });
  }
};

/**
 * Usuario normal: envía a revisión uno o varios formularios ya realizados.
 */
const enviarSolicitudRevision = async (req, res) => {
  try {
    const { id_solicitud, userId, formularios } = req.body;

    if (!id_solicitud || !userId) {
      return res.status(400).json({
        success: false,
        error: 'Se requieren id_solicitud y userId'
      });
    }

    const client = sheetsService.getClient();
    const response = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A2:U'
    });

    const rows = response.data.values || [];
    const filaIndex = rows.findIndex((row) => String(row[0] || '').trim() === String(id_solicitud).trim());

    if (filaIndex === -1) {
      return res.status(404).json({
        success: false,
        error: `No se encontró la solicitud con ID ${id_solicitud}`
      });
    }

    const fila = rows[filaIndex];
    const { role, isAdmin, email: userEmail, dependencia: userDependency } = await getUserRoleInfo(userId);
    const solicitudResponse = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'SOLICITUDES!A:BC'
    });
    const solicitudRows = (solicitudResponse.data.values || []).slice(1);
    const solicitudMetaById = extractSolicitudesMetaMap(solicitudRows);
    const solicitudMeta = solicitudMetaById.get(String(id_solicitud).trim());

    if (!canUserAccessSolicitud({ userId, userEmail, userRole: role, userDependency, isAdmin, creatorId: fila[1], solicitudMeta })) {
      return res.status(403).json({
        success: false,
        error: 'No tienes permisos para enviar esta solicitud a revisión'
      });
    }

    const currentStage = String(fila[12] || '').trim();
    const currentStageState = String(fila[15] || '').trim();
    if (currentStage === 'solicitud' && currentStageState === 'devuelta') {
      const pendingObservations = getPendingWorkflowObservations(fila[10]);
      if (pendingObservations.length > 0) {
        return res.status(409).json({
          success: false,
          code: 'PENDING_OBSERVATIONS',
          error: 'Debe marcar todas las observaciones como corregidas antes de reenviar la solicitud',
          data: {
            pendientes: pendingObservations.map(item => ({
              id_observacion: item.id_observacion,
              etapa: item.etapa,
              observacion: item.observacion,
              estado: item.estado
            }))
          }
        });
      }
    }

    const estadoFormularios = parseEstadoFormularios(fila[5]);
    const solicitudRow = solicitudRows
      .find((row) => String(row[0] || '').trim() === String(id_solicitud).trim());
    const totalHoras = Number(solicitudRow?.[21] || 0);
    const formulariosSolicitados = sanitizeFormularios(formularios);
    const formulariosRealizados = getFormulariosByEstado(estadoFormularios, [
      ESTADOS_FORMULARIO.COMPLETADO,
      ESTADOS_FORMULARIO.REQUIERE_CORRECCIONES,
      ESTADOS_FORMULARIO.ENVIADO_REVISION,
      ESTADOS_FORMULARIO.APROBADO
    ]);

    const isReturnedRequest = currentStage === 'solicitud' && currentStageState === 'devuelta';
    const formulariosAEnviar = formulariosSolicitados.length > 0
      ? (isReturnedRequest
        ? formulariosSolicitados.filter((formularioId) => {
          const estado = normalizeEstadoFormulario(estadoFormularios[String(formularioId)]);
          return estado !== ESTADOS_FORMULARIO.EN_PROGRESO && estado !== ESTADOS_FORMULARIO.APROBADO;
        })
        : formulariosSolicitados)
      : formulariosRealizados.filter((formularioId) => {
        const estado = normalizeEstadoFormulario(estadoFormularios[String(formularioId)]);
        return estado !== ESTADOS_FORMULARIO.APROBADO &&
          (isReturnedRequest || estado !== ESTADOS_FORMULARIO.ENVIADO_REVISION);
      });

    if (formulariosAEnviar.length === 0) {
      return res.status(400).json({
        success: false,
        error: 'No hay formularios listos para enviar a revisión'
      });
    }

    const form3Estado = normalizeEstadoFormulario(estadoFormularios['3']);
    const form3Satisfecho = formulariosAEnviar.includes(3)
      || form3Estado === ESTADOS_FORMULARIO.APROBADO
      || form3Estado === ESTADOS_FORMULARIO.ENVIADO_REVISION;
    if (totalHoras >= 16 && !form3Satisfecho) {
      return res.status(400).json({
        success: false,
        code: 'MATRIZ_RIESGOS_OBLIGATORIA',
        error: 'La Matriz de riesgos es obligatoria cuando el total de horas es mayor o igual a 16'
      });
    }

    const invalidos = [];
    formulariosAEnviar.forEach((formularioId) => {
      const estadoActual = normalizeEstadoFormulario(estadoFormularios[String(formularioId)]);
      if (estadoActual === ESTADOS_FORMULARIO.EN_PROGRESO || estadoActual === ESTADOS_FORMULARIO.APROBADO) {
        invalidos.push(formularioId);
        return;
      }

      // El formulario ya fue diligenciado por el solicitante. El avance del
      // workflow se registra en ETAPAS; el estado del formulario permanece
      // como Completado para no confundirlo con la etapa de revisión.
      setEstadoFormulario(estadoFormularios, formularioId, ESTADOS_FORMULARIO.COMPLETADO);
    });

    if (invalidos.length > 0) {
      return res.status(400).json({
        success: false,
        error: `Los formularios ${invalidos.join(', ')} no se pueden enviar a revisión en su estado actual`
      });
    }

    const estadoGeneral = calculateEstadoGeneral(estadoFormularios, String(fila[9] || '').trim());
    const estadoLegacy = getEstadoGeneralLegacy(estadoGeneral);

    const sheetRow = filaIndex + 2;
    await client.spreadsheets.values.batchUpdate({
      spreadsheetId: sheetsService.spreadsheetId,
      resource: {
        valueInputOption: 'RAW',
        data: [
          { range: `ETAPAS!F${sheetRow}`, values: [[JSON.stringify(estadoFormularios)]] },
          { range: `ETAPAS!I${sheetRow}`, values: [[estadoLegacy]] },
          { range: `ETAPAS!J${sheetRow}`, values: [[estadoGeneral]] }
        ]
      }
    });

    const targetReturnStage = String(fila[18] || req.body.etapa_anterior || '').trim();
    const returnStage = currentStage === 'solicitud' && currentStageState === 'devuelta' &&
      ['revision_1', 'revision_2'].includes(targetReturnStage)
      ? targetReturnStage
      : (['revision_1', 'revision_2'].includes(String(req.body.etapa_anterior || '').trim())
        ? String(req.body.etapa_anterior).trim()
        : 'revision_1');
    await syncWorkflowStage(id_solicitud, {
      etapa_codigo: returnStage,
      rol_responsable: returnStage === 'revision_2' ? 'revisor_2' : 'revisor_1',
      usuario_asignado: '', estado_etapa: 'pendiente', fecha_fin: ''
    });

    const isResubmission = currentStage === 'solicitud' && currentStageState === 'devuelta';
    try {
      await appendWorkflowHistory({
        idSolicitud: id_solicitud,
        userId,
        role: isAdmin ? 'admin' : 'solicitante',
        action: isResubmission ? 'reenviar_correcciones' : 'enviar_revision',
        previousStage: currentStage || 'solicitud',
        previousState: currentStageState
      });
    } catch (historyError) {
      console.warn('No se pudo registrar el envío en HISTORIAL_ETAPAS:', historyError.message);
    }

    let notifications = [];
    try {
      notifications = await workflowNotificationService.notifyRequestSubmitted({
        idSolicitud: id_solicitud,
        stage: {
          id_solicitud,
          id_usuario: fila[1] || userId,
          nombre_solicitante: fila[3] || '',
          nombre_actividad: fila[6] || '',
          etapa_codigo: returnStage
        },
        applicantId: fila[1] || userId,
        applicantName: fila[3] || '',
        activityName: fila[6] || '',
        targetStage: returnStage,
        targetRole: returnStage === 'revision_2' ? 'revisor_2' : 'revisor_1',
        isResubmission
      });
    } catch (notifyError) {
      console.warn('No se pudieron enviar las notificaciones de envío a revisión:', notifyError.message);
    }

    return res.status(200).json({
      success: true,
      message: 'Formularios enviados a revisión',
      data: {
        id_solicitud: String(id_solicitud),
        etapa_codigo: returnStage,
        rol_responsable: returnStage === 'revision_2' ? 'revisor_2' : 'revisor_1',
        estado_etapa: 'pendiente',
        formularios_enviados: formulariosAEnviar,
        estado_formularios: estadoFormularios,
        estado_general: estadoGeneral,
        notificaciones: notifications
      }
    });
  } catch (error) {
    console.error('Error en enviarSolicitudRevision:', error);
    return res.status(500).json({
      success: false,
      error: 'Error al enviar la solicitud a revisión',
      details: error.message
    });
  }
};

/**
 * Admin: obtiene solicitudes de otros usuarios con al menos un formulario en revisión.
 */
const getSolicitudesRevisionAdmin = async (req, res) => {
  try {
    const { userId } = req.query;

    if (!userId) {
      return res.status(400).json({
        success: false,
        error: 'Se requiere userId'
      });
    }

    const isAdmin = await userIsAdmin(userId);
    if (!isAdmin) {
      return res.status(403).json({
        success: false,
        error: 'Solo un administrador puede consultar solicitudes en revisión'
      });
    }

    const client = sheetsService.getClient();
    const response = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A2:K'
    });

    const rows = response.data.values || [];
    const solicitudes = rows
      .filter((row) => {
        if (String(row[1] || '').trim() === String(userId).trim()) {
          return false;
        }

        const estadoFormularios = parseEstadoFormularios(row[5]);
        const formulariosEnRevision = getFormulariosByEstado(estadoFormularios, [ESTADOS_FORMULARIO.ENVIADO_REVISION]);
        return formulariosEnRevision.length > 0;
      })
      .map((row) => buildEtapaSummary(row));

    return res.status(200).json({
      success: true,
      data: solicitudes
    });
  } catch (error) {
    console.error('Error en getSolicitudesRevisionAdmin:', error);
    return res.status(500).json({
      success: false,
      error: 'Error al obtener solicitudes en revisión',
      details: error.message
    });
  }
};

/**
 * Admin: aprueba formularios (1 a 4 por llamada).
 */
const aprobarSolicitudAdmin = async (req, res) => {
  try {
    const { id_solicitud, userId, formularios } = req.body;

    if (!id_solicitud || !userId) {
      return res.status(400).json({
        success: false,
        error: 'Se requieren id_solicitud y userId'
      });
    }

    const isAdmin = await userIsAdmin(userId);
    if (!isAdmin) {
      return res.status(403).json({
        success: false,
        error: 'Solo un administrador puede aprobar solicitudes'
      });
    }

    const client = sheetsService.getClient();
    const response = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A2:K'
    });

    const rows = response.data.values || [];
    const filaIndex = rows.findIndex((row) => String(row[0] || '').trim() === String(id_solicitud).trim());
    if (filaIndex === -1) {
      return res.status(404).json({
        success: false,
        error: `No se encontró la solicitud con ID ${id_solicitud}`
      });
    }

    const fila = rows[filaIndex];
    const estadoFormularios = parseEstadoFormularios(fila[5]);
    const formulariosAprobar = sanitizeFormularios(formularios);

    if (formulariosAprobar.length === 0) {
      return res.status(400).json({
        success: false,
        error: 'Debes enviar al menos un formulario para aprobar'
      });
    }

    if (formulariosAprobar.length > 4) {
      return res.status(400).json({
        success: false,
        error: 'Solo puedes aprobar maximo 4 formularios por llamada'
      });
    }

    const invalidos = [];
    formulariosAprobar.forEach((formularioId) => {
      const estadoActual = normalizeEstadoFormulario(estadoFormularios[String(formularioId)]);
      if (![ESTADOS_FORMULARIO.ENVIADO_REVISION, ESTADOS_FORMULARIO.COMPLETADO].includes(estadoActual)) {
        invalidos.push(formularioId);
        return;
      }

      setEstadoFormulario(estadoFormularios, formularioId, ESTADOS_FORMULARIO.APROBADO);
    });

    if (invalidos.length > 0) {
      return res.status(400).json({
        success: false,
        error: `Los formularios ${invalidos.join(', ')} deben estar en estado Enviado a revisión para aprobarse`
      });
    }

    const estadoGeneral = calculateEstadoGeneral(estadoFormularios, String(fila[9] || '').trim());
    const estadoLegacy = getEstadoGeneralLegacy(estadoGeneral);
    const sheetRow = filaIndex + 2;

    await client.spreadsheets.values.batchUpdate({
      spreadsheetId: sheetsService.spreadsheetId,
      resource: {
        valueInputOption: 'RAW',
        data: [
          { range: `ETAPAS!F${sheetRow}`, values: [[JSON.stringify(estadoFormularios)]] },
          { range: `ETAPAS!I${sheetRow}`, values: [[estadoLegacy]] },
          { range: `ETAPAS!J${sheetRow}`, values: [[estadoGeneral]] }
        ]
      }
    });

    const todosAprobados = Object.values(estadoFormularios).every(estado => normalizeEstadoFormulario(estado) === ESTADOS_FORMULARIO.APROBADO);
    await syncWorkflowStage(id_solicitud, todosAprobados ? {
      etapa_codigo: 'firmas', rol_responsable: 'solicitante/director',
      usuario_asignado: '', estado_etapa: 'pendiente', fecha_fin: ''
    } : { estado_etapa: 'en_revision' });

    if (todosAprobados) {
      try {
        await workflowNotificationService.notifyStageApproved({
          stage: {
            id_solicitud,
            id_usuario: fila[1],
            nombre_solicitante: fila[3],
            nombre_actividad: fila[6]
          },
          previousStage: 'presupuesto',
          nextStage: 'firmas',
          nextRole: 'solicitante/director',
          comment: 'Aprobación de formularios por administración'
        });
      } catch (notifyErr) {
        console.warn('Error al notificar avance a firmas:', notifyErr.message);
      }
    }

    return res.status(200).json({
      success: true,
      message: 'Formularios aprobados correctamente',
      data: {
        id_solicitud: String(id_solicitud),
        formularios_aprobados: formulariosAprobar,
        estado_formularios: estadoFormularios,
        estado_general: estadoGeneral
      }
    });
  } catch (error) {
    console.error('Error en aprobarSolicitudAdmin:', error);
    return res.status(500).json({
      success: false,
      error: 'Error al aprobar solicitud',
      details: error.message
    });
  }
};

/**
 * Admin: aprueba todos los formularios de una solicitud.
 */
const aprobarSolicitudCompletaAdmin = async (req, res) => {
  try {
    const { id_solicitud, userId } = req.body;

    if (!id_solicitud || !userId) {
      return res.status(400).json({
        success: false,
        error: 'Se requieren id_solicitud y userId'
      });
    }

    const isAdmin = await userIsAdmin(userId);
    if (!isAdmin) {
      return res.status(403).json({
        success: false,
        error: 'Solo un administrador puede aprobar la solicitud completa'
      });
    }

    const client = sheetsService.getClient();
    const response = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A2:K'
    });

    const rows = response.data.values || [];
    const filaIndex = rows.findIndex((row) => String(row[0] || '').trim() === String(id_solicitud).trim());
    if (filaIndex === -1) {
      return res.status(404).json({
        success: false,
        error: `No se encontró la solicitud con ID ${id_solicitud}`
      });
    }

    const fila = rows[filaIndex];
    const estadoFormularios = parseEstadoFormularios(fila[5]);
    const formulariosPendientes = ['1', '2', '3', '4']
      .filter((key) => normalizeEstadoFormulario(estadoFormularios[key]) === ESTADOS_FORMULARIO.EN_PROGRESO)
      .map((key) => parseInt(key, 10));

    if (formulariosPendientes.length > 0) {
      return res.status(400).json({
        success: false,
        error: `No puedes aprobar solicitud completa: formularios en progreso ${formulariosPendientes.join(', ')}`
      });
    }

    ['1', '2', '3', '4'].forEach((key) => {
      estadoFormularios[key] = ESTADOS_FORMULARIO.APROBADO;
    });

    const sheetRow = filaIndex + 2;
    await client.spreadsheets.values.batchUpdate({
      spreadsheetId: sheetsService.spreadsheetId,
      resource: {
        valueInputOption: 'RAW',
        data: [
          { range: `ETAPAS!F${sheetRow}`, values: [[JSON.stringify(estadoFormularios)]] },
          { range: `ETAPAS!I${sheetRow}`, values: [['Completado']] },
          { range: `ETAPAS!J${sheetRow}`, values: [[ESTADOS_GENERALES.APROBADO]] }
        ]
      }
    });

    await syncWorkflowStage(id_solicitud, {
      etapa_codigo: 'firmas', rol_responsable: 'solicitante/director',
      usuario_asignado: '', estado_etapa: 'pendiente', fecha_fin: ''
    });

    try {
      await workflowNotificationService.notifyStageApproved({
        stage: {
          id_solicitud,
          id_usuario: fila[1],
          nombre_solicitante: fila[3],
          nombre_actividad: fila[6]
        },
        previousStage: 'presupuesto',
        nextStage: 'firmas',
        nextRole: 'solicitante/director',
        comment: 'Aprobación completa por administración'
      });
    } catch (notifyErr) {
      console.warn('Error al notificar avance a firmas:', notifyErr.message);
    }

    return res.status(200).json({
      success: true,
      message: 'Solicitud aprobada completamente',
      data: {
        id_solicitud: String(id_solicitud),
        formularios_aprobados: [1, 2, 3, 4],
        estado_formularios: estadoFormularios,
        estado_general: ESTADOS_GENERALES.APROBADO
      }
    });
  } catch (error) {
    console.error('Error en aprobarSolicitudCompletaAdmin:', error);
    return res.status(500).json({
      success: false,
      error: 'Error al aprobar solicitud completa',
      details: error.message
    });
  }
};

/**
 * Admin: envía correcciones por formulario.
 */
const enviarCorreccionesAdmin = async (req, res) => {
  try {
    const { id_solicitud, userId, formularios, comentarios, comentarios_por_formulario } = req.body;

    if (!id_solicitud || !userId) {
      return res.status(400).json({
        success: false,
        error: 'Se requieren id_solicitud y userId'
      });
    }

    const isAdmin = await userIsAdmin(userId);
    if (!isAdmin) {
      return res.status(403).json({
        success: false,
        error: 'Solo un administrador puede enviar correcciones'
      });
    }

    const client = sheetsService.getClient();
    const response = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A2:K'
    });

    const rows = response.data.values || [];
    const filaIndex = rows.findIndex((row) => String(row[0] || '').trim() === String(id_solicitud).trim());
    if (filaIndex === -1) {
      return res.status(404).json({
        success: false,
        error: `No se encontró la solicitud con ID ${id_solicitud}`
      });
    }

    const fila = rows[filaIndex];
    const estadoFormularios = parseEstadoFormularios(fila[5]);
    const comentariosMap = parseComentariosPorFormulario(fila[10] || '');
    const formulariosCorreccion = sanitizeFormularios(formularios);

    if (formulariosCorreccion.length === 0) {
      return res.status(400).json({
        success: false,
        error: 'Debes enviar al menos un formulario para correccion'
      });
    }

    const invalidos = [];
    formulariosCorreccion.forEach((formularioId) => {
      const estadoActual = normalizeEstadoFormulario(estadoFormularios[String(formularioId)]);
      if (estadoActual === ESTADOS_FORMULARIO.EN_PROGRESO || estadoActual === ESTADOS_FORMULARIO.APROBADO) {
        invalidos.push(formularioId);
        return;
      }

      setEstadoFormulario(estadoFormularios, formularioId, ESTADOS_FORMULARIO.REQUIERE_CORRECCIONES);

      const comentarioFormulario = comentarios_por_formulario && typeof comentarios_por_formulario === 'object'
        ? String(comentarios_por_formulario[String(formularioId)] || '').trim()
        : '';
      const comentarioGeneral = String(comentarios || '').trim();
      const comentarioFinal = comentarioFormulario || comentarioGeneral;

      if (comentarioFinal) {
        comentariosMap[String(formularioId)] = comentarioFinal;
      }
    });

    if (invalidos.length > 0) {
      return res.status(400).json({
        success: false,
        error: `Los formularios ${invalidos.join(', ')} no se pueden enviar a correccion en su estado actual`
      });
    }

    const estadoGeneral = calculateEstadoGeneral(estadoFormularios, String(fila[9] || '').trim());
    const estadoLegacy = getEstadoGeneralLegacy(estadoGeneral);
    const comentariosSerializados = stringifyComentariosPorFormulario(comentariosMap);

    const sheetRow = filaIndex + 2;
    await client.spreadsheets.values.batchUpdate({
      spreadsheetId: sheetsService.spreadsheetId,
      resource: {
        valueInputOption: 'RAW',
        data: [
          { range: `ETAPAS!F${sheetRow}`, values: [[JSON.stringify(estadoFormularios)]] },
          { range: `ETAPAS!I${sheetRow}`, values: [[estadoLegacy]] },
          { range: `ETAPAS!J${sheetRow}`, values: [[estadoGeneral]] },
          { range: `ETAPAS!K${sheetRow}`, values: [[comentariosSerializados]] }
        ]
      }
    });

    await syncWorkflowStage(id_solicitud, {
      etapa_codigo: 'solicitud', rol_responsable: 'solicitante',
      usuario_asignado: '', estado_etapa: 'devuelta', fecha_fin: new Date().toISOString()
    });

    try {
      await workflowNotificationService.notifyStageReturned({
        stage: {
          id_solicitud,
          id_usuario: fila[1],
          nombre_solicitante: fila[3],
          nombre_actividad: fila[6]
        },
        fromStage: fila[12] || 'revision_1',
        toStage: 'solicitud',
        returnRole: 'solicitante',
        comment: comentarios || '',
        observations: []
      });
    } catch (notifyErr) {
      console.warn('Error al notificar correcciones admin:', notifyErr.message);
    }

    return res.status(200).json({
      success: true,
      message: 'Correcciones enviadas correctamente',
      data: {
        id_solicitud: String(id_solicitud),
        formularios_con_correccion: formulariosCorreccion,
        estado_formularios: estadoFormularios,
        estado_general: estadoGeneral,
        comentarios_por_formulario: comentariosMap
      }
    });
  } catch (error) {
    console.error('Error en enviarCorreccionesAdmin:', error);
    return res.status(500).json({
      success: false,
      error: 'Error al enviar correcciones',
      details: error.message
    });
  }
};

/**
 * Usuario/Admin: obtiene estado general y comentarios de una solicitud.
 */
const getEstadoRevisionSolicitud = async (req, res) => {
  try {
    const { id_solicitud, userId } = req.query;

    if (!id_solicitud || !userId) {
      return res.status(400).json({
        success: false,
        error: 'Se requieren id_solicitud y userId'
      });
    }

    const client = sheetsService.getClient();
    const response = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A2:K'
    });

    const rows = response.data.values || [];
    const fila = rows.find((row) => String(row[0] || '').trim() === String(id_solicitud).trim());

    if (!fila) {
      return res.status(404).json({
        success: false,
        error: `No se encontró la solicitud con ID ${id_solicitud}`
      });
    }

    const isAdmin = await userIsAdmin(userId);
    if (!isAdmin && String(fila[1] || '').trim() !== String(userId).trim()) {
      return res.status(403).json({
        success: false,
        error: 'No tienes permisos para consultar esta solicitud'
      });
    }

    return res.status(200).json({
      success: true,
      data: buildEtapaSummary(fila)
    });
  } catch (error) {
    console.error('Error en getEstadoRevisionSolicitud:', error);
    return res.status(500).json({
      success: false,
      error: 'Error al obtener estado de revisión de la solicitud',
      details: error.message
    });
  }
};

/**
 * Usuario/Admin: guarda comentario por formulario y paso en ETAPAS.K
 * Estructura en comentarios: { pasos: { "2": { "3": "comentario" } }, ... }
 */
const guardarComentarioPaso = async (req, res) => {
  try {
    const { id_solicitud, userId, formulario, paso, comentario } = req.body;

    if (!id_solicitud || !userId || formulario === undefined || paso === undefined) {
      return res.status(400).json({
        success: false,
        error: 'Se requieren id_solicitud, userId, formulario y paso'
      });
    }

    const formularioInt = parseInt(formulario, 10);
    const pasoInt = parseInt(paso, 10);

    if (!Number.isInteger(formularioInt) || formularioInt < 1 || formularioInt > 4) {
      return res.status(400).json({
        success: false,
        error: 'formulario debe estar entre 1 y 4'
      });
    }

    if (!Number.isInteger(pasoInt) || pasoInt < 1) {
      return res.status(400).json({
        success: false,
        error: 'paso debe ser un entero mayor o igual a 1'
      });
    }

    const client = sheetsService.getClient();
    const response = await client.spreadsheets.values.get({
      spreadsheetId: sheetsService.spreadsheetId,
      range: 'ETAPAS!A2:K'
    });

    const rows = response.data.values || [];
    const filaIndex = rows.findIndex((row) => String(row[0] || '').trim() === String(id_solicitud).trim());

    if (filaIndex === -1) {
      return res.status(404).json({
        success: false,
        error: `No se encontró la solicitud con ID ${id_solicitud}`
      });
    }

    const fila = rows[filaIndex];
    const isAdmin = await userIsAdmin(userId);
    const isOwner = String(fila[1] || '').trim() === String(userId).trim();
    if (!isAdmin && !isOwner) {
      return res.status(403).json({
        success: false,
        error: 'No tienes permisos para comentar esta solicitud'
      });
    }

    const comentariosMap = parseComentariosPorFormulario(fila[10] || '');
    if (!comentariosMap.pasos || typeof comentariosMap.pasos !== 'object' || Array.isArray(comentariosMap.pasos)) {
      comentariosMap.pasos = {};
    }

    const formKey = String(formularioInt);
    const pasoKey = String(pasoInt);
    if (!comentariosMap.pasos[formKey] || typeof comentariosMap.pasos[formKey] !== 'object' || Array.isArray(comentariosMap.pasos[formKey])) {
      comentariosMap.pasos[formKey] = {};
    }

    const comentarioFinal = String(comentario || '').trim();
    if (comentarioFinal) {
      comentariosMap.pasos[formKey][pasoKey] = comentarioFinal;
    } else {
      delete comentariosMap.pasos[formKey][pasoKey];
      if (Object.keys(comentariosMap.pasos[formKey]).length === 0) {
        delete comentariosMap.pasos[formKey];
      }
      if (Object.keys(comentariosMap.pasos).length === 0) {
        delete comentariosMap.pasos;
      }
    }

    const comentariosSerializados = stringifyComentariosPorFormulario(comentariosMap);
    const sheetRow = filaIndex + 2;

    await client.spreadsheets.values.update({
      spreadsheetId: sheetsService.spreadsheetId,
      range: `ETAPAS!K${sheetRow}`,
      valueInputOption: 'RAW',
      resource: {
        values: [[comentariosSerializados]]
      }
    });

    return res.status(200).json({
      success: true,
      message: 'Comentario por paso guardado correctamente',
      data: {
        id_solicitud: String(id_solicitud),
        formulario: formularioInt,
        paso: pasoInt,
        comentario: comentarioFinal,
        comentarios_por_formulario: comentariosMap
      }
    });
  } catch (error) {
    console.error('Error en guardarComentarioPaso:', error);
    return res.status(500).json({
      success: false,
      error: 'Error al guardar comentario por paso',
      details: error.message
    });
  }
};

module.exports = {
  guardarProgreso,
  createNewRequest,
  getRequests,
  getActiveRequests,
  getCompletedRequests,
  getFormDataForm2,
  guardarGastos,
  getGastos,
  actualizarPasoMaximo,  
  validarProgresion,  
  actualizarProgresoGlobal,
  getLastId,
  guardarForm2Paso1,
  guardarForm2Paso2,
  guardarForm2Paso3,
  enviarSolicitudRevision,
  getSolicitudesRevisionAdmin,
  aprobarSolicitudAdmin,
  aprobarSolicitudCompletaAdmin,
  enviarCorreccionesAdmin,
  getEstadoRevisionSolicitud,
  guardarComentarioPaso
};
