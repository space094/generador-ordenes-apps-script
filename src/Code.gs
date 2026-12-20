// =====================================================================
// Generador de órdenes de trabajo de servicio (Google Apps Script)
// Funciones con guion bajo al final (nombre_) son internas: la página
// no puede llamarlas con google.script.run.
// =====================================================================

// ---------- Configuración: reemplaza los marcadores con los IDs de tu Drive ----------
// El ID es la parte de la URL entre /d/ y /edit (hojas) o después de /folders/ (carpetas).
const SPREADSHEET_ID     = 'REEMPLAZAR_ID_LIBRO_SOLICITUDES';   // libro con Solicitudes y la plantilla
const SHEET_SOLICITUDES  = 'Solicitudes';
const SHEET_PLANTILLA    = 'Orden de trabajo de servicio';
const SHEET_BASE_LOCALES = 'Base_Locales';
const CARPETA_ID         = 'REEMPLAZAR_ID_CARPETA_ORDENES';     // carpeta donde se guardan las órdenes y PDF
const BASE_LOCALES_ID    = 'REEMPLAZAR_ID_LIBRO_BASE_LOCALES';  // opcional: base maestra en otro libro;
                                                                // si no se abre, usa la hoja Base_Locales del libro

// ---------- Columnas de Solicitudes (1 = A) ----------
const COL = {
  FECHA: 1, TICKET: 2, PRIORIDAD: 3, MOTIVO: 4, N_LOCAL: 5, NOMBRE_LOCAL: 6,
  DIRECCION: 7, OBSERVACIONES: 8, SECTOR: 9, ITEM1_DESC: 10, RESUMEN: 18,
  CORRELATIVO: 19, HORA_ENTRADA: 20, HORA_SALIDA: 21, FECHA_INICIO: 22,
  FECHA_TERMINO: 23, TECNICOS: 24, ESTADO: 25, URL: 26
};
const N_COLUMNAS_FORMULARIO = 24;
const N_COLUMNAS = 26;
const MAX_ITEMS_REGISTRO = 4;

// ---------- Celdas de la plantilla ----------
const CELDA = {
  CORRELATIVO: 'G8', LOCAL: 'C9', PRIORIDAD: 'F9', DIRECCION: 'C10', TICKET: 'F10',
  TURNO: 'F11', HORA_ENTRADA: 'C12', HORA_SALIDA: 'F12', FECHA_INICIO: 'C13',
  FECHA_TERMINO: 'F13', MOTIVO: 'C14', TRABAJO: 'C15', SECTOR: 'C16'
};
const FILA_MATERIAL = 19, MAX_MATERIALES = 7;   // filas 19 a 25
const FILA_TECNICO = 28, MAX_TECNICOS = 2;      // filas 28 y 29
const FILA_CORRELATIVO = 8, ALTO_FILA_CORRELATIVO = 22;
const ESPERA_BLOQUEO_MS = 30000;
const MAX_MOTIVO = 220;                         // caracteres que caben en la celda del motivo

const ESTADO_GENERADA = 'Generada';
const ESTADO_LOCAL_NUEVO = 'Generada (local nuevo, revisar Base_Locales)';

// ---------- Etapas ----------
// Etapa 1 (activa): la orden se llena solo con lo que trae el aviso y los datos de la visita.
// Etapa 2 (después del levantamiento o presupuesto): catálogo de repuestos, trabajo armado,
// cierre estándar, materiales automáticos, garantía, estado final y hoja de cierre.
// Para activarla, cambia a true.
const ETAPA_2_ACTIVA = false;

// ---------- Catálogos de la etapa 2 (salen del análisis de órdenes reales) ----------
const TURNO_POR_DEFECTO = 'DIURNO';
const CIERRE_ESTANDAR = 'AJUSTE PARTES Y PIEZAS, LIMPIEZA EN GENERAL';
const RESETEO = 'RESETEO OPERADOR ELECTRÓNICO';
const MATERIALES_LIMPIEZA = [['ÚTILES DE ASEO', 1], ['LUBRICANTE', 1]];
const MATERIAL_SELLO = ['SILICONA GRIS', 2];

const CATALOGO = {
  prioridades: ['Emergencia', 'Normal', 'Activo'],
  turnos: ['DIURNO', 'NOCTURNO'],
  tiposHoja: ['Única', 'Entrega provisoria', 'Cierre'],
  equipos: ['PUERTA AUTOMÁTICA CORREDERA', 'PORTILLÓN AUTOMÁTICO', 'PORTILLÓN MANUAL',
            'PORTILLÓN HIDRÁULICO', 'PUERTA ABATIBLE'],
  marcas: ['LABEL ETERNA', 'LABEL EVOLUS', 'DITEC', 'STANLEY', 'MANUSA', 'FACC', 'PORTAL'],
  ubicaciones: ['ACCESO 1', 'ACCESO 2', 'ACCESO PRINCIPAL', 'SALIDA', 'SUBTERRÁNEO', 'LINEAL DE CAJAS'],
  repuestos: [
    { nombre: 'JUEGO PATÍN Y PIVOTE' },
    { nombre: 'CRISTAL LAMINADO 6 MM', medida: true },
    { nombre: 'ACRÍLICO 6 MM', medida: true },
    { nombre: 'POLICARBONATO 6 MM', medida: true },
    { nombre: 'CARRO TRACCIÓN' },
    { nombre: 'CORREA TRACCIÓN' },
    { nombre: 'POLEA TRACCIÓN' },
    { nombre: 'MOTOR TRACCIÓN' },
    { nombre: 'SENSOR RADAR' },
    { nombre: 'FOTOCÉLULA' },
    { nombre: 'GUÍA DE PISO' },
    { nombre: 'ESCOBILLA AISLACIÓN' },
    { nombre: 'FELPA' },
    { nombre: 'PLACA ELECTRÓNICA' },
    { nombre: 'SELECTOR DE FUNCIONES' },
    { nombre: 'HOJA CORREDERA ALUMINIO AM-35' }
  ],
  trabajosExtra: [RESETEO, 'REPARACIÓN ESTRUCTURA, TRABAJO EN SOLDADURA Y PINTURA DE TERMINACIÓN'],
  estados: ['PUERTA OPERATIVA', 'PORTILLÓN OPERATIVO', 'ENTREGA PROVISORIA', 'PENDIENTE POR COORDINAR'],
  garantias: ['CORRESPONDE A GARANTÍA', 'NO CORRESPONDE A GARANTÍA (GOLPE DE TERCEROS)']
};

/**
 * Entrega los catálogos para armar las listas de la página.
 * @return {Object} Listas de prioridades, turnos, equipos, repuestos, etc.
 */
function obtenerCatalogos() {
  return Object.assign({ etapa2: ETAPA_2_ACTIVA }, CATALOGO);
}

// =====================================================================
// Acceso a hojas (con lectura única por ejecución)
// =====================================================================

let cacheLocales_ = null;
let cacheSolicitudes_ = null;

function abrirLibro_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SPREADSHEET_ID);
}

function hojaSolicitudes_() {
  return abrirLibro_().getSheetByName(SHEET_SOLICITUDES);
}

function hojaBaseLocales_() {
  try {
    const maestra = SpreadsheetApp.openById(BASE_LOCALES_ID).getSheetByName(SHEET_BASE_LOCALES);
    if (maestra) return maestra;
  } catch (e) {
    console.warn('No se pudo abrir la Base_Locales maestra: ' + e.message);
  }
  return abrirLibro_().getSheetByName(SHEET_BASE_LOCALES);
}

function mapaLocales_() {
  if (cacheLocales_) return cacheLocales_;
  cacheLocales_ = {};
  const hoja = hojaBaseLocales_();
  if (!hoja) return cacheLocales_;
  hoja.getDataRange().getValues().slice(1).forEach(f => {
    cacheLocales_[normalizarId_(f[0])] = { formato: f[1], nombre: f[5], direccion: f[6] };
  });
  return cacheLocales_;
}

// Un local que está en la base sin nombre cuenta como no encontrado: se usan los datos del aviso
function buscarLocal_(numeroLocal) {
  const local = mapaLocales_()[normalizarId_(numeroLocal)];
  return local && String(local.nombre || '').trim() ? local : null;
}

function localIncompleto_(numeroLocal) {
  const local = mapaLocales_()[normalizarId_(numeroLocal)];
  return !!local && !String(local.nombre || '').trim();
}

function filasSolicitudes_() {
  if (cacheSolicitudes_) return cacheSolicitudes_;
  const hoja = hojaSolicitudes_();
  const ultima = hoja.getLastRow();
  cacheSolicitudes_ = ultima < 2 ? [] : hoja.getRange(2, 1, ultima - 1, N_COLUMNAS).getValues();
  return cacheSolicitudes_;
}

function olvidarSolicitudes_() {
  cacheSolicitudes_ = null;
}

function tomarBloqueo_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(ESPERA_BLOQUEO_MS)) {
    throw new Error('Hay otra orden generándose. Intenta en unos segundos.');
  }
  return lock;
}

// =====================================================================
// Utilidades de formato
// =====================================================================

function normalizarId_(v) {
  return String(v === null || v === undefined ? '' : v).trim().replace(/^0+(?=\d)/, '');
}

// Clave para comparar textos: mayúsculas, sin tildes ni espacios dobles
function clave_(s) {
  return String(s || '').toUpperCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ').trim();
}

function aNumero_(texto) {
  if (typeof texto === 'number') return texto;
  const n = parseFloat(String(texto || '').replace(',', '.'));
  return isNaN(n) ? '' : n;
}

function formatearHora_(valor) {
  if (!valor) return '';
  if (valor instanceof Date) return Utilities.formatDate(valor, Session.getScriptTimeZone(), 'HH:mm') + ' HRS';
  return String(valor);
}

function formatearFecha_(valor) {
  if (!valor) return '';
  if (valor instanceof Date) return Utilities.formatDate(valor, Session.getScriptTimeZone(), 'dd-MM-yyyy');
  return String(valor);
}

function combinarFechaHora_(fecha, hora) {
  if (!(fecha instanceof Date) || !(hora instanceof Date)) return null;
  const resultado = new Date(fecha);
  resultado.setHours(hora.getHours(), hora.getMinutes(), 0, 0);
  return resultado;
}

function calcularHoras_(fechaInicio, horaEntrada, fechaTermino, horaSalida) {
  const inicio = combinarFechaHora_(fechaInicio, horaEntrada);
  const termino = combinarFechaHora_(fechaTermino, horaSalida);
  if (!inicio || !termino) return '';
  const diffMs = termino - inicio;
  if (diffMs <= 0) return '';
  return Math.round((diffMs / 3600000) * 10) / 10;
}

// Aviso cuando la salida queda antes de la entrada (o igual) en el mismo día
function revisarHorario_(d) {
  if (!(d.horaEntrada instanceof Date) || !(d.horaSalida instanceof Date)) return '';
  const inicio = d.fechaInicio instanceof Date ? d.fechaInicio : null;
  const termino = d.fechaTermino instanceof Date ? d.fechaTermino : inicio;
  if (inicio && termino && termino.getTime() > inicio.getTime()) return '';
  const entrada = d.horaEntrada.getHours() * 60 + d.horaEntrada.getMinutes();
  const salida = d.horaSalida.getHours() * 60 + d.horaSalida.getMinutes();
  if (salida > entrada) return '';
  return 'La hora de salida no es posterior a la de entrada en la misma fecha: revisa la fecha de término. No se calcularán las horas.';
}

// Escribe como texto (evita que Sheets interprete "05-12-2026" como mes/día)
function ponerTexto_(hoja, celda, valor) {
  if (valor === '' || valor === null || valor === undefined) return;
  hoja.getRange(celda).setNumberFormat('@').setValue(String(valor));
}

function valorDe_(vista, a1) {
  const col = a1.charCodeAt(0) - 64;
  const fila = parseInt(a1.slice(1), 10);
  return vista[fila - 1][col - 1];
}

function estadoOrden_(encontrado) {
  return encontrado ? ESTADO_GENERADA : ESTADO_LOCAL_NUEVO;
}

// =====================================================================
// Correlativo: ddMMyyyy-N, N = número de orden del día
// =====================================================================

function siguienteCorrelativo_() {
  const prefijo = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'ddMMyyyy');
  const re = new RegExp('^' + prefijo + '-(\\d+)$');
  let maximo = 0;
  filasSolicitudes_().forEach(f => {
    const m = String(f[COL.CORRELATIVO - 1]).trim().match(re);
    if (m) maximo = Math.max(maximo, +m[1]);
  });
  return `${prefijo}-${maximo + 1}`;
}

// Un correlativo solo puede repetirse para el mismo ticket (hoja provisoria y hoja de cierre)
function validarCorrelativo_(valor, ticket, filaExcluida) {
  if (!/^\d{8}-\d+$/.test(valor)) throw new Error('El correlativo debe tener el formato ddMMaaaa-N: ' + valor);
  const buscado = normalizarId_(ticket);
  filasSolicitudes_().forEach((f, i) => {
    if (i + 2 === filaExcluida) return;
    if (String(f[COL.CORRELATIVO - 1]).trim() === valor && normalizarId_(f[COL.TICKET - 1]) !== buscado) {
      throw new Error('El correlativo ' + valor + ' ya está usado por el ticket ' + f[COL.TICKET - 1] + '.');
    }
  });
  return valor;
}

// =====================================================================
// Registro de órdenes ya generadas
// =====================================================================

function idDesdeUrl_(url) {
  return (String(url).match(/\/d\/([A-Za-z0-9_-]+)/) || [])[1] || '';
}

function buscarOrdenRegistrada_(ticket) {
  const filas = filasSolicitudes_();
  const buscado = normalizarId_(ticket);
  if (!buscado) return null;
  for (let i = filas.length - 1; i >= 0; i--) {
    if (normalizarId_(filas[i][COL.TICKET - 1]) === buscado && filas[i][COL.URL - 1]) {
      return {
        fila: i + 2,
        correlativo: String(filas[i][COL.CORRELATIVO - 1]),
        url: String(filas[i][COL.URL - 1]),
        motivo: String(filas[i][COL.MOTIVO - 1] || ''),
        sector: String(filas[i][COL.SECTOR - 1] || '')
      };
    }
  }
  return null;
}

function nombrePorUrl_(url, respaldo) {
  try {
    return DriveApp.getFileById(idDesdeUrl_(url)).getName();
  } catch (err) {
    return respaldo;
  }
}

function trabajoDeOrden_(url) {
  try {
    const archivo = SpreadsheetApp.openById(idDesdeUrl_(url));
    const hoja = archivo.getSheetByName(SHEET_PLANTILLA) || archivo.getSheets()[0];
    return String(hoja.getRange(CELDA.TRABAJO).getDisplayValue()).trim();
  } catch (err) {
    return '';
  }
}

// =====================================================================
// Armado de textos: motivo, trabajo, sector y materiales
// =====================================================================

// Etiquetas dentro de Observaciones (formato "Problema: ... | Causa aparente: ...")
const PARTES_OBS = [
  ['problema',    /^Problema\s*:/i],
  ['causa',       /^(?:Causa(?:\s*aparente)?|Motivo)\s*:/i],
  ['ubicacion',   /^(?:Ubicaci[oó]n\s*\/\s*Sector|Ubicaci[oó]n|Sector)\s*:/i],
  ['tipoActivo',  /^(?:Tipo\s*de\s*activo|Activo)\s*:/i],
  ['datosActivo', /^(?:Datos?\s*del\s*activo|Datos?)\s*(?::|(?=\s+n\/?a$))/i], // también "Dato n/a" de capturas cortadas
  ['_ignorar',    /^(?:Tag\s*ID|Marca|Modelo|Serie)\s*:/i]
];
const ORDEN_PARTES = ['problema', 'causa', 'ubicacion', 'tipoActivo', 'datosActivo'];
const CONTACTO_EN_TEXTO = /\s*\|?\s*\b(?:Solicitante|Contacto|Tel[eé]fono|Cargo|E-?mail|Correo)\s*:[\s\S]*$/i;
const VALOR_VACIO = /^(?:n\/?a|na|x|0|-+|no aplica[n]?|sin informaci[oó]n|sin causa aparente|no informa|no determinado)\.?$/i;

// Quita los datos de contacto (solicitante, teléfono, cargo, correo) del final del texto
function quitarContacto_(texto) {
  return String(texto || '').replace(CONTACTO_EN_TEXTO, '').trim();
}

// Lee Observaciones con etiquetas o separadas por "|" en el orden
// problema, causa, ubicación, tipo de activo, datos del activo
function parsearObservaciones_(texto) {
  const partes = {};
  const piezas = quitarContacto_(texto).replace(/\r?\n/g, ' | ').split('|')
    .map(p => p.replace(/\s+/g, ' ').trim()).filter(Boolean);
  piezas.forEach(pieza => {
    let clave = '';
    let valor = pieza;
    for (let k = 0; k < PARTES_OBS.length; k++) {
      const m = pieza.match(PARTES_OBS[k][1]);
      if (m) { clave = PARTES_OBS[k][0]; valor = pieza.slice(m[0].length).trim(); break; }
    }
    if (clave === '_ignorar') return;
    if (!clave) clave = ORDEN_PARTES.filter(c => !(c in partes))[0];
    if (!clave) return;
    if (clave in partes && partes[clave]) partes[clave] += ' ' + valor;
    else partes[clave] = valor;
  });
  if (partes.problema) partes.problema = partes.problema.replace(/^\(?\d{1,2}:\d{2}\)?\s*[-–]?\s*/, '');
  ORDEN_PARTES.forEach(c => {
    partes[c] = String(partes[c] || '').trim();
    if (VALOR_VACIO.test(partes[c])) partes[c] = '';
  });
  return partes;
}

// "Solicitudes - Equipamiento - Automatic Door - Puertas Automáticas" -> "Puertas Automáticas"
function tipoCorto_(motivoPrioridad) {
  const trozos = String(motivoPrioridad || '').split(/\s+-\s+/).map(s => s.trim()).filter(Boolean);
  return trozos.length ? trozos[trozos.length - 1] : '';
}

function equipoDesdeMotivo_(motivoPrioridad) {
  const t = clave_(motivoPrioridad);
  if (/PUERTAS? AUTOMATICA/.test(t)) return 'PUERTA AUTOMÁTICA CORREDERA';
  if (/PORTILLON(ES)? AUTOMATICO/.test(t)) return 'PORTILLÓN AUTOMÁTICO';
  if (/PORTILLON(ES)? MANUAL/.test(t)) return 'PORTILLÓN MANUAL';
  if (/PORTILLON(ES)? HIDRAULICO/.test(t)) return 'PORTILLÓN HIDRÁULICO';
  return '';
}

function recortar_(texto, max) {
  if (texto.length <= max) return texto;
  const corte = texto.slice(0, max - 1);
  const espacio = corte.lastIndexOf(' ');
  return (espacio > max * 0.6 ? corte.slice(0, espacio) : corte).replace(/[\s,;|—-]+$/, '') + '…';
}

// Motivo: tipo — problema | causa.
// El sector ya va en su propia celda (C16) y el tipo de activo del aviso
// ("Instalación", "EQUIPO", "infra") no agrega nada, así que quedan fuera
// para que el problema completo quepa sin cortarse.
function armarMotivo_(d) {
  const p = parsearObservaciones_(d.observaciones);
  const base = [tipoCorto_(d.motivoPrioridad), p.problema].filter(Boolean).join(' — ');
  const texto = [base, p.causa ? 'Causa: ' + p.causa : ''].filter(Boolean).join(' | ');
  return recortar_(texto, MAX_MOTIVO);
}

function repuestoDelCatalogo_(nombre) {
  const k = clave_(nombre);
  return CATALOGO.repuestos.filter(r => clave_(r.nombre) === k)[0] || null;
}

function descripcionRepuesto_(r) {
  const nombre = String(r.nombre || '').trim().toUpperCase();
  const ancho = aNumero_(r.ancho), alto = aNumero_(r.alto);
  return ancho && alto ? `${nombre} MEDIDA ${ancho} X ${alto} MM` : nombre;
}

function esVidrio_(texto) {
  return /CRISTAL|ACRILICO|POLICARBONATO|VIDRIO/.test(clave_(texto));
}

function contiene_(lineas, texto) {
  const k = clave_(texto);
  return lineas.some(l => clave_(l).indexOf(k) !== -1);
}

// Trabajo: encabezado del equipo, provisión e instalación, otros trabajos,
// texto libre, cierre estándar, garantía y observación técnica
function armarTrabajo_(d) {
  if (!ETAPA_2_ACTIVA) return String(d.resumenTrabajo || '').trim();
  const lineas = [];
  const encabezado = [d.equipo, d.ubicacion, d.marca].map(s => String(s || '').trim()).filter(Boolean).join(' ');
  if (encabezado) lineas.push(encabezado.toUpperCase() + ':');

  const repuestos = (d.repuestos || []).map(r => {
    const cant = aNumero_(r.cantidad);
    return descripcionRepuesto_(r) + (cant && cant !== 1 ? ` (${cant})` : '');
  });
  if (repuestos.length) lineas.push('PROVISIÓN E INSTALACIÓN ' + repuestos.join(' - '));

  const extras = (d.trabajosExtra || []).map(String);
  const conReseteo = extras.some(t => clave_(t) === clave_(RESETEO));
  extras.filter(t => clave_(t) !== clave_(RESETEO)).forEach(t => lineas.push(t));

  if (d.resumenTrabajo) lineas.push(String(d.resumenTrabajo).trim());

  if (d.cierre !== false && !contiene_(lineas, 'AJUSTE PARTES Y PIEZAS')) {
    lineas.push(CIERRE_ESTANDAR + (conReseteo && !contiene_(lineas, RESETEO) ? ', ' + RESETEO : ''));
  } else if (conReseteo && !contiene_(lineas, RESETEO)) {
    lineas.push(RESETEO);
  }

  if (d.garantia) lineas.push(String(d.garantia).toUpperCase());
  if (d.observacion) lineas.push('OBSERVACIÓN: ' + String(d.observacion).trim());
  return lineas.join('\n');
}

function estadoFinal_(d) {
  if (d.estadoFinal) return String(d.estadoFinal).toUpperCase();
  return d.tipoHoja === 'Entrega provisoria' ? 'ENTREGA PROVISORIA' : '';
}

// Sector de trabajo: sector del aviso y estado final, si lo hay
function armarSector_(d) {
  if (!ETAPA_2_ACTIVA) return String(d.sectorTrabajo || '').trim();
  return [String(d.sectorTrabajo || '').trim(), estadoFinal_(d)].filter(Boolean).join(' — ');
}

function sinRepetidos_(lista) {
  const vistos = {};
  return lista.filter(([desc]) => {
    const k = clave_(desc);
    if (!k || vistos[k]) return false;
    vistos[k] = true;
    return true;
  });
}

// Materiales: repuestos del catálogo, materiales libres y, si corresponde,
// útiles de aseo, lubricante y silicona
function armarMateriales_(d, conAutomaticos) {
  const lista = [];
  if (!ETAPA_2_ACTIVA) conAutomaticos = false;
  if (ETAPA_2_ACTIVA) (d.repuestos || []).forEach(r => lista.push([descripcionRepuesto_(r), aNumero_(r.cantidad) || 1]));
  (d.items || []).forEach(([desc, cant]) => {
    if (desc) lista.push([String(desc).trim(), aNumero_(cant)]);
  });
  if (conAutomaticos !== false) {
    if (d.cierre !== false) MATERIALES_LIMPIEZA.forEach(m => lista.push(m.slice()));
    if (lista.some(([desc]) => esVidrio_(desc))) lista.push(MATERIAL_SELLO.slice());
  }
  return sinRepetidos_(lista);
}

// =====================================================================
// Datos opcionales de la página (se aplican a cada ticket)
// =====================================================================

function hayDatosDeTrabajo_(x) {
  return !!(x && (x.equipo || x.marca || x.ubicacion || (x.repuestos || []).length ||
    String(x.resumen || '').trim() || (x.trabajosExtra || []).length || x.garantia ||
    String(x.observacion || '').trim()));
}

function aplicarExtras_(d, x, varios) {
  if (!x) return d;
  if (x.horaEntrada) d.horaEntrada = parsearHora_(x.horaEntrada);
  if (x.horaSalida) d.horaSalida = parsearHora_(x.horaSalida);
  if (x.fechaInicio) d.fechaInicio = parsearFecha_(x.fechaInicio);
  if (x.fechaTermino) d.fechaTermino = parsearFecha_(x.fechaTermino);
  if (x.tecnicos) d.cantidadTecnicos = x.tecnicos;
  if (x.prioridad) d.prioridad = x.prioridad;
  if (x.turno) d.turno = x.turno;
  if (x.tipoHoja) d.tipoHoja = x.tipoHoja;
  if (x.correlativo && !varios) d.correlativo = String(x.correlativo).trim(); // nunca el mismo en varios tickets
  if (x.equipo) d.equipo = x.equipo;
  if (x.marca) d.marca = x.marca;
  if (x.ubicacion) d.ubicacion = x.ubicacion;
  if (String(x.resumen || '').trim()) d.resumenTrabajo = String(x.resumen).trim();
  if (x.garantia) d.garantia = x.garantia;
  if (x.estadoFinal) d.estadoFinal = x.estadoFinal;
  if (String(x.observacion || '').trim()) d.observacion = String(x.observacion).trim();
  if (x.cierre === false) d.cierre = false;
  d.trabajosExtra = (x.trabajosExtra || []).slice();
  d.repuestos = (x.repuestos || []).filter(r => r && r.nombre).map(r => ({
    nombre: r.nombre, cantidad: aNumero_(r.cantidad) || 1, ancho: r.ancho || '', alto: r.alto || ''
  }));
  d.items = (d.items || []).concat((x.materiales || []).map(s => String(s).trim()).filter(Boolean).map(parsearMaterial_));
  return d;
}

function avisosDeExtras_(d) {
  const a = [];
  (d.repuestos || []).forEach(r => {
    const cat = repuestoDelCatalogo_(r.nombre);
    if (cat && cat.medida && !(aNumero_(r.ancho) && aNumero_(r.alto))) {
      a.push('Falta la medida (ancho y alto en mm) de: ' + cat.nombre + '.');
    }
  });
  const horario = revisarHorario_(d);
  if (horario) a.push(horario);
  return a;
}

// =====================================================================
// Generación de la orden (compartida por Formulario y Web App)
// =====================================================================

function escribirMateriales_(hoja, items, filasLibres) {
  const colocados = items.slice(0, filasLibres.length);
  colocados.forEach(([desc, cant], k) => {
    const fila = FILA_MATERIAL + filasLibres[k];
    hoja.getRange('B' + fila).setValue(desc);
    hoja.getRange('G' + fila).setValue(cant === '' ? '' : aNumero_(cant));
  });
  return colocados;
}

function escribirTecnicos_(hoja, nTec, horas, limpiarSobrantes) {
  for (let t = 0; t < MAX_TECNICOS; t++) {
    const f = FILA_TECNICO + t;
    if (t < nTec) {
      hoja.getRange('B' + f).setValue('Técnico ' + (t + 1));
      hoja.getRange('E' + f + ':F' + f).setValues([['H/H', 1]]);
      if (horas !== '') hoja.getRange('G' + f).setValue(horas);
    } else if (limpiarSobrantes) {
      hoja.getRange('B' + f).clearContent();
      hoja.getRange('E' + f + ':G' + f).clearContent();
    }
  }
}

function crearOrden_(d) {
  const ss = abrirLibro_();
  const plantilla = ss.getSheetByName(SHEET_PLANTILLA);
  if (!plantilla) throw new Error('No existe la hoja "' + SHEET_PLANTILLA + '".');
  const carpeta = DriveApp.getFolderById(CARPETA_ID); // si falla, falla antes de crear nada

  const local = buscarLocal_(d.numeroLocal);
  const nombreLocal = local ? local.nombre : d.nombreLocal;
  const direccion = (local && String(local.direccion || '').trim()) || d.direccion;
  const nombreCompletoLocal = local
    ? `${local.formato} ${nombreLocal} L-${d.numeroLocal}`
    : `${nombreLocal} L-${d.numeroLocal}`;

  const correlativo = d.correlativo
    ? validarCorrelativo_(String(d.correlativo).trim(), d.ticket, d.fila)
    : siguienteCorrelativo_();
  const sufijo = d.tipoHoja === 'Cierre' ? ' CIERRE' : d.tipoHoja === 'Entrega provisoria' ? ' PROVISORIA' : '';
  const nombreArchivo = `${d.ticket} ${nombreLocal} ` +
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'ddMMyy') + sufijo;

  const trabajo = armarTrabajo_(d);
  const items = armarMateriales_(d);
  const sector = armarSector_(d);
  const horas = calcularHoras_(d.fechaInicio, d.horaEntrada, d.fechaTermino, d.horaSalida);
  const nTecnicos = Math.min(parseInt(d.cantidadTecnicos, 10) || 0, MAX_TECNICOS);

  let nuevoArchivo = null;
  try {
    nuevoArchivo = SpreadsheetApp.create(nombreArchivo);
    const hojaPorBorrar = nuevoArchivo.getSheets()[0];
    const hoja = plantilla.copyTo(nuevoArchivo);
    hoja.setName(SHEET_PLANTILLA);
    nuevoArchivo.deleteSheet(hojaPorBorrar);

    hoja.getRange(CELDA.CORRELATIVO).setValue(correlativo);
    hoja.setRowHeight(FILA_CORRELATIVO, ALTO_FILA_CORRELATIVO);
    hoja.getRange(CELDA.LOCAL).setValue(nombreCompletoLocal);
    hoja.getRange(CELDA.PRIORIDAD).setValue(d.prioridad);
    hoja.getRange(CELDA.DIRECCION).setValue(direccion);
    ponerTexto_(hoja, CELDA.TICKET, d.ticket);
    hoja.getRange(CELDA.TURNO).setValue(d.turno || TURNO_POR_DEFECTO);
    hoja.getRange(CELDA.MOTIVO).setValue(armarMotivo_(d)).setWrap(true);
    if (trabajo) hoja.getRange(CELDA.TRABAJO).setValue(trabajo).setWrap(true);
    if (sector) hoja.getRange(CELDA.SECTOR).setValue(sector);

    ponerTexto_(hoja, CELDA.HORA_ENTRADA, formatearHora_(d.horaEntrada));
    ponerTexto_(hoja, CELDA.HORA_SALIDA, formatearHora_(d.horaSalida));
    ponerTexto_(hoja, CELDA.FECHA_INICIO, formatearFecha_(d.fechaInicio));
    ponerTexto_(hoja, CELDA.FECHA_TERMINO, formatearFecha_(d.fechaTermino));

    escribirMateriales_(hoja, items, Array.from({ length: MAX_MATERIALES }, (_, i) => i));
    escribirTecnicos_(hoja, nTecnicos, horas, false);

    DriveApp.getFileById(nuevoArchivo.getId()).moveTo(carpeta);
  } catch (err) {
    if (nuevoArchivo) {
      try { DriveApp.getFileById(nuevoArchivo.getId()).setTrashed(true); } catch (e) { /* sin acción */ }
    }
    throw err;
  }

  return {
    url: nuevoArchivo.getUrl(), encontrado: !!local, nombreArchivo: nombreArchivo, correlativo: correlativo,
    trabajo: trabajo, items: items,
    sinEspacio: Math.max(items.length - MAX_MATERIALES, 0)
  };
}

// =====================================================================
// Vía Formulario
// =====================================================================

function generarDesdeFila_(fila) {
  const hoja = hojaSolicitudes_();
  const datos = hoja.getRange(fila, 1, 1, N_COLUMNAS_FORMULARIO).getValues()[0];
  const [fecha, ticket, prioridad, motivoPrioridad, numeroLocal, nombreLocal, direccion,
         observaciones, sectorTrabajo,
         item1Desc, item1Cant, item2Desc, item2Cant, item3Desc, item3Cant, item4Desc, item4Cant,
         resumenTrabajo, correlativo,
         horaEntrada, horaSalida, fechaInicio, fechaTermino, cantidadTecnicos] = datos;
  if (!ticket) return;

  olvidarSolicitudes_();
  const previa = buscarOrdenRegistrada_(ticket);
  if (previa && previa.fila !== fila) {
    hoja.getRange(fila, COL.ESTADO).setValue('Duplicado de la fila ' + previa.fila + ', no se generó');
    return;
  }

  try {
    const r = crearOrden_({
      fila, ticket, prioridad, motivoPrioridad, numeroLocal, nombreLocal, direccion,
      observaciones: quitarContacto_(observaciones), sectorTrabajo,
      equipo: equipoDesdeMotivo_(motivoPrioridad),
      items: [[item1Desc, item1Cant], [item2Desc, item2Cant], [item3Desc, item3Cant], [item4Desc, item4Cant]]
        .filter(([desc]) => desc),
      resumenTrabajo, correlativo, horaEntrada, horaSalida, fechaInicio, fechaTermino, cantidadTecnicos
    });
    hoja.getRange(fila, COL.CORRELATIVO).setValue(r.correlativo);
    hoja.getRange(fila, COL.ESTADO).setValue(estadoOrden_(r.encontrado));
    hoja.getRange(fila, COL.URL).setValue(r.url);
  } catch (err) {
    hoja.getRange(fila, COL.ESTADO).setValue('Error: ' + err.message);
  }
}

function generarDesdeFormulario(e) {
  const lock = tomarBloqueo_();
  try {
    generarDesdeFila_(e.range.getRow());
  } finally {
    lock.releaseLock();
  }
}

// =====================================================================
// Lectura del texto en crudo
// =====================================================================

const ETIQUETAS = [
  ['ticket',           'N[°ºo]\\s*de\\s*Orden\\s*Proveedor'],
  ['prioridad',        'Prioridad\\s*de\\s*la\\s*orden'],
  ['motivoPrioridad',  'Motivo\\s*de\\s*la\\s*prioridad'],
  ['_proveedor',       'Nombre\\s*Proveedor'],
  ['_contacto',        'Contacto'],
  ['_telefono',        'Tel[eé]fono'],
  ['_solicitante',     'Solicitante'],
  ['_correo',          'E-?mail|Correo'],
  ['_marca',           'Marca'],
  ['_modelo',          'Modelo'],
  ['_serie',           'Serie'],
  ['numeroLocal',      'N[°ºo]\\s*Local'],
  ['nombreLocal',      'Nombre\\s*de\\s*Local'],
  ['direccion',        'Direcci[oó]n'],
  ['observaciones',    'Observaciones'],
  ['_caso',            'Caso\\s*\\(Ticket\\)'],
  ['horaEntrada',      'Hora\\s*de\\s*entrada'],
  ['horaSalida',       'Hora\\s*de\\s*salida'],
  ['fechaInicio',      'Fecha\\s*de\\s*inicio'],
  ['fechaTermino',     'Fecha\\s*de\\s*t[eé]rmino'],
  ['resumenTrabajo',   'Resumen\\s*del\\s*trabajo'],
  ['sectorTrabajo',    'Sector\\s*de\\s*trabajo'],
  ['cantidadTecnicos', 'T[eé]cnicos'],
  ['correlativo',      'Correlativo'],
  ['material',         'Material']
];

function limpiarValor_(s) {
  return s.replace(/\s+/g, ' ').replace(/^[\s|]+|[\s|]+$/g, '').trim();
}

function parsearHora_(s) {
  const m = String(s || '').match(/(\d{1,2})[:.](\d{2})/);
  if (!m || +m[1] > 23 || +m[2] > 59) return '';
  return new Date(1970, 0, 1, +m[1], +m[2]);
}

function parsearFecha_(s) {
  const m = String(s || '').match(/(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})/);
  if (!m) return '';
  const dia = +m[1], mes = +m[2];
  let anio = +m[3];
  if (anio < 100) anio += 2000;
  const f = new Date(anio, mes - 1, dia);
  return (f.getDate() === dia && f.getMonth() === mes - 1) ? f : '';
}

// "Perno anclaje x 8" -> ["Perno anclaje", "8"]; "Tubo 20x20" queda entero
function parsearMaterial_(s) {
  const m = String(s).match(/^(.*\S)\s+[x×]\s*(\d+(?:[.,]\d+)?)\s*$/i);
  return m ? [m[1].trim(), m[2].replace(',', '.')] : [String(s).trim(), ''];
}

function parsearTickets_(texto) {
  const t = String(texto).replace(/\u00a0/g, ' ');
  const hallazgos = [];
  ETIQUETAS.forEach(([clave, patron]) => {
    const re = new RegExp('(?:' + patron + ')\\s*:', 'gi');
    let m;
    while ((m = re.exec(t)) !== null) {
      hallazgos.push({ clave, inicio: m.index, fin: m.index + m[0].length });
    }
  });
  hallazgos.sort((a, b) => a.inicio - b.inicio);

  const tickets = [];
  let actual = null;
  hallazgos.forEach((h, i) => {
    const siguiente = i + 1 < hallazgos.length ? hallazgos[i + 1].inicio : t.length;
    const valor = limpiarValor_(t.slice(h.fin, siguiente));
    if (h.clave === 'ticket') {
      actual = { ticket: valor, materiales: [] };
      tickets.push(actual);
    } else if (actual && h.clave === 'material') {
      if (valor) actual.materiales.push(valor);
    } else if (actual && h.clave.charAt(0) !== '_') {
      actual[h.clave] = valor;
    }
  });

  return tickets.map(x => {
    const obs = quitarContacto_(x.observaciones || '');
    const sector = x.sectorTrabajo || parsearObservaciones_(obs).ubicacion;
    return {
      ticket: x.ticket,
      prioridad: x.prioridad || '',
      motivoPrioridad: x.motivoPrioridad || '',
      numeroLocal: (x.numeroLocal || '').trim(),
      nombreLocal: x.nombreLocal || '',
      direccion: x.direccion || '',
      observaciones: obs,
      sectorTrabajo: sector,
      equipo: equipoDesdeMotivo_(x.motivoPrioridad),
      items: x.materiales.map(parsearMaterial_),
      resumenTrabajo: x.resumenTrabajo || '',
      correlativo: x.correlativo || '',
      horaEntrada: parsearHora_(x.horaEntrada),
      horaSalida: parsearHora_(x.horaSalida),
      fechaInicio: parsearFecha_(x.fechaInicio),
      fechaTermino: parsearFecha_(x.fechaTermino),
      cantidadTecnicos: x.cantidadTecnicos || ''
    };
  });
}

function ticketsConExtras_(texto, extras) {
  const base = parsearTickets_(texto);
  if (!base.length) throw new Error('No encontré "N° de Orden Proveedor" en el texto.');
  return base.map(d => aplicarExtras_(d, extras, base.length > 1));
}

// =====================================================================
// Vista previa
// =====================================================================

function resumenLocal_(d) {
  const e = buscarLocal_(d.numeroLocal);
  return {
    encontrado: !!e,
    local: e ? `${e.formato} ${e.nombre} L-${d.numeroLocal}` : `${d.nombreLocal} L-${d.numeroLocal}`,
    direccion: (e && String(e.direccion || '').trim()) || d.direccion
  };
}

function validarTicket_(d, loc) {
  const a = [];
  if (!/^\d{8,}$/.test(d.ticket)) a.push('Falta el N° de orden proveedor o no parece válido: ' + (d.ticket || 'vacío'));
  if (!d.prioridad) a.push('Falta la prioridad.');
  if (!d.motivoPrioridad) a.push('Falta el motivo de la prioridad.');
  if (!d.numeroLocal) a.push('Falta el N° de local.');
  else if (localIncompleto_(d.numeroLocal)) a.push('El local ' + d.numeroLocal + ' está en Base_Locales sin nombre ni dirección; se usarán los datos del texto.');
  else if (!loc.encontrado) a.push('El local ' + d.numeroLocal + ' no está en Base_Locales; se usarán los datos del texto.');
  if (loc.encontrado && !String(loc.direccion || '').trim()) a.push('El local ' + d.numeroLocal + ' no tiene dirección en Base_Locales ni en el texto.');
  if (!d.observaciones) a.push('Faltan las observaciones.');
  else if (!parsearObservaciones_(d.observaciones).problema) a.push('No encontré el problema en las observaciones.');
  return a;
}

/**
 * Lee el texto pegado y muestra cómo quedará cada orden, sin crear nada.
 * @param {string} texto  Texto del proveedor con uno o más tickets.
 * @param {Object} extras  Datos del trabajo ingresados en la página (opcional).
 * @return {Object[]} Un resumen por ticket con avisos.
 */
function previsualizar(texto, extras) {
  const tickets = ticketsConExtras_(texto, extras);
  const varios = tickets.length > 1;
  return tickets.map(d => {
    const loc = resumenLocal_(d);
    const previa = buscarOrdenRegistrada_(d.ticket);
    const esCierre = d.tipoHoja === 'Cierre';
    const avisos = validarTicket_(d, loc).concat(avisosDeExtras_(d));
    if (varios && hayDatosDeTrabajo_(extras)) avisos.push('Los datos del trabajo se aplicarán a los ' + tickets.length + ' tickets.');
    if (varios && extras && extras.correlativo) avisos.push('Con varios tickets, el correlativo escrito no se usa: se asigna uno a cada orden.');
    if (esCierre && !previa) avisos.push('No encontré una hoja anterior de este ticket: se asignará un correlativo nuevo.');
    if (esCierre && previa && !hayDatosDeTrabajo_(extras)) { d.resumenTrabajo = trabajoDeOrden_(previa.url); d.equipo = ''; }
    const items = armarMateriales_(d);
    if (items.length > MAX_MATERIALES) avisos.push('Hay ' + items.length + ' materiales y la plantilla tiene espacio para ' + MAX_MATERIALES + '.');
    return {
      ticket: d.ticket,
      prioridad: d.prioridad,
      motivo: armarMotivo_(d),
      local: loc.local,
      direccion: loc.direccion,
      sector: armarSector_(d),
      trabajo: armarTrabajo_(d),
      materiales: items.map(([desc, cant]) => desc + (cant !== '' ? ' x ' + cant : '')),
      avisos: avisos,
      cierre: esCierre && !!previa,
      existente: previa ? previa.url : '',
      correlativoExistente: previa ? previa.correlativo : ''
    };
  });
}

// =====================================================================
// Crear órdenes
// =====================================================================

/**
 * Crea las órdenes de los tickets del texto pegado.
 * @param {string} texto  Texto del proveedor con uno o más tickets.
 * @param {string[]} forzar  Tickets que se crean aunque ya tengan orden.
 * @param {Object} extras  Datos del trabajo ingresados en la página (opcional).
 * @return {Object[]} Un resultado por ticket: archivo, url, correlativo, aviso o error.
 */
function procesarTexto(texto, forzar, extras) {
  const tickets = ticketsConExtras_(texto, extras);
  const permitidos = (forzar || []).map(normalizarId_);
  const conTrabajo = hayDatosDeTrabajo_(extras);

  const hoja = hojaSolicitudes_();
  const lock = tomarBloqueo_();
  try {
    olvidarSolicitudes_();
    return tickets.map(d => {
      try {
        const previa = buscarOrdenRegistrada_(d.ticket);
        const esCierre = d.tipoHoja === 'Cierre';
        if (previa && !esCierre && permitidos.indexOf(normalizarId_(d.ticket)) === -1) {
          return {
            ticket: d.ticket,
            archivo: nombrePorUrl_(previa.url, d.ticket),
            url: previa.url,
            correlativo: previa.correlativo,
            duplicado: true,
            aviso: 'Este ticket ya tenía una orden; no se creó otra.'
          };
        }
        if (esCierre && previa) {
          if (!d.correlativo) d.correlativo = previa.correlativo;
          if (!conTrabajo) { d.resumenTrabajo = trabajoDeOrden_(previa.url); d.equipo = ''; }
        }

        const r = crearOrden_(d);
        const it = r.items.concat([[], [], [], []]).slice(0, MAX_ITEMS_REGISTRO);
        const fila = [
          new Date(), d.ticket, d.prioridad, d.motivoPrioridad, d.numeroLocal, d.nombreLocal, d.direccion,
          d.observaciones, d.sectorTrabajo,
          it[0][0] || '', aNumero_(it[0][1]), it[1][0] || '', aNumero_(it[1][1]),
          it[2][0] || '', aNumero_(it[2][1]), it[3][0] || '', aNumero_(it[3][1]),
          r.trabajo, r.correlativo, d.horaEntrada, d.horaSalida, d.fechaInicio, d.fechaTermino,
          d.cantidadTecnicos, estadoOrden_(r.encontrado), r.url
        ];
        hoja.appendRow(fila);
        if (cacheSolicitudes_) cacheSolicitudes_.push(fila);

        const avisos = [];
        if (!r.encontrado) avisos.push('Local no está en Base_Locales; se usaron los datos del texto.');
        if (r.sinEspacio) avisos.push('Sin espacio para ' + r.sinEspacio + ' material(es).');
        const horario = revisarHorario_(d);
        if (horario) avisos.push(horario);
        return {
          ticket: d.ticket,
          archivo: r.nombreArchivo,
          url: r.url,
          correlativo: r.correlativo,
          duplicado: false,
          aviso: avisos.join(' ')
        };
      } catch (err) {
        return { ticket: d.ticket, error: err.message };
      }
    });
  } finally {
    lock.releaseLock();
  }
}

// =====================================================================
// Completar una orden ya creada
// =====================================================================

/**
 * Agrega horario, trabajo, materiales, técnicos y estado a una orden existente.
 * @param {string} ticket  N° de orden proveedor.
 * @param {Object} x  Datos ingresados en la página.
 * @return {Object} Archivo, url y lista de cambios.
 */
function completarOrden(ticket, x) {
  x = x || {};
  const d = aplicarExtras_({ items: [] }, x, false);
  const conTrabajo = hayDatosDeTrabajo_(x);
  const tecnicos = parseInt(x.tecnicos, 10) || 0;

  const hayCambios = d.horaEntrada || d.horaSalida || d.fechaInicio || d.fechaTermino || d.items.length ||
                     conTrabajo || tecnicos || x.estadoFinal || x.prioridad || x.turno;
  if (!hayCambios) throw new Error('No ingresaste datos para completar.');

  const lock = tomarBloqueo_();
  try {
    olvidarSolicitudes_();
    const reg = buscarOrdenRegistrada_(ticket);
    if (!reg) throw new Error('No encontré una orden generada para el ticket ' + ticket + '.');
    const id = idDesdeUrl_(reg.url);
    if (!id) throw new Error('No pude abrir el archivo de esa orden.');

    const archivo = SpreadsheetApp.openById(id);
    const hoja = archivo.getSheetByName(SHEET_PLANTILLA) || archivo.getSheets()[0];
    const registro = hojaSolicitudes_();
    const vista = hoja.getRange('A1:G30').getDisplayValues();
    const cambios = [];

    const actual = {
      horaEntrada: parsearHora_(valorDe_(vista, CELDA.HORA_ENTRADA)),
      horaSalida: parsearHora_(valorDe_(vista, CELDA.HORA_SALIDA)),
      fechaInicio: parsearFecha_(valorDe_(vista, CELDA.FECHA_INICIO)),
      fechaTermino: parsearFecha_(valorDe_(vista, CELDA.FECHA_TERMINO))
    };
    const total = {
      horaEntrada: d.horaEntrada || actual.horaEntrada,
      horaSalida: d.horaSalida || actual.horaSalida,
      fechaInicio: d.fechaInicio || actual.fechaInicio,
      fechaTermino: d.fechaTermino || actual.fechaTermino
    };

    if (d.horaEntrada)  { ponerTexto_(hoja, CELDA.HORA_ENTRADA, formatearHora_(d.horaEntrada));   registro.getRange(reg.fila, COL.HORA_ENTRADA).setValue(d.horaEntrada); }
    if (d.horaSalida)   { ponerTexto_(hoja, CELDA.HORA_SALIDA, formatearHora_(d.horaSalida));     registro.getRange(reg.fila, COL.HORA_SALIDA).setValue(d.horaSalida); }
    if (d.fechaInicio)  { ponerTexto_(hoja, CELDA.FECHA_INICIO, formatearFecha_(d.fechaInicio));  registro.getRange(reg.fila, COL.FECHA_INICIO).setValue(d.fechaInicio); }
    if (d.fechaTermino) { ponerTexto_(hoja, CELDA.FECHA_TERMINO, formatearFecha_(d.fechaTermino)); registro.getRange(reg.fila, COL.FECHA_TERMINO).setValue(d.fechaTermino); }
    if (d.horaEntrada || d.horaSalida || d.fechaInicio || d.fechaTermino) cambios.push('Horario');
    const avisoHorario = revisarHorario_(total);
    if (avisoHorario) cambios.push(avisoHorario);

    if (x.prioridad) {
      hoja.getRange(CELDA.PRIORIDAD).setValue(x.prioridad);
      registro.getRange(reg.fila, COL.PRIORIDAD).setValue(x.prioridad);
      cambios.push('Prioridad');
    }
    if (x.turno) {
      hoja.getRange(CELDA.TURNO).setValue(x.turno);
      cambios.push('Turno');
    }

    if (conTrabajo) {
      if (!d.equipo) d.equipo = equipoDesdeMotivo_(reg.motivo);
      const trabajo = armarTrabajo_(d);
      hoja.getRange(CELDA.TRABAJO).setValue(trabajo).setWrap(true);
      registro.getRange(reg.fila, COL.RESUMEN).setValue(trabajo);
      cambios.push('Trabajo');
    }

    if (x.estadoFinal) {
      hoja.getRange(CELDA.SECTOR).setValue(armarSector_({ sectorTrabajo: reg.sector, estadoFinal: x.estadoFinal }));
      cambios.push('Estado final');
    }

    const existentes = {};
    const libres = [];
    for (let i = 0; i < MAX_MATERIALES; i++) {
      const desc = String(valorDe_(vista, 'B' + (FILA_MATERIAL + i))).trim();
      if (desc) existentes[clave_(desc)] = true;
      else libres.push(i);
    }
    const nuevos = armarMateriales_(d, conTrabajo).filter(([desc]) => !existentes[clave_(desc)]);
    if (nuevos.length) {
      const colocados = escribirMateriales_(hoja, nuevos, libres);
      colocados.forEach(([desc, cant], k) => {
        const idx = libres[k];
        if (idx < MAX_ITEMS_REGISTRO) {
          registro.getRange(reg.fila, COL.ITEM1_DESC + idx * 2).setValue(desc);
          registro.getRange(reg.fila, COL.ITEM1_DESC + 1 + idx * 2).setValue(aNumero_(cant));
        }
      });
      if (colocados.length) cambios.push('Materiales (' + colocados.length + ')');
      if (nuevos.length > colocados.length) cambios.push('Sin espacio para ' + (nuevos.length - colocados.length) + ' material(es)');
    }

    const yaAnotados = [0, 1].filter(t => String(valorDe_(vista, 'B' + (FILA_TECNICO + t))).trim()).length;
    const nTec = Math.min(tecnicos || yaAnotados, MAX_TECNICOS);
    if (nTec > 0) {
      const horas = calcularHoras_(total.fechaInicio, total.horaEntrada, total.fechaTermino, total.horaSalida);
      escribirTecnicos_(hoja, nTec, horas, !!tecnicos);
      if (tecnicos) registro.getRange(reg.fila, COL.TECNICOS).setValue(tecnicos);
      if (tecnicos || horas !== '') cambios.push('Mano de obra');
      if (horas === '' && (total.horaEntrada || total.horaSalida)) cambios.push('No pude calcular las horas: revisa entrada, salida y fechas');
    }

    SpreadsheetApp.flush();
    return { ticket: String(ticket), archivo: archivo.getName(), url: reg.url, cambios: cambios };
  } finally {
    lock.releaseLock();
  }
}

// =====================================================================
// Lectura de foto o captura del ticket con Gemini
// La clave va en Propiedades del script con el nombre GEMINI_API_KEY.
// =====================================================================

const GEMINI_MODELOS = ['gemini-flash-latest', 'gemini-flash-lite-latest'];

const PROMPT_IMAGEN = `Lee la imagen de una orden de trabajo de un portal de proveedores y devuelve SOLO un arreglo JSON, con un objeto por orden visible. Cada objeto tiene estas claves de texto:
"ticket": número de "N° de Orden Proveedor" (solo dígitos),
"prioridad": valor de "Prioridad de la orden",
"motivo": valor de "Motivo de la prioridad",
"numeroLocal": valor de "N° Local" tal como aparece, solo el número,
"nombreLocal": valor de "Nombre de Local",
"direccion": valor de "Dirección",
"observaciones": texto completo de "Observaciones", incluyendo Problema, Ubicación / Sector y Tipo de activo.
Copia el texto exactamente como se ve. No inventes ni corrijas datos. Si un campo no se ve, usa "". Ignora contacto, teléfono y caso.`;

/**
 * Lee una foto o captura del ticket y la devuelve como texto en el formato del portal.
 * @param {string} base64  Imagen en base64, sin el prefijo data:.
 * @param {string} mime  Tipo de imagen, por ejemplo image/jpeg.
 * @return {string} Texto listo para pegar en el cuadro del ticket.
 */
function extraerDesdeImagen(base64, mime) {
  const clave = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!clave) throw new Error('Falta GEMINI_API_KEY en las propiedades del script.');
  if (!base64) throw new Error('No llegó la imagen.');

  const cuerpo = {
    contents: [{ parts: [
      { text: PROMPT_IMAGEN },
      { inline_data: { mime_type: mime || 'image/jpeg', data: base64 } }
    ] }],
    generationConfig: { responseMimeType: 'application/json', temperature: 0 }
  };
  const texto = llamarGemini_(clave, cuerpo);

  const data = JSON.parse(texto);
  const partes = (((data.candidates || [])[0] || {}).content || {}).parts || [];
  const salida = partes.map(p => p.text || '').join('');
  let lista;
  try { lista = JSON.parse(salida); } catch (e) { throw new Error('No pude interpretar la respuesta de Gemini.'); }
  if (!Array.isArray(lista)) lista = [lista];
  if (!lista.length) throw new Error('No encontré órdenes en la imagen.');
  return lista.map(aTextoCrudo_).join('\n\n');
}

/**
 * Llama a Gemini con reintentos. Ante 429, 500 o 503 espera y reintenta;
 * si el modelo principal sigue saturado, prueba el siguiente de GEMINI_MODELOS.
 * Si el 429 es por el cupo diario gratis, no reintenta ese modelo (no se
 * renueva hasta el día siguiente) y avisa con un mensaje claro.
 */
function llamarGemini_(clave, cuerpo) {
  const ESPERAS = [2000, 5000, 10000];
  let ultimo = '';
  let modelosSinCupoDiario = 0;
  for (const modelo of GEMINI_MODELOS) {
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + modelo + ':generateContent';
    for (let intento = 0; intento <= ESPERAS.length; intento++) {
      const resp = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        headers: { 'x-goog-api-key': clave },
        payload: JSON.stringify(cuerpo),
        muteHttpExceptions: true
      });
      const codigo = resp.getResponseCode();
      const texto = resp.getContentText();
      if (codigo === 200) return texto;
      const info = errorGemini_(texto);
      ultimo = 'Gemini respondió ' + codigo + ' (' + modelo + '): ' + info.mensaje;
      console.warn(ultimo);
      if ([429, 500, 503].indexOf(codigo) === -1) throw new Error(ultimo);
      if (codigo === 429 && info.diario) { modelosSinCupoDiario++; break; }
      if (intento < ESPERAS.length) {
        Utilities.sleep(info.esperaMs && info.esperaMs <= 20000 ? info.esperaMs : ESPERAS[intento]);
      }
    }
  }
  if (modelosSinCupoDiario === GEMINI_MODELOS.length) {
    throw new Error('Se terminó el cupo diario gratis de Gemini. Se renueva a medianoche hora del ' +
      'Pacífico (EE. UU.). Mientras tanto, pega el texto del aviso en el cuadro.');
  }
  throw new Error(ultimo + ' Intenta de nuevo en unos minutos.');
}

// Saca del error de Gemini el mensaje, si el límite es diario y cuánto esperar.
function errorGemini_(texto) {
  const salida = { mensaje: String(texto || '').slice(0, 200), diario: false, esperaMs: 0 };
  try {
    const err = JSON.parse(texto).error || {};
    salida.mensaje = String(err.message || salida.mensaje).split('\n')[0].slice(0, 200);
    (err.details || []).forEach(det => {
      (det.violations || []).forEach(v => {
        if (/PerDay/i.test(String(v.quotaId || ''))) salida.diario = true;
      });
      const m = String(det.retryDelay || '').match(/^([\d.]+)s$/);
      if (m) salida.esperaMs = Math.ceil(parseFloat(m[1]) * 1000);
    });
  } catch (e) { /* respuesta sin JSON */ }
  return salida;
}

function aTextoCrudo_(t) {
  const campos = [
    ['N° de Orden Proveedor', t.ticket],
    ['Prioridad de la orden', t.prioridad],
    ['Motivo de la prioridad', t.motivo],
    ['N° Local', t.numeroLocal],
    ['Nombre de Local', t.nombreLocal],
    ['Dirección', t.direccion],
    ['Observaciones', t.observaciones]
  ];
  // En Observaciones cada salto de línea separa una parte (Problema, Sector, ...):
  // se conserva como " | " para que parsearObservaciones_ no pierda el sector.
  return campos.map(([e, v]) => {
    let txt = String(v == null ? '' : v);
    if (e === 'Observaciones') txt = txt.split(/\r?\n/).map(l => l.trim()).filter(Boolean).join(' | ');
    return e + ': ' + txt.replace(/\s+/g, ' ').trim();
  }).join('\n');
}

// =====================================================================
// PDF
// =====================================================================

/**
 * Exporta la orden del ticket como PDF en la carpeta de órdenes.
 * @param {string} ticket  N° de orden proveedor.
 * @return {Object} Nombre y url del PDF.
 */
function generarPdf(ticket) {
  const reg = buscarOrdenRegistrada_(ticket);
  if (!reg) throw new Error('No encontré una orden generada para el ticket ' + ticket + '.');
  const id = idDesdeUrl_(reg.url);
  const archivo = SpreadsheetApp.openById(id);
  SpreadsheetApp.flush();
  const hoja = archivo.getSheetByName(SHEET_PLANTILLA) || archivo.getSheets()[0];
  const nombre = archivo.getName() + '.pdf';

  const url = 'https://docs.google.com/spreadsheets/d/' + id + '/export?' + [
    'format=pdf', 'size=letter', 'portrait=true', 'fitw=true', 'gridlines=false',
    'printtitle=false', 'sheetnames=false', 'pagenumbers=false', 'fzr=false',
    'horizontal_alignment=CENTER', 'top_margin=0.4', 'bottom_margin=0.4',
    'left_margin=0.4', 'right_margin=0.4', 'gid=' + hoja.getSheetId()
  ].join('&');

  const resp = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });
  if (resp.getResponseCode() !== 200) {
    throw new Error('No se pudo exportar el PDF (código ' + resp.getResponseCode() + '). Intenta de nuevo.');
  }
  const blob = resp.getBlob().setName(nombre);

  const carpeta = DriveApp.getFolderById(CARPETA_ID);
  const previos = carpeta.getFilesByName(nombre);
  while (previos.hasNext()) previos.next().setTrashed(true);
  const pdf = carpeta.createFile(blob);
  return { nombre: nombre, url: pdf.getUrl() };
}

// Ejecutar una vez desde el editor para conceder los permisos (PDF)
function autorizarPermisos() {
  UrlFetchApp.fetch('https://www.google.com');
  DriveApp.getRootFolder();
  abrirLibro_();
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Orden de trabajo')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
