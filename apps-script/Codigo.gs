// Strengthlab · Cierre trimestral
// Recibe las respuestas del formulario (index.html) y las guarda en la
// pestaña "Respuestas" de la planilla indicada en ID_PLANILLA.
//
// - Cada envío trae un "ID de envío". Si la misma persona vuelve a generar
//   su reporte, se actualiza su fila en lugar de crear una nueva.
// - Las columnas se buscan por su encabezado: puedes moverlas o agregar
//   columnas propias (por ejemplo "Notas") y el script no las toca.
// - Guarda una copia del PDF en Drive (columna "PDF en Drive") y te avisa por
//   correo con las respuestas y el PDF adjunto cuando llega una respuesta nueva.

// Planilla "Strengthlab · Cierre trimestral (respuestas)"
var ID_PLANILLA = '1zf2ydFrgC8V3YOTTX_X_t3OUuUj_TPbDaWzOcN1XCPQ';
var HOJA = 'Respuestas';

// [clave que envía el formulario, encabezado de la columna]
var CAMPOS = [
  ['fecha', 'Fecha de envío'],
  ['nombre', 'Nombre'],
  ['ocupacion_ini', 'Ocupación al entrar'],
  ['ocupacion_act', 'Ocupación actual'],
  ['peso_ini', 'Peso inicial (kg)'],
  ['peso_act', 'Peso actual (kg)'],
  ['progreso', '1. Avances y pendientes'],
  ['cumplimiento', '2. Cumplimiento de entrenamientos (1 a 5)'],
  ['barreras_entreno', '2. Qué facilitó o dificultó cumplirlos'],
  ['entreno', '3. Acompañamiento en entrenamiento (1 a 5)'],
  ['mejora_entreno', '4. Qué mantendría y cambiaría del entrenamiento'],
  ['nutri', '5. Seguimiento de pautas de alimentación (1 a 5)'],
  ['complicacion', '6. Qué facilitó o dificultó las pautas'],
  ['rel_comida', '7. Relación con la comida'],
  ['mejora_nutri', '8. Qué mantendría y cambiaría en nutrición'],
  ['acomp', '9. Acompañamiento general (1 a 5)'],
  ['razon_acomp', '10. Motivo de la puntuación'],
  ['mejora_general', '11. Otras mejoras'],
  ['autoconfianza', '12. Cómo se siente consigo mismo/a'],
  ['lo_mejor', '13. Lo que más le gustó'],
  ['aprendizaje', '14. Aprendizajes y hábitos a mantener'],
  ['recomienda', '15. ¿Recomendaría el servicio?'],
  ['continuidad', '16. ¿Continuará el próximo trimestre?'],
  ['continuar', '16. Qué influye en su decisión'],
  ['objetivo', '17. Prioridad para el próximo trimestre'],
  ['libre', 'Algo más que agregar'],
  ['mensaje', 'Mensaje para futuros participantes'],
  ['id', 'ID de envío']
];

var MAX_TEXTO = 5000;

// Copia de cada PDF en Drive. Si esa carpeta no se puede abrir, el script
// crea una con el nombre de CARPETA_RESPALDO en «Mi unidad».
var ID_CARPETA_PDF = '1-H_uQ2FWNl5VnGHkQRSgPNfR6EJD9X0U'; // ASESORADOS / ENCUESTA TRIMESTRAL
var CARPETA_RESPALDO = 'Strengthlab · PDF Cierre trimestral';
var MAX_PDF_MB = 10;
var ENCABEZADO_PDF = 'PDF en Drive';

// Correo a la cuenta dueña de este script cada vez que llega una respuesta nueva.
var AVISAR_POR_CORREO = true;
var TITULO = 'Cierre trimestral';

// Ejecuta esta función una vez desde el editor para dar los permisos de Drive
// y de correo. Después publica una versión nueva de la implementación.
function autorizar() {
  SpreadsheetApp.openById(ID_PLANILLA).getName();
  obtenerCarpeta().getName();
  Logger.log('Listo. Correos disponibles hoy: ' + MailApp.getRemainingDailyQuota());
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var aviso = null;
  try {
    lock.waitLock(20000);
    var datos = JSON.parse(e.postData.contents);
    if (!datos || !datos.id || !datos.mensaje) {
      return responder({ ok: false, error: 'Faltan datos obligatorios' });
    }
    datos.fecha = new Date();

    var hoja = obtenerHoja();
    var encabezados = asegurarEncabezados(hoja);
    var colId = encabezados.indexOf('ID de envío') + 1;
    var colPdf = encabezados.indexOf(ENCABEZADO_PDF);
    var filaExistente = buscarFila(hoja, colId, String(datos.id));

    var fila = filaExistente
      ? hoja.getRange(filaExistente, 1, 1, encabezados.length).getValues()[0]
      : encabezados.map(function () { return ''; });

    CAMPOS.forEach(function (campo) {
      var col = encabezados.indexOf(campo[1]);
      if (col >= 0) fila[col] = limpiar(datos[campo[0]]);
    });

    // El PDF va aparte: si algo falla con él, la fila se guarda igual.
    var pdf = null;
    try {
      pdf = guardarPDF(datos, colPdf >= 0 ? fila[colPdf] : '');
      if (pdf && colPdf >= 0) fila[colPdf] = pdf.url;
    } catch (errPdf) {
      console.error('No se pudo guardar el PDF: ' + errPdf);
    }

    if (filaExistente) {
      hoja.getRange(filaExistente, 1, 1, fila.length).setValues([fila]);
    } else {
      hoja.appendRow(fila);
      aviso = { datos: datos, pdf: pdf, fila: hoja.getLastRow() };
    }
    return responder({ ok: true, actualizado: Boolean(filaExistente), pdf: Boolean(pdf) });
  } catch (err) {
    return responder({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
    if (aviso) avisarPorCorreo(aviso);
  }
}

// Abrir la URL en el navegador sirve para comprobar que está publicada.
function doGet() {
  return responder({ ok: true, mensaje: 'El script de Strengthlab está activo.' });
}

function obtenerHoja() {
  var libro = SpreadsheetApp.openById(ID_PLANILLA);
  return libro.getSheetByName(HOJA) || libro.insertSheet(HOJA);
}

// Devuelve los encabezados de la fila 1 y agrega al final los que falten.
function asegurarEncabezados(hoja) {
  var ultimaCol = Math.max(hoja.getLastColumn(), 1);
  var encabezados = hoja.getRange(1, 1, 1, ultimaCol).getValues()[0]
    .map(function (h) { return String(h).trim(); });
  if (encabezados.length === 1 && encabezados[0] === '') encabezados = [];
  var faltantes = CAMPOS.map(function (c) { return c[1]; }).concat([ENCABEZADO_PDF])
    .filter(function (h) { return encabezados.indexOf(h) < 0; });
  if (faltantes.length) {
    hoja.getRange(1, encabezados.length + 1, 1, faltantes.length).setValues([faltantes]);
    encabezados = encabezados.concat(faltantes);
  }
  return encabezados;
}

function buscarFila(hoja, col, id) {
  var ultima = hoja.getLastRow();
  if (ultima < 2) return 0;
  var ids = hoja.getRange(2, col, ultima - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === id) return i + 2;
  }
  return 0;
}

// Guarda en Drive el PDF que manda el formulario. Si la persona lo vuelve a
// generar, el PDF anterior de esa misma fila pasa a la papelera.
function guardarPDF(datos, urlAnterior) {
  if (!datos.pdf) return null;
  var bytes = Utilities.base64Decode(String(datos.pdf));
  if (bytes.length > MAX_PDF_MB * 1024 * 1024) throw new Error('El PDF es demasiado grande');
  if (String.fromCharCode(bytes[0], bytes[1], bytes[2], bytes[3]) !== '%PDF') {
    throw new Error('El archivo recibido no es un PDF');
  }
  var carpeta = obtenerCarpeta();
  var fecha = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var nombre = fecha + ' · ' + nombreArchivo(datos.pdf_nombre || datos.nombre);
  var archivo = carpeta.createFile(Utilities.newBlob(bytes, 'application/pdf', nombre));

  var idAnterior = String(urlAnterior || '').match(/[-\w]{25,}/);
  if (idAnterior) {
    try {
      var anterior = DriveApp.getFileById(idAnterior[0]);
      var padres = anterior.getParents();
      if (padres.hasNext() && padres.next().getId() === carpeta.getId()) anterior.setTrashed(true);
    } catch (e) {}
  }
  return { url: archivo.getUrl(), archivo: archivo };
}

function obtenerCarpeta() {
  try {
    return DriveApp.getFolderById(ID_CARPETA_PDF);
  } catch (e) {
    var raiz = DriveApp.getRootFolder();
    var existentes = raiz.getFoldersByName(CARPETA_RESPALDO);
    return existentes.hasNext() ? existentes.next() : raiz.createFolder(CARPETA_RESPALDO);
  }
}

function nombreArchivo(nombre) {
  var limpio = String(nombre || 'reporte').replace(/[\\\/:*?"<>|\u0000-\u001f]/g, '').trim().slice(0, 120);
  if (!limpio) limpio = 'reporte';
  return /\.pdf$/i.test(limpio) ? limpio : limpio + '.pdf';
}

// Te manda un correo con todas las respuestas y el PDF adjunto.
// Si falla, la respuesta igual queda guardada en la planilla.
function avisarPorCorreo(aviso) {
  if (!AVISAR_POR_CORREO) return;
  try {
    var datos = aviso.datos;
    var nombre = String(datos.nombre || 'Sin nombre').trim().slice(0, 80);
    var libro = SpreadsheetApp.openById(ID_PLANILLA);
    var hoja = libro.getSheetByName(HOJA);
    var enlaceFila = libro.getUrl() + '#gid=' + hoja.getSheetId() + '&range=A' + aviso.fila;
    var respuestas = CAMPOS
      .filter(function (c) { return c[0] !== 'id' && c[0] !== 'fecha'; })
      .map(function (c) {
        var valor = datos[c[0]];
        var texto = valor === undefined || valor === null || String(valor).trim() === ''
          ? '(sin respuesta)' : String(valor).slice(0, MAX_TEXTO);
        return c[1] + '\n' + texto;
      });
    var cuerpo = nombre + ' respondió el formulario «' + TITULO + '».\n\n' +
      'Ver en la planilla: ' + enlaceFila + '\n' +
      (aviso.pdf ? 'PDF en Drive: ' + aviso.pdf.url + '\n' : '') +
      '\n' + respuestas.join('\n\n');
    var opciones = { name: 'Strengthlab · Formularios' };
    if (aviso.pdf) opciones.attachments = [aviso.pdf.archivo.getBlob()];
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(),
      'Nueva respuesta · ' + TITULO + ' · ' + nombre, cuerpo, opciones);
  } catch (e) {
    console.error('No se pudo enviar el correo: ' + e);
  }
}

// Números y fechas tal cual; el texto se recorta y nunca se guarda como fórmula.
function limpiar(valor) {
  if (valor === null || valor === undefined) return '';
  if (typeof valor === 'number' || valor instanceof Date) return valor;
  var texto = String(valor).slice(0, MAX_TEXTO);
  return /^[=+\-@]/.test(texto) ? "'" + texto : texto;
}

function responder(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
