// Strengthlab · Cierre trimestral
// Recibe las respuestas del formulario (index.html) y las guarda en la
// pestaña "Respuestas" de la planilla indicada en ID_PLANILLA.
//
// - Cada envío trae un "ID de envío". Si la misma persona vuelve a generar
//   su reporte, se actualiza su fila en lugar de crear una nueva.
// - Las columnas se buscan por su encabezado: puedes moverlas o agregar
//   columnas propias (por ejemplo "Notas") y el script no las toca.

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

function doPost(e) {
  var lock = LockService.getScriptLock();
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
    var filaExistente = buscarFila(hoja, colId, String(datos.id));

    var fila = filaExistente
      ? hoja.getRange(filaExistente, 1, 1, encabezados.length).getValues()[0]
      : encabezados.map(function () { return ''; });

    CAMPOS.forEach(function (campo) {
      var col = encabezados.indexOf(campo[1]);
      if (col >= 0) fila[col] = limpiar(datos[campo[0]]);
    });

    if (filaExistente) {
      hoja.getRange(filaExistente, 1, 1, fila.length).setValues([fila]);
    } else {
      hoja.appendRow(fila);
    }
    return responder({ ok: true, actualizado: Boolean(filaExistente) });
  } catch (err) {
    return responder({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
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
  var faltantes = CAMPOS.map(function (c) { return c[1]; })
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
