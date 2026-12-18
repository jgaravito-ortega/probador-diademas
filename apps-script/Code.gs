/** @OnlyCurrentDoc  Solo puede tocar este Sheet, no los demás archivos de la cuenta. */
/**
 * Recibe los resultados del probador web (https://jgaravito-ortega.github.io/probador-diademas/)
 * y los anota en la hoja «Equipos en oficina» de este Sheet.
 * Se publica como aplicación web: ejecutar como yo, acceso cualquiera. Por eso cada llamada
 * trae un código que se compara con la propiedad CODIGO (Configuración del proyecto → Propiedades).
 */
const HOJA = 'Equipos en oficina';
const FILA_INICIO = 11;          // primera fila de la tabla
const ELEMENTOS = ['Diadema', 'Teclado y mouse'];
const MAX = { marca: 80, serial: 60, falla: 500, probador: 60 };

function doPost(e) {
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const acceso = revisarCodigo_(d.codigo);
    if (acceso) return respuesta_({ ok: false, error: acceso });
    if (!dentroDelLimite_('g', 40, 60) || !dentroDelLimite_('d', 150, 86400))
      return respuesta_({ ok: false, error: 'Demasiados envíos seguidos. Espera un minuto.' });

    const elemento = ELEMENTOS.indexOf(d.elemento) >= 0 ? d.elemento : null;
    const funciona = d.funciona === 'Sí' || d.funciona === 'No' ? d.funciona : null;
    if (!elemento || !funciona) return respuesta_({ ok: false, error: 'Datos incompletos.' });

    const fila = [
      elemento,
      texto_(d.marca, MAX.marca),
      texto_(d.serial, MAX.serial),
      funciona,
      texto_(d.falla, MAX.falla),
      '',   // Decisión: la toma el equipo después
      'Probado en el probador web por ' + (texto_(d.probador, MAX.probador) || 'sin nombre') + ' el ' +
        Utilities.formatDate(new Date(), 'America/Bogota', 'dd/MM/yyyy HH:mm')
    ];

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const hoja = SpreadsheetApp.getActive().getSheetByName(HOJA);
      if (!hoja) return respuesta_({ ok: false, error: 'No se encontró la hoja de destino.' });
      const r = filaLibre_(hoja);
      hoja.getRange(r, 3, 1, 2).setNumberFormat('@');   // marca y serial como texto: 000123 no pasa a 123
      hoja.getRange(r, 2, 1, fila.length).setValues([fila]);
      return respuesta_({ ok: true, fila: r, numero: hoja.getRange(r, 1).getValue() });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    console.error(err);
    if (String(err.message) === 'TABLA_LLENA') return respuesta_({ ok: false, error: 'La tabla del Sheet está llena: hay que agregar filas.' });
    return respuesta_({ ok: false, error: 'No se pudo guardar. Intenta de nuevo.' });
  }
}

// Comprobar el código sin enviar datos (para la pantalla de acceso)
function doGet(e) {
  const c = e && e.parameter && e.parameter.codigo;
  if (!c) return respuesta_({ ok: true, servicio: 'probador-diademas' });
  const acceso = revisarCodigo_(c);
  return respuesta_(acceso ? { ok: false, error: acceso } : { ok: true });
}

// Devuelve '' si el código sirve, o el mensaje de error.
// Los intentos fallidos (GET y POST) tienen su propio tope: 20 por minuto. Así adivinar
// el código tomaría décadas, y quien lo intente no agota el cupo de los guardados reales.
function revisarCodigo_(c) {
  if (!dentroDelLimite_('f', 20, 60, true)) return 'Demasiados intentos. Espera un minuto.';
  const real = PropertiesService.getScriptProperties().getProperty('CODIGO');
  if (!!real && typeof c === 'string' && c.trim().toUpperCase() === real.toUpperCase()) return '';
  dentroDelLimite_('f', 20, 60);   // cuenta el fallo
  return 'Código de acceso incorrecto.';
}

// Contador por ventana de tiempo. soloMirar: consulta sin sumar.
// shortcut: CacheService no es atómico; con muchas llamadas a la vez el conteo puede quedarse corto unas pocas.
function dentroDelLimite_(tipo, max, segundos, soloMirar) {
  const cache = CacheService.getScriptCache();
  const clave = tipo + Math.floor(Date.now() / (segundos * 1000));
  const n = Number(cache.get(clave) || 0) + (soloMirar ? 0 : 1);
  if (!soloMirar) cache.put(clave, String(n), Math.min(segundos * 2, 21600));
  return soloMirar ? n < max : n <= max;
}

// Texto limpio y corto; si empieza como fórmula, se guarda como texto
function texto_(v, max) {
  let s = String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

// Primera fila de la tabla (columna # llena) sin Elemento.
// shortcut: si las 50 filas están usadas falla con aviso; agregar filas en el Sheet si algún día se llena.
function filaLibre_(hoja) {
  const n = hoja.getLastRow() - FILA_INICIO + 1;
  const valores = hoja.getRange(FILA_INICIO, 1, Math.max(n, 1), 2).getValues();
  for (let i = 0; i < valores.length; i++) if (valores[i][0] !== '' && valores[i][1] === '') return FILA_INICIO + i;
  throw new Error('TABLA_LLENA');
}

function respuesta_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
