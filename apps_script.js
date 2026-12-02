// =====================================================================
// REDA3 — Google Apps Script (Backend + Frontend)
// =====================================================================
// DESPLIEGUE COMO WEB APP (HTML servido desde el mismo Apps Script):
// 1. Abre tu Google Sheet "Negocios" → Extensiones → Apps Script.
// 2. En Code.gs: borra el contenido y pega este archivo completo.
// 3. Crear archivo HTML: + (Agregar archivo) → HTML → nombre "asesor"
//    (sin la extensión .html, Apps Script la añade sola).
//    Pega el contenido de asesor.html dentro y guarda.
// 4. Guarda todo (Ctrl+S).
// 5. Implementar → Nueva implementación → tipo "Aplicación web":
//    - Ejecutar como: Yo
//    - Quién tiene acceso: Cualquier persona (o "con cuenta de Google" si quieres
//      forzar login Google además del password de la app).
// 6. Copia la URL del Web App: ahí entran los asesores (no necesita server.js).
//
// MODO DESARROLLO LOCAL (opcional, para probar sin redeploy):
// - npm start con server.js sirve asesor.html en http://localhost:8080
// - El frontend detecta automáticamente si está en GAS o local y usa el
//   transporte adecuado (google.script.run vs fetch al proxy /api).
// =====================================================================

// ===== CONFIGURACIÓN CUENTA DE COBRO =====
// *** IMPORTANTE: reemplaza estos valores antes de usar "Imprimir cuenta de cobro" ***
// 1. Sube "Cuenta Cobro.docx" a Google Drive
// 2. Ábrelo con Google Docs (Abrir con → Google Docs) — se crea una copia editable
// 3. Edita el template reemplazando los datos fijos por estos placeholders EXACTOS:
//      {{ciudad_emision}}, {{fecha_texto}}
//      {{empresa_razon_social}}, {{empresa_nit}}
//      {{asesor_nombre}}, {{asesor_cedula}}, {{asesor_ciudad_cc}}
//      {{valor_numero}}, {{valor_letras}}
//      {{concepto}}
//      {{asesor_direccion}}
//      {{banco}}, {{tipo_cuenta}}, {{numero_cuenta}}
// 4. Copia el ID del Google Doc (de la URL: /document/d/ID_AQUI/edit) y pégalo abajo
const EMPRESA_RAZON_SOCIAL = 'BIENES S.A.S';        // TODO: confirmar razón social
const EMPRESA_NIT          = '900.144.609-8';       // TODO: confirmar NIT
const CIUDAD_EMISION       = 'Pereira';
const GERENTE_EMAIL        = 'german.zuluaga@a3inmobiliarios.com';
const TEMPLATE_CUENTA_COBRO_ID = '1AuwcoDnsX_NX3k-jFe6xSUNQfWtgLT4Oy3sTynGAx5c';

// ===== CONFIGURACIÓN =====
// Nombres de las hojas en tu Google Sheet (deben existir)
const HOJAS = {
  asesores: 'Asesores',
  inmuebles: 'Inmuebles',
  clientes: 'Clientes',
  arriendos: 'Arriendos',
  ventas: 'Ventas',
  pagos: 'Pagos',
  comisiones: 'Comisiones',
  partes: 'Partes',
  oficina: 'Oficina',
  origen: 'Origen',
  zona: 'Zona',
  acciones: 'Acciones',
  tipos_accion: 'TipoAccion',
  bonificaciones: 'Bonificaciones',
  parametros: 'Parametros',
  cobros_arriendo: 'CobrosArriendo',
  bonificaciones_mes: 'BonificacionesMes',
  ppto: 'Ppto'
};

// Columnas de cada hoja (en orden exacto)
const COLUMNAS = {
  asesores: ['id_asesor', 'nombre', 'vinculacion', 'estado',
             'cedula', 'ciudad_cc', 'direccion', 'banco', 'tipo_cuenta', 'numero_cuenta', 'email',
             'password', 'rol'],
  // fecha_captacion / id_asesor_captador / id_accion_captacion se sellan AUTOMÁTICAMENTE
  // al registrar una acción comercial de tipo "Captación…" (ver recalcularCaptacionInmueble_).
  inmuebles: ['id_inmueble', 'codigo_plataforma', 'nombre', 'ciudad', 'zona', 'tipo', 'residencial_comercial', 'estado',
              'fecha_captacion', 'id_asesor_captador', 'id_accion_captacion'],
  clientes: ['id_cliente', 'nombre', 'telefono', 'email', 'tipo_persona', 'tipo_documento', 'numero_documento', 'activo'],
  arriendos: ['id_arriendo', 'año', 'mes', 'mercado', 'id_inmueble',
              'valor_canon', 'administracion', 'pct_comision_oficina', 'comision_oficina',
              'oficina_captacion', 'origen_captacion', 'oficina_cierre', 'origen_cierre',
              'referido_captador', 'numero_captador_r', 'valor_ref_captador',
              'referido_cerrador', 'numero_cerrador_r', 'valor_ref_cerrador',
              'meses_contrato', 'estado_arriendo',
              // pagado: marca manual del GERENTE = "ya le pagué las comisiones de este negocio"
              'pagado', 'fecha_pagado', 'pagado_por',
              // bono_captacion_pct: +0.02 / +0.01 / 0 según meses entre captación e inicio (derivado en servidor)
              'bono_captacion_pct',
              // Colegaje: comision_oficina guarda la parte NETA de REDA3; comision_bruta el total pactado
              'modalidad', 'tipo_colega', 'nombre_colega', 'pct_colega', 'comision_bruta'],
  ventas: ['id_venta', 'año', 'mes', 'mercado', 'id_inmueble',
           'valor_base_comision', 'pct_comision_oficina', 'comision_oficina',
           'comision_por_punta',
           'oficina_captacion', 'origen_captacion', 'oficina_cierre', 'origen_cierre',
           'referido_captador', 'numero_captador_r', 'valor_ref_captador',
           'referido_cerrador', 'numero_cerrador_r', 'valor_ref_cerrador',
           'estado_venta',
           // pagado: marca manual del GERENTE = "ya le pagué las comisiones de este negocio"
           'pagado', 'fecha_pagado', 'pagado_por',
           'modalidad', 'tipo_colega', 'nombre_colega', 'pct_colega', 'comision_bruta'],
  // comision_pagada: marca del GERENTE por HITO ("ya le pagué a los asesores la comisión
  // de esta cuota"). En ventas la comisión se paga hito por hito, no de una sola vez.
  pagos: ['id_pago', 'id_venta', 'fecha_pago', 'año_pago', 'mes_pago', 'valor_cobrado', 'observacion', 'estado', 'pct_pago',
          'comision_pagada', 'fecha_comision_pagada', 'comision_pagada_por'],
  comisiones: ['id_asesor', 'id_negocio', 'valor_comision', 'punta', 'participacion', 'estado'],
  partes: ['id_parte', 'id_negocio', 'tipo_negocio', 'rol', 'id_cliente', 'participacion_pct'],
  oficina: ['id_oficina', 'nombre'],
  origen: ['id_origen', 'nombre', 'circulo'],
  zona: ['id_zona', 'comuna', 'ciudad'],
  acciones: ['id_accion', 'id_asesor', 'fecha', 'mes', 'tipo', 'descripcion', 'id_inmueble'],
  tipos_accion: ['id_tipo', 'nombre', 'activo', 'puntaje'],
  cobros_arriendo: ['id_cobro', 'id_arriendo', 'año_cobro', 'mes_cobro', 'fecha_pago', 'valor_cobrado', 'estado', 'observacion'],
  bonificaciones_mes: ['id_bonmes', 'id_asesor', 'año', 'mes', 'fecha', 'categoria', 'comision_generada', 'acciones_mes', 'fijo', 'pct_variable', 'variable', 'total', 'continuidad', 'calculado_en', 'cobrada_en']
};

// ===== UTILIDADES =====

// Función de un solo uso para forzar la autorización de Drive, Documents y Gmail.
// Ejecútala manualmente desde el editor de Apps Script (▶ Ejecutar → autorizarPermisos)
// la primera vez. SIN try/catch para que el primer error de permisos dispare el popup
// de autorización. Después de aceptar permisos, vuelve a ejecutarla y debería terminar OK.
function autorizarPermisos() {
  // 1) Drive: leer carpeta raíz para forzar scope drive
  Logger.log('Probando DriveApp...');
  var rootName = DriveApp.getRootFolder().getName();
  Logger.log('DriveApp OK - root: ' + rootName);

  // 2) Drive + Documents: abrir el template para forzar scope documents
  Logger.log('Probando template del Doc...');
  var f = DriveApp.getFileById(TEMPLATE_CUENTA_COBRO_ID);
  Logger.log('Template encontrado: ' + f.getName());
  var doc = DocumentApp.openById(TEMPLATE_CUENTA_COBRO_ID);
  Logger.log('DocumentApp OK - doc: ' + doc.getName());

  // 2b) Forzar scope drive COMPLETO (no solo readonly): hacer una copia y borrarla
  // Esto es necesario porque el flujo real de cuenta de cobro usa makeCopy().
  Logger.log('Probando makeCopy (scope drive completo)...');
  var copiaTemp = f.makeCopy('__test_autorizacion_borrar__');
  copiaTemp.setTrashed(true);
  Logger.log('makeCopy OK - copia temporal creada y borrada');

  // 3) Mail: consultar cuota para forzar scope send_mail
  Logger.log('Probando MailApp...');
  var quota = MailApp.getRemainingDailyQuota();
  Logger.log('MailApp OK - cuota restante: ' + quota);

  Logger.log('=== Autorización completada exitosamente ===');
}

function getSheet(nombre) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombre);
}

// Parseo numérico tolerante a formato español ("1.234,56") y valores vacíos.
function numVal(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  var s = String(v).trim();
  if (s === '') return 0;
  if (s.indexOf(',') > -1) s = s.replace(/\./g, '').replace(',', '.');
  var n = Number(s);
  return isFinite(n) ? n : 0;
}

// Normaliza un nombre para comparar duplicados: minúsculas, sin tildes, sin signos, espacios simples
function normalizarNombre_(s) {
  if (s === null || s === undefined) return '';
  return String(s).toLowerCase()
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^\w\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

// Lee todos los datos de una hoja y devuelve array de objetos
function leerHoja(nombreHoja) {
  const sheet = getSheet(nombreHoja);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  }).filter(obj => {
    // Filtrar filas vacías
    return Object.values(obj).some(v => v !== '' && v !== null && v !== undefined);
  });
}

// ===== CACHE DE HOJAS (Fase 1 performance) =====
// Cachea el resultado de leerHoja() en CacheService por TTL.
// Las hojas grandes (>95KB serializadas) saltean el cache y se leen siempre frescas.
// Para invalidar cuando se escribe, llamar invalidarCacheHojas([...]).
const TTL_HOJA = {
  // Catálogos casi estáticos (cambian rara vez)
  'Oficina': 1800, 'Origen': 1800, 'Zona': 1800,
  'TipoAccion': 1800, 'Bonificaciones': 1800, 'Parametros': 1800,
  // Maestros que pueden cambiar varias veces al día
  'Asesores': 300, 'Inmuebles': 120, 'Clientes': 120,
  // Datos transaccionales (cambian al guardar negocios)
  'Arriendos': 30, 'Ventas': 30, 'Pagos': 30, 'Comisiones': 30,
  'Partes': 30, 'CobrosArriendo': 30, 'Acciones': 60,
  'BonificacionesMes': 60, 'Ppto': 1800
};
function leerHojaCache(nombreHoja, ttlOverride) {
  var ttl = ttlOverride || TTL_HOJA[nombreHoja] || 60;
  var key = 'hoja_' + nombreHoja;
  try {
    var cache = CacheService.getScriptCache();
    var cached = cache.get(key);
    if (cached) {
      try { return JSON.parse(cached); } catch (e) { /* fall through */ }
    }
    var data = leerHoja(nombreHoja);
    try {
      var json = JSON.stringify(data);
      if (json.length < 95 * 1024) cache.put(key, json, ttl);
    } catch (e) { /* hoja demasiado grande o no serializable */ }
    return data;
  } catch (e) {
    // Si el cache no está disponible, leer fresco
    return leerHoja(nombreHoja);
  }
}
function invalidarCacheHojas(listaNombres) {
  if (!listaNombres || !listaNombres.length) return;
  try {
    var cache = CacheService.getScriptCache();
    cache.removeAll(listaNombres.map(function(n){ return 'hoja_' + n; }));
  } catch (e) { /* ignore */ }
}

// Ejecutar manualmente desde el editor de Apps Script (menú Ejecutar) tras editar
// hojas directamente en Google Sheets, para que los cambios se reflejen al instante
// sin esperar a que expire el TTL del caché.
function limpiarCacheCatalogos() {
  invalidarCacheHojas(Object.keys(HOJAS).map(function(k){ return HOJAS[k]; }));
}

// Genera el siguiente ID secuencial (ASE-054, INM-219, etc.)
function siguienteId(nombreHoja, prefijo) {
  const datos = leerHoja(nombreHoja);
  let max = 0;
  datos.forEach(d => {
    const id = d[Object.keys(d)[0]] || '';
    const num = parseInt(String(id).split('-')[1]);
    if (!isNaN(num) && num > max) max = num;
  });
  return prefijo + '-' + String(max + 1).padStart(3, '0');
}

// Devuelve los meses del contrato del arriendo. Para registros legacy sin el campo,
// infiere por la regla del % comisión (≤10% → 12 meses administración, >10% → 1 mes colocación).
function mesesContratoDe(arriendo) {
  var n = parseInt(arriendo.meses_contrato, 10);
  if (n && n > 0) return n;
  var pct = numVal(arriendo.pct_comision_oficina);
  return (pct > 0 && pct <= 0.10) ? 12 : 1;
}

// Tope de meses para lo que le corresponde al asesor (comisión y "comisión generada" de la
// bonificación). Lo que el contrato pase de 12 meses es solo de la empresa: cobros, cuenta de
// cobro e ingreso siguen usando mesesContratoDe (todos los meses). Espejo en asesor.html.
var MESES_TOPE_ASESOR = 12;
function mesesComisionablesDe_(arriendo) {
  return Math.min(mesesContratoDe(arriendo), MESES_TOPE_ASESOR);
}

// True si el pago de una venta ya ingresó a la oficina a la fecha `hoy`.
// Usa fecha_pago; si no parsea, compara año_pago/mes_pago contra el mes actual.
// Pago sin ninguna fecha → se cuenta como ingresado (criterio indulgente,
// consistente con el resto del módulo de bonificaciones).
function pagoYaIngresado_(p, hoy) {
  if (p.fecha_pago && p.fecha_pago !== '') {
    var fp = fechaLocalDe_(p.fecha_pago);
    if (fp) return fp <= hoy;
  }
  var ap = Number(p['año_pago'] || p['ano_pago']) || 0;
  var mp = Number(p.mes_pago) || 0;
  if (ap && mp) {
    return (ap * 100 + mp) <= (hoy.getFullYear() * 100 + (hoy.getMonth() + 1));
  }
  return true;
}

// Normaliza un nombre para comparar tipos de acción sin importar mayúsculas,
// acentos ni espacios repetidos (ej. "Open  HOUSE" === "open house").
function normalizarNombre(s) {
  return String(s == null ? '' : s)
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '') // quitar acentos
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

// Construye un mapa { nombreNormalizado: puntaje } a partir de las filas de TipoAccion.
// Puntaje vacío o no numérico → 1. Si no se pasan tipos (undefined) → mapa vacío
// (comportamiento legacy: cada acción vale 1 vía el default de puntajeDeTipo).
function construirMapaPuntajesAccion(tipos_accion) {
  var mapa = {};
  if (!tipos_accion || !tipos_accion.length) return mapa;
  tipos_accion.forEach(function(t) {
    var p = numVal(t.puntaje);
    mapa[normalizarNombre(t.nombre)] = (p > 0) ? p : 1;
  });
  return mapa;
}

// Puntaje de una acción según su tipo. Default 1 si el tipo no está en el mapa.
function puntajeDeTipo(tipo, mapa) {
  var p = mapa[normalizarNombre(tipo)];
  return (typeof p === 'number' && p > 0) ? p : 1;
}

// Genera N filas en CobrosArriendo desde el mes de firma del arriendo hacia adelante
// (N = meses_contrato). Cada fila nace COBRADO con fecha_pago = día 1 del mes_cobro.
// Gerencia puede inhabilitar (NO_COBRADO) o cancelar desde su perfil si algún mes no se cobra.
// Calcula las filas de cobros proyectados SIN escribir nada. Separar el cálculo de la
// escritura permite tenerlas listas antes de borrar los cobros viejos: si el cálculo
// fallara, CobrosArriendo no se habría tocado.
function filasCobrosProyectados_(arriendo) {
  var meses = mesesContratoDe(arriendo);
  var comMensual = numVal(arriendo.comision_oficina);
  var anoBase = parseInt(arriendo['año'], 10) || new Date().getFullYear();
  var mesBase = parseInt(arriendo.mes, 10) || (new Date().getMonth() + 1); // 1..12
  var filas = [];
  for (var i = 0; i < meses; i++) {
    var mTotal = mesBase + i;
    var anoCobro = anoBase + Math.floor((mTotal - 1) / 12);
    var mesCobro = ((mTotal - 1) % 12) + 1;
    filas.push({
      id_cobro: '',                       // se numera al escribir
      id_arriendo: arriendo.id_arriendo,
      'año_cobro': anoCobro,
      mes_cobro: mesCobro,
      fecha_pago: new Date(anoCobro, mesCobro - 1, 1),
      valor_cobrado: comMensual,
      estado: 'COBRADO',
      observacion: ''
    });
  }
  return filas;
}

// Escribe las filas numerando los id_cobro de corrido. siguienteId lee la hoja ENTERA,
// así que llamarlo dentro del bucle costaba una lectura completa por mes de contrato.
function escribirCobrosProyectados_(filas) {
  if (!filas || !filas.length) return 0;
  var base = siguienteId(HOJAS.cobros_arriendo, 'COB');
  var n = parseInt(String(base).split('-')[1], 10) || 1;
  filas.forEach(function(f, i){
    f.id_cobro = 'COB-' + String(n + i).padStart(3, '0');
    agregarFila(HOJAS.cobros_arriendo, COLUMNAS.cobros_arriendo, f);
  });
  return filas.length;
}

function generarCobrosProyectados(arriendo) {
  return escribirCobrosProyectados_(filasCobrosProyectados_(arriendo));
}

// Crea hoja CobrosArriendo si no existe, agrega columna meses_contrato a Arriendos
// si falta y actualiza el umbral de PIEDRA en Bonificaciones.
// Se ejecuta una vez vía endpoint setup_cobros_arriendo.
function setupCobrosArriendo() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var resultado = { sheet_creada: false, columna_agregada: false, piedra_actualizada: false };

  // 1) Crear hoja CobrosArriendo
  var hojaCobros = ss.getSheetByName(HOJAS.cobros_arriendo);
  if (!hojaCobros) {
    hojaCobros = ss.insertSheet(HOJAS.cobros_arriendo);
    hojaCobros.appendRow(COLUMNAS.cobros_arriendo);
    hojaCobros.getRange(1, 1, 1, COLUMNAS.cobros_arriendo.length).setFontWeight('bold');
    resultado.sheet_creada = true;
  } else {
    // Hoja ya existe: agregar columna fecha_pago si falta (entre mes_cobro y valor_cobrado)
    var headersCob = hojaCobros.getRange(1, 1, 1, hojaCobros.getLastColumn()).getValues()[0];
    if (headersCob.indexOf('fecha_pago') === -1) {
      var idxValor = headersCob.indexOf('valor_cobrado');
      if (idxValor === -1) {
        hojaCobros.getRange(1, headersCob.length + 1).setValue('fecha_pago').setFontWeight('bold');
      } else {
        hojaCobros.insertColumnBefore(idxValor + 1);
        hojaCobros.getRange(1, idxValor + 1).setValue('fecha_pago').setFontWeight('bold');
      }
      resultado.fecha_pago_agregada = true;
    }
  }

  // 2) Agregar columna meses_contrato a Arriendos
  var hojaArr = ss.getSheetByName(HOJAS.arriendos);
  var headersArr = hojaArr.getRange(1, 1, 1, hojaArr.getLastColumn()).getValues()[0];
  if (headersArr.indexOf('meses_contrato') === -1) {
    hojaArr.getRange(1, headersArr.length + 1).setValue('meses_contrato').setFontWeight('bold');
    resultado.columna_agregada = true;
  }

  // 3) Actualizar umbral PIEDRA en Bonificaciones (3.260.417 según Comisiones.xlsx)
  actualizarFila(HOJAS.bonificaciones, 'categoria', 'PIEDRA', { min_comision_oficina: 3260417 });
  resultado.piedra_actualizada = true;

  return resultado;
}

// Puntajes oficiales por tipo de acción comercial (catálogo fijo de 14 tipos).
// Fuente de verdad del seed; luego es editable desde la hoja TipoAccion.
var PUNTAJES_ACCION = [
  { nombre: 'Captacion en venta',                puntaje: 1 },
  { nombre: 'Captacion en arriendo',             puntaje: 1 },
  { nombre: 'Captacion compartida',              puntaje: 0.5 },
  { nombre: 'Videos en redes sociales solo',     puntaje: 2 },
  { nombre: 'Videos redes sociales compartido',  puntaje: 1 },
  { nombre: 'Estados whatsapp',                   puntaje: 1 },
  { nombre: 'Estados en instagram',               puntaje: 1 },
  { nombre: 'Open house',                         puntaje: 2 },
  { nombre: 'Marketplace',                        puntaje: 1 },
  { nombre: 'Trabajo colegaje',                   puntaje: 1 },
  { nombre: 'Gestion en porterias',               puntaje: 1 },
  { nombre: 'Tik Tok',                            puntaje: 1 },
  { nombre: 'Repost de estados en instagram',     puntaje: 0.5 },
  { nombre: 'Repost en estados de whatsapp',      puntaje: 0.5 }
];

// Fija el catálogo TipoAccion a los 14 tipos oficiales con su puntaje.
// - Agrega la columna 'puntaje' si falta.
// - Por cada tipo del spec: lo actualiza (activo + puntaje) si ya existe (match por
//   nombre normalizado), o lo crea si falta.
// - Desactiva (activo=FALSE) cualquier tipo existente que no esté en el spec.
// Idempotente. Se ejecuta una vez vía endpoint setup_puntajes_accion.
function setupPuntajesAccion() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var resultado = { columna_agregada: false, creados: [], actualizados: [], desactivados: [] };

  var hoja = ss.getSheetByName(HOJAS.tipos_accion);
  if (!hoja) throw new Error('Hoja ' + HOJAS.tipos_accion + ' no existe');

  // 1) Asegurar columna 'puntaje'
  var headers = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
  if (headers.indexOf('puntaje') === -1) {
    hoja.getRange(1, headers.length + 1).setValue('puntaje').setFontWeight('bold');
    resultado.columna_agregada = true;
  }

  // 2) Upsert de los 14 tipos del spec
  var existentes = leerHoja(HOJAS.tipos_accion);
  // Derivar el prefijo de id de las filas actuales (ej. 'TIP-001' → 'TIP'); fallback 'TIP'.
  var prefijoTipo = 'TIP';
  for (var pi = 0; pi < existentes.length; pi++) {
    var partes = String(existentes[pi].id_tipo || '').split('-');
    if (partes.length >= 2 && partes[0]) { prefijoTipo = partes[0]; break; }
  }
  var specNorm = {};
  PUNTAJES_ACCION.forEach(function(s) {
    var norm = normalizarNombre(s.nombre);
    specNorm[norm] = true;
    var fila = existentes.find(function(t) { return normalizarNombre(t.nombre) === norm; });
    if (fila) {
      actualizarFila(HOJAS.tipos_accion, 'id_tipo', fila.id_tipo, { activo: 'SI', puntaje: s.puntaje });
      resultado.actualizados.push(s.nombre);
    } else {
      agregarFila(HOJAS.tipos_accion, COLUMNAS.tipos_accion, {
        id_tipo: siguienteId(HOJAS.tipos_accion, prefijoTipo),
        nombre: s.nombre, activo: 'SI', puntaje: s.puntaje
      });
      resultado.creados.push(s.nombre);
    }
  });

  // 3) Desactivar tipos existentes que no estén en el spec
  existentes.forEach(function(t) {
    if (specNorm[normalizarNombre(t.nombre)]) return;
    var act = String(t.activo || '').toUpperCase();
    if (act === 'FALSE' || act === 'NO' || act === '0') return; // ya inactivo
    actualizarFila(HOJAS.tipos_accion, 'id_tipo', t.id_tipo, { activo: 'FALSE' });
    resultado.desactivados.push(t.nombre);
  });

  invalidarCacheHojas([HOJAS.tipos_accion]);
  return resultado;
}

// Asegura que la hoja BonificacionesMes tenga la columna cobrada_en al final.
// Idempotente: si ya existe, no hace nada. Útil para hojas creadas antes del cambio.
function asegurarColumnaCobradaEn() {
  var sheet = getSheet(HOJAS.bonificaciones_mes);
  if (!sheet) return false;
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (headers.indexOf('cobrada_en') === -1) {
    sheet.getRange(1, headers.length + 1).setValue('cobrada_en').setFontWeight('bold');
    return true;
  }
  return false;
}

// Asegura que la hoja Pagos tenga la columna estado al final.
// Idempotente. Permite marcar pagos como ANULADO al cancelar la venta asociada.
function asegurarColumnaEstadoPagos() {
  var sheet = getSheet(HOJAS.pagos);
  if (!sheet) return false;
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (headers.indexOf('estado') === -1) {
    sheet.getRange(1, headers.length + 1).setValue('estado').setFontWeight('bold');
    return true;
  }
  return false;
}

// Asegura que la hoja Pagos tenga la columna pct_pago (después de estado).
// Idempotente. Guarda la fracción (0-1) del hito para ventas de mercado Primario,
// donde la constructora paga por % de la comisión (primera parte, punto de
// equilibrio, escritura...). Vacío en ventas secundario.
function asegurarColumnaPctPago() {
  asegurarColumnaEstadoPagos(); // garantiza el orden: ...observacion, estado, pct_pago
  var sheet = getSheet(HOJAS.pagos);
  if (!sheet) return false;
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (headers.indexOf('pct_pago') === -1) {
    sheet.getRange(1, headers.length + 1).setValue('pct_pago').setFontWeight('bold');
    return true;
  }
  return false;
}

// Construye y valida las filas de la hoja Pagos a partir del payload del formulario
// de venta. Dos modalidades:
//  - Secundario: cuotas con valor_pago (monto del inmueble); deben sumar el valor
//    base de la venta. valor_cobrado = proporción de la comisión de oficina (NETA de REDA3 si es colegaje).
//  - Primario: hitos con pct_pago (% de la comisión REDA3, 0-100); deben sumar 100%.
//    valor_cobrado = % × comisión de oficina.
// Retorna { error: '...' } o { filas: [{fecha_pago, año_pago, mes_pago, valor_cobrado, pct_pago, observacion}] }.
function construirPagosVenta_(pagosBody, datosVenta) {
  var comOficina = numVal(datosVenta.comision_oficina);
  var valorBase = numVal(datosVenta.valor_base_comision);
  var esPorPct = pagosBody.some(function(p) {
    return p.pct_pago !== undefined && p.pct_pago !== null && p.pct_pago !== '';
  });

  if (esPorPct) {
    var sumaPct = pagosBody.reduce(function(acc, p) { return acc + numVal(p.pct_pago); }, 0);
    if (Math.abs(sumaPct - 100) > 0.1) {
      return { error: 'Los % de los hitos deben sumar 100% (actual: ' + sumaPct.toFixed(1) + '%)' };
    }
    for (var iH = 0; iH < pagosBody.length; iH++) {
      if (numVal(pagosBody[iH].pct_pago) < 0) return { error: 'Los % de los hitos no pueden ser negativos' };
    }
  } else {
    var sumaPagos = pagosBody.reduce(function(acc, p) { return acc + numVal(p.valor_pago); }, 0);
    if (Math.abs(sumaPagos - valorBase) > 1) {
      return { error: 'La suma de pagos ($' + Math.round(sumaPagos).toLocaleString() + ') no cuadra con el valor base ($' + Math.round(valorBase).toLocaleString() + ')' };
    }
    for (var iP = 0; iP < pagosBody.length; iP++) {
      if (numVal(pagosBody[iP].valor_pago) < 0) return { error: 'Los pagos no pueden ser negativos' };
    }
  }

  var filas = pagosBody.map(function(pago) {
    var fechaPago = pago.fecha_pago ? new Date(pago.fecha_pago + 'T12:00:00') : null;
    var fraccion = esPorPct
      ? numVal(pago.pct_pago) / 100
      : (valorBase > 0 ? numVal(pago.valor_pago) / valorBase : 0);
    return {
      fecha_pago: pago.fecha_pago || '',
      'año_pago': fechaPago ? fechaPago.getFullYear() : '',
      mes_pago: fechaPago ? (fechaPago.getMonth() + 1) : '',
      valor_cobrado: Math.round(fraccion * comOficina),
      pct_pago: esPorPct ? fraccion : '',
      observacion: pago.observacion || '',
      // id del hito que esta fila reemplaza (lo manda el editor desde el 27-oct-2026).
      // No es columna de la hoja: agregarFila lo ignora.
      id_pago_prev: pago.id_pago ? String(pago.id_pago).trim() : ''
    };
  });
  return { filas: filas };
}

// Asegura que la hoja Arriendos tenga la columna estado_arriendo al final.
// Idempotente. Permite marcar arriendos como CANCELADO.
function asegurarColumnaEstadoArriendo() {
  var sheet = getSheet(HOJAS.arriendos);
  if (!sheet) return false;
  var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (headers.indexOf('estado_arriendo') === -1) {
    sheet.getRange(1, headers.length + 1).setValue('estado_arriendo').setFontWeight('bold');
    return true;
  }
  return false;
}

// Inserta o actualiza la fila COBRE en la hoja Bonificaciones.
// COBRE: ≥ $5.540.000 + ≥ 5 acciones → fijo $250.000 + variable (4%/5%).
// Orden: entre BRONCE y PIEDRA en la cascada.
// Ejecutar 1 vez desde el editor de Apps Script (▶ Ejecutar → setupCobre).
function setupCobre() {
  var sheet = getSheet(HOJAS.bonificaciones);
  if (!sheet) throw new Error('Hoja "' + HOJAS.bonificaciones + '" no encontrada');

  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var catIdx = headers.indexOf('categoria');
  var ordenIdx = headers.indexOf('orden');
  if (catIdx === -1) throw new Error('Columna "categoria" no encontrada en Bonificaciones');

  var datosCobre = {
    categoria: 'COBRE',
    min_comision_oficina: 5540000,
    min_acciones: 5,
    fijo: 250000,
    fijo_medio: 0,
    pct_variable_inicial: 0.04,
    pct_variable_continuidad: 0.05
  };

  // Buscar BRONCE/PIEDRA para calcular un orden intermedio, y COBRE para detectar update
  var ordenBronce = null, ordenPiedra = null, filaCobre = -1;
  for (var i = 1; i < data.length; i++) {
    var cat = String(data[i][catIdx] || '').toUpperCase();
    var orden = ordenIdx !== -1 ? Number(data[i][ordenIdx]) : null;
    if (cat === 'BRONCE') ordenBronce = orden;
    if (cat === 'PIEDRA') ordenPiedra = orden;
    if (cat === 'COBRE') filaCobre = i;
  }

  if (ordenIdx !== -1) {
    if (ordenBronce !== null && !isNaN(ordenBronce) && ordenPiedra !== null && !isNaN(ordenPiedra)) {
      datosCobre.orden = (ordenBronce + ordenPiedra) / 2;
    } else if (ordenBronce !== null && !isNaN(ordenBronce)) {
      datosCobre.orden = ordenBronce + 0.5;
    }
  }

  var resultado = { creada: false, actualizada: false, orden: datosCobre.orden };

  if (filaCobre !== -1) {
    Object.keys(datosCobre).forEach(function(key) {
      var ci = headers.indexOf(key);
      if (ci !== -1) sheet.getRange(filaCobre + 1, ci + 1).setValue(datosCobre[key]);
    });
    resultado.actualizada = true;
  } else {
    var fila = headers.map(function(h) { return datosCobre[h] !== undefined ? datosCobre[h] : ''; });
    sheet.appendRow(fila);
    resultado.creada = true;
  }

  return resultado;
}

// ===== PARTES (N clientes por rol por negocio) =====
// Valida un arreglo de partes y las escribe en la hoja Partes.
// partes = [{rol, id_cliente, participacion_pct}, ...]
// rolesRequeridos = ['arrendador','arrendatario'] | ['vendedor','comprador']
// Retorna null si ok, string de error si falla.
// Valida coherencia de referidos: si hay valor_ref > 0, debe haber nombre;
// los valores nunca pueden ser negativos. Retorna error o null.
function validarReferidos(datos) {
  var nombreCap = String(datos.referido_captador || '').trim();
  var valorCap  = numVal(datos.valor_ref_captador);
  if (valorCap < 0) return 'El valor del referido de captación no puede ser negativo';
  if (valorCap > 0 && !nombreCap) return 'Hay valor de referido en captación pero falta el nombre';

  var nombreCer = String(datos.referido_cerrador || '').trim();
  var valorCer  = numVal(datos.valor_ref_cerrador);
  if (valorCer < 0) return 'El valor del referido de cierre no puede ser negativo';
  if (valorCer > 0 && !nombreCer) return 'Hay valor de referido en cierre pero falta el nombre';
  return null;
}

// Valida el array de comisiones_asesores:
// - cada id_asesor existe en Asesores
// - punta es Captador o Cerrador
// - suma de participaciones por punta = 100% (tolerancia ±0.5%)
// - ningún asesor duplicado en la misma punta
// Retorna string con error o null si está OK.
function validarComisionesAsesores(comisiones, asesoresRef) {
  if (!comisiones || !Array.isArray(comisiones) || comisiones.length === 0) return null;
  var puntasValidas = ['Captador','Cerrador'];
  var porPunta = { Captador: [], Cerrador: [] };
  for (var i = 0; i < comisiones.length; i++) {
    var c = comisiones[i];
    if (puntasValidas.indexOf(c.punta) === -1) {
      return 'Punta inválida "' + c.punta + '" en comisiones';
    }
    if (!asesoresRef.some(function(a){ return a.id_asesor === c.id_asesor; })) {
      return 'Asesor "' + c.id_asesor + '" no existe';
    }
    porPunta[c.punta].push(c);
  }
  for (var p = 0; p < puntasValidas.length; p++) {
    var arr = porPunta[puntasValidas[p]];
    if (arr.length === 0) continue;
    var vistos = {};
    var suma = 0;
    for (var j = 0; j < arr.length; j++) {
      if (vistos[arr[j].id_asesor]) {
        return 'Asesor "' + arr[j].id_asesor + '" duplicado en punta "' + puntasValidas[p] + '"';
      }
      vistos[arr[j].id_asesor] = true;
      suma += numVal(arr[j].participacion);
    }
    if (Math.abs(suma - 100) > 0.5) {
      return 'La suma de participación en punta "' + puntasValidas[p] + '" debe ser 100% (actual: ' + suma.toFixed(2) + '%)';
    }
  }
  return null;
}

function validarYGuardarPartes(idNegocio, tipoNegocio, rolesRequeridos, partes, clientesRef, escribir) {
  if (!partes || !Array.isArray(partes) || partes.length === 0) {
    return 'Debe haber al menos un cliente por rol (' + rolesRequeridos.join(', ') + ')';
  }
  // Chequear que haya al menos 1 por rol requerido
  for (var i = 0; i < rolesRequeridos.length; i++) {
    var rol = rolesRequeridos[i];
    if (!partes.some(function(p){ return p.rol === rol; })) {
      return 'Falta al menos un cliente con rol "' + rol + '"';
    }
  }
  // Integridad referencial
  for (var j = 0; j < partes.length; j++) {
    var p = partes[j];
    if (rolesRequeridos.indexOf(p.rol) === -1) {
      return 'Rol inválido "' + p.rol + '". Permitidos: ' + rolesRequeridos.join(', ');
    }
    if (!clientesRef.some(function(c){ return String(c.id_cliente) === String(p.id_cliente); })) {
      return 'Cliente "' + p.id_cliente + '" no existe';
    }
  }
  // Suma de participacion_pct por rol = 1.0 (decimal 0-1) con tolerancia ±0.01
  for (var k = 0; k < rolesRequeridos.length; k++) {
    var r = rolesRequeridos[k];
    var suma = partes.filter(function(pp){ return pp.rol === r; })
      .reduce(function(acc, pp){ return acc + numVal(pp.participacion_pct); }, 0);
    if (Math.abs(suma - 1) > 0.005) {
      return 'La suma de participación para rol "' + r + '" debe ser 100% (actual: ' + (suma*100).toFixed(2) + '%)';
    }
  }
  // Duplicados: un mismo cliente no puede aparecer 2 veces en el mismo rol
  for (var m = 0; m < rolesRequeridos.length; m++) {
    var rr = rolesRequeridos[m];
    var vistos = {};
    var parDup = partes.filter(function(pp){ return pp.rol === rr; });
    for (var n = 0; n < parDup.length; n++) {
      var id = String(parDup[n].id_cliente);
      if (vistos[id]) return 'Cliente "' + id + '" está duplicado en rol "' + rr + '"';
      vistos[id] = true;
    }
  }
  // Conflicto entre roles: el mismo cliente no puede ser ambos lados del negocio
  // (arrendador y arrendatario, o vendedor y comprador)
  if (rolesRequeridos.length === 2) {
    var rolA = rolesRequeridos[0], rolB = rolesRequeridos[1];
    var clientesA = partes.filter(function(pp){ return pp.rol === rolA; }).map(function(pp){ return String(pp.id_cliente); });
    var clientesB = partes.filter(function(pp){ return pp.rol === rolB; }).map(function(pp){ return String(pp.id_cliente); });
    for (var q = 0; q < clientesA.length; q++) {
      if (clientesB.indexOf(clientesA[q]) !== -1) {
        return 'El cliente "' + clientesA[q] + '" no puede ser "' + rolA + '" y "' + rolB + '" al mismo tiempo';
      }
    }
  }
  // Escribir (salvo que se pida solo validar con escribir === false)
  if (escribir !== false) {
    partes.forEach(function(p) {
      var idParte = siguienteId(HOJAS.partes, 'PRT');
      agregarFila(HOJAS.partes, COLUMNAS.partes, {
        id_parte: idParte,
        id_negocio: idNegocio,
        tipo_negocio: tipoNegocio,
        rol: p.rol,
        id_cliente: p.id_cliente,
        participacion_pct: numVal(p.participacion_pct)
      });
    });
  }
  return null;
}

// Borra todas las partes de un negocio (para editar)
function borrarPartesDeNegocio(idNegocio) {
  var sheet = getSheet(HOJAS.partes);
  if (!sheet) return 0;
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return 0;
  var headers = data[0];
  var idxNeg = headers.indexOf('id_negocio');
  if (idxNeg === -1) return 0;
  var borradas = 0;
  // Recorrer de abajo hacia arriba para no desfasar índices
  for (var r = data.length - 1; r >= 1; r--) {
    if (String(data[r][idxNeg]) === String(idNegocio)) {
      sheet.deleteRow(r + 1);
      borradas++;
    }
  }
  return borradas;
}

// Índice de una columna por nombre comparando encabezados NORMALIZADOS (trim).
// data[0].indexOf() fallaba en silencio si el encabezado traía espacios sobrantes.
function indiceColumna_(headers, colNombre) {
  var objetivo = String(colNombre == null ? '' : colNombre).trim();
  for (var i = 0; i < headers.length; i++) {
    if (String(headers[i] == null ? '' : headers[i]).trim() === objetivo) return i;
  }
  return -1;
}

// Números de fila (1-based, la 1 es el encabezado) cuyo valor en colNombre coincide.
// Lanza excepción si la columna no existe: nunca "no encontré nada" en silencio.
function filasConValor_(sheet, colNombre, valor) {
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  var idx = indiceColumna_(data[0], colNombre);
  if (idx === -1) {
    throw new Error('La hoja "' + sheet.getName() + '" no tiene la columna "' + colNombre +
      '". No se modificó nada para no duplicar filas.');
  }
  var objetivo = String(valor == null ? '' : valor).trim();
  var filas = [];
  for (var r = 1; r < data.length; r++) {
    var celda = data[r][idx];
    if (String(celda == null ? '' : celda).trim() === objetivo) filas.push(r + 1);
  }
  return filas;
}

// Borra todas las filas de una hoja cuyo valor en colNombre coincide con valor.
// Genérico (usado para editar/eliminar negocios: comisiones, partes, pagos, cobros).
//
// A PRUEBA DE DUPLICADOS (29-ago-2026): antes devolvía 0 en silencio si la columna no
// existía o si deleteRow no surtía efecto, y quien llamaba seguía insertando las filas
// nuevas → el negocio quedaba con los asesores repetidos. Ahora RE-LEE para verificar que
// no quedó ninguna y, si aún quedan, LANZA EXCEPCIÓN (la edición falla con mensaje claro).
// Desde el 14-oct-2026 no usa deleteRows (ver borrarPorReescritura_).

// Quita las filas del negocio SIN deleteRows: lee el tramo desde la primera fila que casa
// hasta el final, lo reescribe sin esas filas (setValues, que escribe también en filas
// ocultas por un filtro) y limpia las n filas sobrantes del final. Es determinista: no
// depende de deleteRows, que en esta hoja falla de forma intermitente (29-ago / 14-oct-2026,
// "quedan 2 (filas 97, 98)"). Si el tramo tiene fórmulas aborta: setValues las aplastaría.
// Avisos NO fatales que una operación quiere devolverle al usuario (p. ej. "se quitó el
// filtro de la hoja"). Se vacían al entrar en doPost; editar_venta / editar_arriendo los
// suman a su `advertencia` con conAvisos_.
var AVISOS_OP_ = [];
function agregarAviso_(msg) {
  if (msg && AVISOS_OP_.indexOf(msg) === -1) AVISOS_OP_.push(msg);
}
function tomarAvisos_() {
  var a = AVISOS_OP_.slice();
  AVISOS_OP_ = [];
  return a;
}
function conAvisos_(texto) {
  return [texto || ''].concat(tomarAvisos_()).filter(function(x){ return !!x; }).join(' ');
}

// Quita el filtro básico de la hoja si lo hay. Devuelve true si quitó uno.
function quitarFiltroSiHay_(sheet) {
  var f = null;
  try { f = sheet.getFilter(); } catch (e) { f = null; }
  if (!f) return false;
  f.remove();
  SpreadsheetApp.flush();
  return true;
}

// Normaliza una celda para comparar lo que se escribió con lo que se lee después.
// Una Date a medianoche y el texto 'yyyy-MM-dd' del mismo día se consideran iguales;
// un número y su texto también (la hoja puede cambiar el tipo al escribir).
function normCelda_(v) {
  if (v === null || v === undefined || v === '') return 'S:';
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return 'S:';
    var txt = Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    return 'D:' + txt.replace(/ 00:00:00$/, '');
  }
  if (typeof v === 'number') return isFinite(v) ? 'N:' + String(v) : 'S:';
  if (typeof v === 'boolean') return 'B:' + String(v);
  var s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return 'D:' + s;
  if (/^-?\d+(\.\d+)?$/.test(s)) return 'N:' + String(Number(s));
  return 'S:' + s;
}

function borrarPorReescritura_(sheet, colNombre, objetivo) {
  // 14-oct-2026: la primera reescritura de Pagos corrió con un filtro básico activo (solo
  // mostraba VNT-051) y las filas OCULTAS quedaron con la columna fecha_pago sin actualizar
  // (corrida dos filas respecto a las demás). Por eso: (1) el filtro se quita antes de tocar
  // nada y (2) al final se relee el tramo y se compara celda a celda con lo escrito.
  if (quitarFiltroSiHay_(sheet)) {
    Logger.log('[borrarFilas] se quitó el filtro de "' + sheet.getName() + '" antes de reescribir');
    agregarAviso_('Se quitó el filtro de la hoja "' + sheet.getName() + '" para poder guardar.');
  }
  var rango = sheet.getDataRange();
  var data = rango.getValues();
  if (data.length < 2) return 0;
  var idx = indiceColumna_(data[0], colNombre);
  if (idx === -1) {
    throw new Error('La hoja "' + sheet.getName() + '" no tiene la columna "' + colNombre +
      '". No se modificó nada para no duplicar filas.');
  }
  var casa = function(fila){ return String(fila[idx] == null ? '' : fila[idx]).trim() === objetivo; };
  var r0 = -1;
  for (var r = 1; r < data.length; r++) { if (casa(data[r])) { r0 = r; break; } }
  if (r0 === -1) return 0;
  var ncol = data[0].length;
  var tramo = data.slice(r0);
  var formulas = sheet.getRange(r0 + 1, 1, tramo.length, ncol).getFormulas();
  var conFormula = formulas.some(function(f){ return f.some(function(x){ return x !== ''; }); });
  if (conFormula) {
    throw new Error('La hoja "' + sheet.getName() + '" tiene fórmulas en las filas del negocio o debajo; ' +
      'no se borró nada para no dañarlas.');
  }
  var quedan = tramo.filter(function(f){ return !casa(f); });
  var n = tramo.length - quedan.length;
  // Una sola escritura del tramo completo: las filas que quedan y, debajo, n filas en blanco.
  var esperado = quedan.slice();
  for (var b = 0; b < n; b++) {
    var blanco = [];
    for (var c0 = 0; c0 < ncol; c0++) blanco.push('');
    esperado.push(blanco);
  }
  sheet.getRange(r0 + 1, 1, tramo.length, ncol).setValues(esperado);
  if (n) sheet.getRange(r0 + 1 + quedan.length, 1, n, ncol).clearContent();
  SpreadsheetApp.flush();
  // Verificación: lo leído debe ser exactamente lo escrito, en TODAS las columnas.
  var leido = sheet.getRange(r0 + 1, 1, tramo.length, ncol).getValues();
  var difs = [];
  for (var rv = 0; rv < esperado.length && difs.length < 5; rv++) {
    for (var cv = 0; cv < ncol && difs.length < 5; cv++) {
      if (normCelda_(leido[rv][cv]) !== normCelda_(esperado[rv][cv])) {
        difs.push('fila ' + (r0 + 1 + rv) + ', columna "' + data[0][cv] + '": esperado "' +
          esperado[rv][cv] + '", leído "' + leido[rv][cv] + '"');
      }
    }
  }
  if (difs.length) {
    throw new Error('Verificación de reescritura fallida en "' + sheet.getName() + '" (' +
      difs.join('; ') + '). La hoja NO quedó como se esperaba; revisa el historial de versiones.');
  }
  return n;
}

function borrarFilasPorColumna_(nombreHoja, colNombre, valor) {
  var objetivo = String(valor == null ? '' : valor).trim();
  var borradas = 0;
  var traza = [];
  // Ya no se usa deleteRows (fallaba de forma intermitente y no se pudo explicar): se
  // reescribe el tramo afectado. Un segundo intento solo por si la re-lectura aún ve filas.
  for (var intento = 0; intento < 2; intento++) {
    var sheet = getSheet(nombreHoja);
    if (!sheet) throw new Error('Hoja "' + nombreHoja + '" no encontrada');
    var filas = filasConValor_(sheet, colNombre, valor);
    if (!filas.length) { traza.push('#' + intento + ' sin filas'); break; }
    var n = borrarPorReescritura_(sheet, colNombre, objetivo);
    borradas += n;
    traza.push('#' + intento + ' filas=[' + filas.join(',') + '] reescritas, quitadas=' + n);
  }
  var quedan = filasConValor_(getSheet(nombreHoja), colNombre, valor);
  Logger.log('[borrarFilas] ' + nombreHoja + ' ' + colNombre + '="' + objetivo + '" borradas=' +
    borradas + ' quedan=' + quedan.length + ' | ' + traza.join(' | '));
  if (quedan.length) {
    throw new Error('No se pudieron borrar todas las filas de "' + nombreHoja + '" con ' +
      colNombre + '="' + valor + '": quedan ' + quedan.length + ' (filas ' + quedan.join(', ') +
      '). No se insertó nada nuevo para no duplicar. Reintenta el guardado.');
  }
  return borradas;
}

// RESPALDO de un negocio antes de editarlo. Editar borra partes/comisiones/pagos de varias
// hojas y luego escribe: si algo lanza excepción a mitad (14-oct-2026: el borrado de Pagos de
// VNT-051 falló DESPUÉS de borrar sus Partes y Comisiones → la venta quedó sin asesores), hay
// que devolver todo a como estaba. specs: [{hoja, col, valor, enSitio}]; enSitio = la fila
// cabecera (Ventas/Arriendos), que se restaura en su misma posición en vez de re-agregarse.
function respaldarNegocio_(specs) {
  return specs.map(function(s){
    var sheet = getSheet(s.hoja);
    var filas = filasConValor_(sheet, s.col, s.valor);
    var ncol = sheet.getLastColumn();
    var valores = filas.map(function(f){ return sheet.getRange(f, 1, 1, ncol).getValues()[0]; });
    return { hoja: s.hoja, col: s.col, valor: s.valor, enSitio: !!s.enSitio, filas: valores };
  });
}

// Devuelve las hojas al respaldo. Nunca lanza: junta los fallos y los devuelve como texto
// (vacío si todo quedó restaurado) para sumarlos al mensaje de error original.
function restaurarNegocio_(respaldos) {
  var fallos = [];
  respaldos.forEach(function(r){
    try {
      var sheet = getSheet(r.hoja);
      var ncol = sheet.getLastColumn();
      var pad = function(fila){ var f = fila.slice(0, ncol); while (f.length < ncol) f.push(''); return f; };
      if (r.enSitio) {
        var pos = filasConValor_(sheet, r.col, r.valor);
        if (pos.length === 1 && r.filas.length === 1) sheet.getRange(pos[0], 1, 1, ncol).setValues([pad(r.filas[0])]);
        return;
      }
      borrarFilasPorColumna_(r.hoja, r.col, r.valor);
      if (r.filas.length) {
        sheet = getSheet(r.hoja);
        sheet.getRange(sheet.getLastRow() + 1, 1, r.filas.length, ncol).setValues(r.filas.map(pad));
      }
    } catch (e) {
      fallos.push(r.hoja + ': ' + e.message);
    }
  });
  SpreadsheetApp.flush();
  Logger.log('[restaurarNegocio] ' + respaldos.map(function(r){ return r.hoja + '=' + r.filas.length; }).join(' ') +
    (fallos.length ? ' FALLOS: ' + fallos.join(' | ') : ' OK'));
  return fallos.join(' | ');
}

// Ejecuta fn() (los borrados + escrituras de una edición). Si lanza, restaura el respaldo y
// relanza con un mensaje que dice si el negocio quedó como estaba o no.
function conRespaldo_(specs, fn) {
  var resp = respaldarNegocio_(specs);
  try {
    return fn();
  } catch (e) {
    var fallo = restaurarNegocio_(resp);
    invalidarCacheHojas(specs.map(function(s){ return s.hoja; }));
    throw new Error(e.message + (fallo
      ? ' ¡OJO! No se pudo restaurar del todo el negocio (' + fallo + '). Revisa la hoja o el historial de versiones.'
      : ' El negocio se restauró tal como estaba; no se perdió nada.'));
  }
}

// Borra una lista de números de fila (1-based) de una hoja, de abajo hacia arriba y por
// bloques contiguos. Devuelve cuántas borró.
function borrarFilasNumeradas_(sheet, filas) {
  if (!filas || !filas.length) return 0;
  var orden = filas.slice().sort(function(a, b){ return b - a; });
  var borradas = 0, i = 0;
  while (i < orden.length) {
    var fin = orden[i], n = 1;
    while (i + n < orden.length && orden[i + n] === fin - n) n++;
    sheet.deleteRows(fin - n + 1, n);
    borradas += n;
    i += n;
  }
  SpreadsheetApp.flush();
  return borradas;
}

// Reemplaza TODAS las filas de un negocio en una hoja: borra (verificando) y vuelve a
// insertar. Al terminar comprueba que queden EXACTAMENTE las filas nuevas; si no, lanza
// excepción. Es el único camino permitido para la regla "editar = sobreescribe".
// preparar(fila, i) es opcional: se llama justo antes de insertar cada fila (para
// asignar ids secuenciales, que deben calcularse fila por fila).
// Inserta las filas nuevas de un negocio y verifica que queden exactamente esas.
//
// Es SOLO la inserción a propósito: editar_arriendo / editar_venta hacen TODOS los borrados
// primero y todas las escrituras después (ver la nota de fases allí). La versión anterior
// juntaba borrar+insertar en un solo paso, y como el borrado de Comisiones falla de forma
// intermitente, la edición abortaba a mitad dejando el negocio con la cabecera y las partes
// nuevas pero las comisiones y los cobros viejos. No volver a juntar las dos mitades.
function insertarFilasDeNegocio_(nombreHoja, colNombre, valor, filas, columnas, preparar) {
  var nuevas = filas || [];
  nuevas.forEach(function(fila, i){
    if (preparar) preparar(fila, i);
    agregarFila(nombreHoja, columnas, fila);
  });
  if (nuevas.length) SpreadsheetApp.flush();
  var quedan = filasConValor_(getSheet(nombreHoja), colNombre, valor).length;
  if (quedan !== nuevas.length) {
    throw new Error('Verificación fallida en "' + nombreHoja + '" para ' + colNombre + '="' +
      valor + '": se esperaban ' + nuevas.length + ' fila(s) y quedaron ' + quedan + '.');
  }
  Logger.log('[insertarFilas] ' + nombreHoja + ' ' + colNombre + '=' + valor +
    ' insertadas=' + nuevas.length);
  return { borradas: 0, insertadas: nuevas.length };
}

// Comprueba cuántas filas tiene un negocio en una hoja y lanza excepción si no son las
// esperadas (se usa tras escribir partes, que se insertan dentro de validarYGuardarPartes).
function verificarFilasDeNegocio_(nombreHoja, colNombre, valor, esperadas) {
  var quedan = filasConValor_(getSheet(nombreHoja), colNombre, valor).length;
  if (quedan !== esperadas) {
    throw new Error('Verificación fallida en "' + nombreHoja + '" para ' + colNombre + '="' +
      valor + '": se esperaban ' + esperadas + ' fila(s) y quedaron ' + quedan + '.');
  }
  return quedan;
}

// Filas de la hoja Comisiones a partir del payload del formulario, SIN duplicados por
// (id_asesor, punta): si el cliente manda dos veces la misma punta, gana la última.
function filasComisiones_(idNegocio, comisiones) {
  var filas = [], indice = {};
  (comisiones || []).forEach(function(com){
    var clave = String(com.id_asesor) + '|' + String(com.punta);
    var fila = {
      id_asesor: com.id_asesor,
      id_negocio: idNegocio,
      valor_comision: com.valor_comision,
      punta: com.punta,
      participacion: (numVal(com.participacion) || 100) / 100,
      estado: 'ACTIVA'
    };
    if (indice[clave] !== undefined) filas[indice[clave]] = fila;
    else { indice[clave] = filas.length; filas.push(fila); }
  });
  return filas;
}

// Periodos {ano, mes} en que la comisión de un negocio impacta una bonificación:
//   arriendo → el mes del arriendo
//   venta    → el mes_pago de cada pago (o el mes de la venta si no tiene pagos)
function periodosFinancierosNegocio_(idNegocio, tipoNegocio) {
  var periodos = [];
  if (tipoNegocio === 'arriendo') {
    var arr = leerHoja(HOJAS.arriendos).find(function(a){ return String(a.id_arriendo) === String(idNegocio); });
    if (arr) periodos.push({ ano: parseInt(arr['año'], 10) || 0, mes: parseInt(arr.mes, 10) || 0 });
  } else {
    var vnt = leerHoja(HOJAS.ventas).find(function(v){ return String(v.id_venta) === String(idNegocio); });
    var pagosV = leerHoja(HOJAS.pagos).filter(function(p){ return String(p.id_venta) === String(idNegocio); });
    if (pagosV.length) {
      pagosV.forEach(function(p){
        periodos.push({ ano: parseInt(p['año_pago'] || p['ano_pago'], 10) || 0, mes: parseInt(p.mes_pago, 10) || 0 });
      });
    } else if (vnt) {
      periodos.push({ ano: parseInt(vnt['año'], 10) || 0, mes: parseInt(vnt.mes, 10) || 0 });
    }
  }
  return periodos;
}

// True si algún asesor del negocio YA cobró su bonificación en un periodo que el negocio
// impacta. En ese caso, editar o borrar el negocio desincronizaría una cuenta de cobro ya
// emitida → no se permite borrado real; se debe cancelar (soft) dejando rastro de auditoría.
// (Lo usan editar_arriendo y eliminar_negocio. editar_venta NO: allí solo se congelan los
// hitos de meses liquidados, ver validarEdicionVentaLiquidada_.)
function negocioBloqueadoPorCobro_(idNegocio, tipoNegocio) {
  var comis = leerHoja(HOJAS.comisiones).filter(function(c){ return String(c.id_negocio) === String(idNegocio); });
  if (!comis.length) return false;
  var asesoresNeg = {};
  comis.forEach(function(c){ asesoresNeg[c.id_asesor] = true; });
  var periodos = periodosFinancierosNegocio_(idNegocio, tipoNegocio);
  if (!periodos.length) return false;
  var bonos = leerHoja(HOJAS.bonificaciones_mes).filter(function(b){ return b.cobrada_en; });
  return bonos.some(function(b){
    if (!asesoresNeg[b.id_asesor]) return false;
    var ba = parseInt(b['año'], 10) || 0, bm = parseInt(b.mes, 10) || 0;
    return periodos.some(function(p){ return p.ano === ba && p.mes === bm; });
  });
}

// Set {"año|mes": true} de los meses en que alguno de esos asesores ya cobró su bonificación.
function periodosCobradosAsesores_(idsAsesores) {
  var set = {};
  leerHoja(HOJAS.bonificaciones_mes).forEach(function(b){
    if (!b.cobrada_en || !idsAsesores[b.id_asesor]) return;
    set[(parseInt(b['año'], 10) || 0) + '|' + (parseInt(b.mes, 10) || 0)] = true;
  });
  return set;
}

// "año|mes" de un hito; sirve igual para pagos leídos de la hoja y para filas nuevas.
function periodoPago_(p) {
  return (parseInt(p['año_pago'] || p['ano_pago'], 10) || 0) + '|' + (parseInt(p.mes_pago, 10) || 0);
}
var MESES_CORTOS_ = ['','ene','feb','mar','abr','may','jun','jul','ago','sep','oct','nov','dic'];
function nombreHitoPago_(p) {
  return MESES_CORTOS_[parseInt(p.mes_pago, 10) || 0] + '-' + (parseInt(p['año_pago'] || p['ano_pago'], 10) || '') +
    ' ($' + Math.round(numVal(p.valor_cobrado)).toLocaleString() + ')';
}

// Empareja los hitos que YA tiene la venta con las filas nuevas del formulario.
//   modo 'id':       alguna fila nueva trae id_pago_prev que existe → se empareja por id.
//   modo 'posicion': cliente viejo sin ids → hito i ↔ fila i (como antes del 27-oct-2026).
// Devuelve { modo, prevDe: [hito previo o null, por fila nueva], quitados: [hitos previos sin pareja] }.
function emparejarPagosPrev_(pagosPrev, filasNuevas) {
  var prev = pagosPrev || [], nuevas = filasNuevas || [];
  var porId = {};
  prev.forEach(function(p){ porId[String(p.id_pago || '').trim()] = p; });
  var conId = nuevas.some(function(f){ return f.id_pago_prev && porId[f.id_pago_prev]; });
  var prevDe = [], usados = {};
  if (conId) {
    nuevas.forEach(function(f){
      var id = String(f.id_pago_prev || '').trim();
      if (id && porId[id] && !usados[id]) { usados[id] = true; prevDe.push(porId[id]); }
      else prevDe.push(null);
    });
  } else {
    nuevas.forEach(function(f, i){
      var p = prev[i] || null;
      if (p) usados[String(p.id_pago || '').trim()] = true;
      prevDe.push(p);
    });
  }
  var quitados = prev.filter(function(p){ return !usados[String(p.id_pago || '').trim()]; });
  return { modo: conId ? 'id' : 'posicion', prevDe: prevDe, quitados: quitados };
}

// Un hito cuya comisión ya se pagó a los asesores no se puede quitar ni cambiar de mes o de
// valor (solo la observación, o el día dentro del mismo mes). Devuelve '' si todo está bien.
function validarHitosPagados_(pagosPrev, filasNuevas, emp) {
  var vivoPagado = function(p){
    return !!p && comisionPagada_(p) && String(p.estado || '').toUpperCase() !== 'ANULADO';
  };
  var ayuda = ' Si el comprador pagó solo una parte, deja ese hito como está, edita el hito pendiente y agrega una cuota nueva para el saldo.';
  if (emp.modo === 'posicion') {
    ayuda += ' (Si insertaste o moviste cuotas, pulsa Ctrl+F5 para cargar la versión nueva de la página y vuelve a intentarlo.)';
  }
  for (var i = 0; i < emp.quitados.length; i++) {
    if (vivoPagado(emp.quitados[i])) {
      return 'El hito de ' + nombreHitoPago_(emp.quitados[i]) + ' ya tiene la comisión pagada: no se puede eliminar.' + ayuda;
    }
  }
  for (var j = 0; j < (filasNuevas || []).length; j++) {
    var prev = emp.prevDe[j];
    if (!vivoPagado(prev)) continue;
    var f = filasNuevas[j];
    if (periodoPago_(f) !== periodoPago_(prev) || Math.abs(numVal(f.valor_cobrado) - numVal(prev.valor_cobrado)) > 1) {
      return 'El hito de ' + nombreHitoPago_(prev) + ' ya tiene la comisión pagada: no se puede cambiar su mes ni su valor (solo la observación o el día dentro del mismo mes).' + ayuda;
    }
  }
  return '';
}

// Editar una venta cuyos hitos caen (algunos) en meses ya liquidados: se permite siempre que
// lo que aportó cada hito liquidado a cada asesor quede idéntico
// (valor_comision × valor_cobrado / comision_oficina, en su mes_pago). Es decir:
//   - misma comisión de oficina y misma comisión por asesor,
//   - cada hito liquidado sigue existiendo con el mismo mes/año y valor_cobrado,
//   - ningún otro hito cae en un mes liquidado.
// Devuelve '' si es válido o el mensaje de error.
function validarEdicionVentaLiquidada_(idVenta, vntActual, pagosPrev, filasPagosNuevas, comOfNueva, filasComNuevas) {
  // Sin repetir por (id_asesor, punta), igual que filasComisiones_: una hoja con comisiones
  // duplicadas no debe leerse como "la comisión del asesor cambió".
  var comPrev = {};
  leerHoja(HOJAS.comisiones).forEach(function(c){
    if (String(c.id_negocio) === String(idVenta)) comPrev[String(c.id_asesor) + '|' + String(c.punta)] = c;
  });
  var porAsesorPrev = {}, porAsesorNuevo = {}, asesores = {};
  Object.keys(comPrev).forEach(function(k){
    var c = comPrev[k];
    asesores[c.id_asesor] = true;
    porAsesorPrev[c.id_asesor] = (porAsesorPrev[c.id_asesor] || 0) + numVal(c.valor_comision);
  });
  (filasComNuevas || []).forEach(function(c){
    asesores[c.id_asesor] = true;
    porAsesorNuevo[c.id_asesor] = (porAsesorNuevo[c.id_asesor] || 0) + numVal(c.valor_comision);
  });
  var cobrados = periodosCobradosAsesores_(asesores);
  var periodo = periodoPago_;
  var bloqueados = pagosPrev.filter(function(p){
    return String(p.estado || '').toUpperCase() !== 'ANULADO' && cobrados[periodo(p)];
  });
  if (!bloqueados.length) return '';

  var nombreHito = nombreHitoPago_;

  if (Math.abs(numVal(comOfNueva) - numVal(vntActual.comision_oficina)) > 1) {
    return 'Esta venta tiene hitos en meses ya liquidados: no se puede cambiar el valor base, el % ni el colegaje. Solo puedes editar los hitos de meses no liquidados.';
  }
  var cambioCom = Object.keys(asesores).some(function(id){
    return Math.abs((porAsesorPrev[id] || 0) - (porAsesorNuevo[id] || 0)) > 1;
  });
  if (cambioCom) {
    return 'Esta venta tiene hitos en meses ya liquidados: no se pueden cambiar los asesores ni sus comisiones/participaciones. Solo puedes editar los hitos de meses no liquidados.';
  }

  var usadas = {};
  for (var i = 0; i < bloqueados.length; i++) {
    var b = bloqueados[i];
    var idx = -1;
    for (var j = 0; j < filasPagosNuevas.length; j++) {
      var f = filasPagosNuevas[j];
      if (usadas[j]) continue;
      if (periodo(f) === periodo(b) && Math.abs(numVal(f.valor_cobrado) - numVal(b.valor_cobrado)) <= 1) { idx = j; break; }
    }
    if (idx === -1) {
      return 'El hito de ' + nombreHito(b) + ' ya está en una bonificación cobrada: no se puede cambiar su fecha ni su %/valor. Solo puedes editar los hitos de meses no liquidados.';
    }
    usadas[idx] = true;
  }
  for (var k = 0; k < filasPagosNuevas.length; k++) {
    if (!usadas[k] && cobrados[periodo(filasPagosNuevas[k])]) {
      return 'No se puede poner un hito en ' + nombreHito(filasPagosNuevas[k]) + ': ese mes ya fue liquidado. Usa un mes no liquidado.';
    }
  }
  return '';
}

// Agrega una fila a una hoja. Se construye por los ENCABEZADOS FÍSICOS de la hoja
// (no por el array `columnas`): así una columna nueva o un orden distinto en el
// Sheet nunca corre los valores en silencio. `columnas` se conserva como respaldo
// si la hoja no tiene encabezados aún.
function agregarFila(nombreHoja, columnas, datos) {
  const sheet = getSheet(nombreHoja);
  if (!sheet) throw new Error('Hoja "' + nombreHoja + '" no encontrada');
  var headers = [];
  if (sheet.getLastColumn() > 0) {
    headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
      .map(function(h){ return String(h == null ? '' : h).trim(); });
  }
  var base = headers.some(function(h){ return h !== ''; }) ? headers : columnas;
  const fila = base.map(col => (col !== '' && datos[col] !== undefined) ? datos[col] : '');
  sheet.appendRow(fila);
}

// Asegura (idempotente) que la hoja tenga las columnas indicadas, agregándolas al
// final en el orden dado. Devuelve cuántas creó.
function asegurarColumnas_(nombreHoja, columnas) {
  var sheet = getSheet(nombreHoja);
  if (!sheet) return 0;
  var creadas = 0;
  columnas.forEach(function(col) {
    var last = sheet.getLastColumn();
    var headers = last > 0 ? sheet.getRange(1, 1, 1, last).getValues()[0].map(function(h){ return String(h || '').trim(); }) : [];
    if (headers.indexOf(col) === -1) {
      sheet.getRange(1, headers.length + 1).setValue(col).setFontWeight('bold');
      creadas++;
    }
  });
  return creadas;
}
// EJECUTAR UNA VEZ DESDE EL EDITOR DE APPS SCRIPT (menú Ejecutar) tras pegar esta
// versión: crea las columnas nuevas de colegaje y captación en Arriendos, Ventas,
// Inmuebles y Acciones, y limpia el caché de hojas. Sin guion bajo al final para que
// aparezca en el desplegable (Apps Script oculta las funciones terminadas en "_").
// Es idempotente: se puede ejecutar las veces que se quiera. Las acciones que
// escriben también la invocan solas, así que olvidarla no rompe nada.
function prepararColumnasNuevas() {
  asegurarColumnasColegaje_();
  asegurarColumnasCaptacion_();
  asegurarColumnasPagado_();
  limpiarCacheCatalogos();
  var chequeo = [
    [HOJAS.arriendos, ['bono_captacion_pct', 'modalidad', 'tipo_colega', 'nombre_colega', 'pct_colega', 'comision_bruta', 'pagado', 'fecha_pagado', 'pagado_por']],
    [HOJAS.ventas, ['modalidad', 'tipo_colega', 'nombre_colega', 'pct_colega', 'comision_bruta', 'pagado', 'fecha_pagado', 'pagado_por']],
    [HOJAS.pagos, ['comision_pagada', 'fecha_comision_pagada', 'comision_pagada_por']],
    [HOJAS.inmuebles, ['fecha_captacion', 'id_asesor_captador', 'id_accion_captacion']],
    [HOJAS.acciones, ['id_inmueble']]
  ];
  var faltan = [];
  chequeo.forEach(function(par) {
    var sheet = getSheet(par[0]);
    var headers = sheet ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(function(h){ return String(h || '').trim(); }) : [];
    par[1].forEach(function(c) { if (headers.indexOf(c) === -1) faltan.push(par[0] + '.' + c); });
  });
  var msg = faltan.length ? 'FALTAN columnas: ' + faltan.join(', ') : 'OK: todas las columnas nuevas existen y el caché quedó limpio.';
  Logger.log(msg);
  return msg;
}

// ===== REPARAR DUPLICADOS Y HUÉRFANAS (ejecutar a mano desde el editor de GAS) =====
// Limpia el destrozo que dejó el borrado silencioso de borrarFilasPorColumna_ antes del
// 29-ago-2026: comisiones/pagos repetidos por ediciones que no borraron las filas viejas,
// y filas hijas de negocios que ya no existen.
//
//   repararDuplicados()      → SOLO INFORMA (no toca nada). Mira el Registro de ejecución.
//   repararDuplicados(true)  → aplica los borrados.
//
// En duplicados se conserva SIEMPRE la ÚLTIMA fila (la de la edición más reciente).
function repararDuplicados(aplicar) {
  var soloInforme = aplicar !== true;
  var lineas = ['=== REPARAR DUPLICADOS === modo: ' + (soloInforme ? 'INFORME (no se borra nada)' : 'APLICAR')];

  var negocios = {};
  leerHoja(HOJAS.arriendos).forEach(function(a){ negocios[String(a.id_arriendo).trim()] = true; });
  leerHoja(HOJAS.ventas).forEach(function(v){ negocios[String(v.id_venta).trim()] = true; });
  var ventas = {};
  leerHoja(HOJAS.ventas).forEach(function(v){ ventas[String(v.id_venta).trim()] = true; });
  var arriendos = {};
  leerHoja(HOJAS.arriendos).forEach(function(a){ arriendos[String(a.id_arriendo).trim()] = true; });

  // Recorre una hoja devolviendo {fila, obj} por cada fila con datos.
  function filasDe_(nombreHoja) {
    var sheet = getSheet(nombreHoja);
    if (!sheet) return { sheet: null, filas: [] };
    var data = sheet.getDataRange().getValues();
    if (data.length < 2) return { sheet: sheet, filas: [] };
    var headers = data[0].map(function(h){ return String(h == null ? '' : h).trim(); });
    var filas = [];
    for (var r = 1; r < data.length; r++) {
      var vacia = data[r].every(function(c){ return c === '' || c === null || c === undefined; });
      if (vacia) continue;
      var obj = {};
      headers.forEach(function(h, i){ obj[h] = data[r][i]; });
      filas.push({ fila: r + 1, obj: obj });
    }
    return { sheet: sheet, filas: filas };
  }
  var val_ = function(v){ return String(v == null ? '' : v).trim(); };

  // 1) Comisiones duplicadas por (id_negocio, id_asesor, punta) — se deja la última
  var com = filasDe_(HOJAS.comisiones);
  var vistasCom = {}, dupCom = [];
  for (var i = com.filas.length - 1; i >= 0; i--) {
    var o = com.filas[i].obj;
    var k = val_(o.id_negocio) + '|' + val_(o.id_asesor) + '|' + val_(o.punta);
    if (vistasCom[k]) dupCom.push(com.filas[i]);
    else vistasCom[k] = true;
  }
  lineas.push('Comisiones duplicadas: ' + dupCom.length);
  dupCom.slice(0, 60).forEach(function(f){
    lineas.push('   fila ' + f.fila + ': ' + val_(f.obj.id_negocio) + ' / ' + val_(f.obj.id_asesor) +
      ' / ' + val_(f.obj.punta) + ' / ' + val_(f.obj.valor_comision));
  });

  // 2) Comisiones huérfanas (el negocio ya no existe)
  var huerCom = com.filas.filter(function(f){ return val_(f.obj.id_negocio) && !negocios[val_(f.obj.id_negocio)]; });
  lineas.push('Comisiones huérfanas: ' + huerCom.length +
    (huerCom.length ? ' (' + huerCom.slice(0, 20).map(function(f){ return val_(f.obj.id_negocio); }).join(', ') + ')' : ''));

  // 3) Pagos duplicados por (id_venta, mes_pago, año_pago, valor_cobrado) y huérfanos
  var pag = filasDe_(HOJAS.pagos);
  var vistasPag = {}, dupPag = [];
  for (var j = pag.filas.length - 1; j >= 0; j--) {
    var p = pag.filas[j].obj;
    var kp = val_(p.id_venta) + '|' + val_(p.mes_pago) + '|' + val_(p['año_pago']) + '|' + val_(p.valor_cobrado);
    if (vistasPag[kp]) dupPag.push(pag.filas[j]);
    else vistasPag[kp] = true;
  }
  var huerPag = pag.filas.filter(function(f){ return val_(f.obj.id_venta) && !ventas[val_(f.obj.id_venta)]; });
  lineas.push('Pagos duplicados: ' + dupPag.length + ' · huérfanos: ' + huerPag.length +
    (huerPag.length ? ' (' + huerPag.slice(0, 20).map(function(f){ return val_(f.obj.id_pago); }).join(', ') + ')' : ''));

  // 4) Partes y cobros huérfanos
  var par = filasDe_(HOJAS.partes);
  var huerPar = par.filas.filter(function(f){ return val_(f.obj.id_negocio) && !negocios[val_(f.obj.id_negocio)]; });
  var cob = filasDe_(HOJAS.cobros_arriendo);
  var huerCob = cob.filas.filter(function(f){ return val_(f.obj.id_arriendo) && !arriendos[val_(f.obj.id_arriendo)]; });
  lineas.push('Partes huérfanas: ' + huerPar.length + ' · Cobros huérfanos: ' + huerCob.length);

  var total = dupCom.length + huerCom.length + dupPag.length + huerPag.length + huerPar.length + huerCob.length;
  if (soloInforme) {
    lineas.push('TOTAL a borrar: ' + total + '. Nada se modificó. Ejecuta repararDuplicados(true) para aplicar.');
  } else if (total === 0) {
    lineas.push('Nada que reparar.');
  } else {
    var nums = function(arr){ return arr.map(function(f){ return f.fila; }); };
    var bc = borrarFilasNumeradas_(com.sheet, nums(dupCom).concat(nums(huerCom)));
    var bp = borrarFilasNumeradas_(pag.sheet, nums(dupPag).concat(nums(huerPag)));
    var bpa = borrarFilasNumeradas_(par.sheet, nums(huerPar));
    var bco = borrarFilasNumeradas_(cob.sheet, nums(huerCob));
    invalidarCacheHojas([HOJAS.comisiones, HOJAS.pagos, HOJAS.partes, HOJAS.cobros_arriendo]);
    lineas.push('APLICADO → Comisiones: ' + bc + ' · Pagos: ' + bp + ' · Partes: ' + bpa + ' · Cobros: ' + bco);
  }

  var msg = lineas.join('\n');
  Logger.log(msg);
  return msg;
}

// ===== DIAGNÓSTICO: ¿por qué deleteRows no surte efecto? =====
// Solo LECTURA: no borra ni escribe nada. Responde a la pregunta abierta desde el 29-ago,
// cuando se documentó que borrarFilasPorColumna_ fallaba "en silencio e intermitente" sobre
// la hoja Comisiones. El sospechoso principal es el filtro básico que sigue activo sobre esa
// hoja (aplicado justo sobre id_negocio, con la mayoría de filas ocultas y un rango congelado
// que ya no cubre las filas nuevas). Esta función lo confirma o lo descarta con datos.
function diagnosticarBorrado(idNegocio, nombreHoja, colNombre) {
  var hoja = nombreHoja || HOJAS.comisiones;
  var col  = colNombre || 'id_negocio';
  var objetivo = String(idNegocio == null ? '' : idNegocio).trim();
  var L = ['=== DIAGNÓSTICO DE BORRADO ===',
           'hoja: ' + hoja + ' · columna: ' + col + ' · valor: "' + objetivo + '"'];

  var sheet = getSheet(hoja);
  if (!sheet) { var m0 = L.concat('!! La hoja no existe').join('\n'); Logger.log(m0); return m0; }

  // --- 1. Dimensiones: si getDataRange y getLastRow discrepan, ahí hay algo raro ---
  var rango = sheet.getDataRange();
  L.push('');
  L.push('--- DIMENSIONES ---');
  L.push('getMaxRows=' + sheet.getMaxRows() + '  getLastRow=' + sheet.getLastRow() +
         '  getMaxColumns=' + sheet.getMaxColumns() + '  getLastColumn=' + sheet.getLastColumn());
  L.push('getDataRange=' + rango.getA1Notation() +
         ' (' + rango.getNumRows() + ' filas x ' + rango.getNumColumns() + ' cols)');

  // --- 2. EL FILTRO: aquí se confirma o se cae la hipótesis principal ---
  L.push('');
  L.push('--- FILTRO ---');
  var filtro = null;
  try { filtro = sheet.getFilter(); } catch (eF) { L.push('getFilter() lanzó: ' + eF.message); }
  if (!filtro) {
    L.push('SIN filtro en la hoja. (Descarta la hipótesis del filtro.)');
  } else {
    var rf = filtro.getRange();
    L.push('!! HAY FILTRO. Rango = ' + rf.getA1Notation() +
           ' (hasta la fila ' + rf.getLastRow() + ')');
    if (rf.getLastRow() < sheet.getLastRow()) {
      L.push('!! RANGO DESFASADO: el filtro llega a la fila ' + rf.getLastRow() +
             ' pero la hoja tiene ' + sheet.getLastRow() +
             '. Las filas nuevas quedan FUERA del filtro.');
    }
    for (var c = 1; c <= sheet.getLastColumn(); c++) {
      var crit = null;
      try { crit = filtro.getColumnFilterCriteria(c); } catch (eC) {}
      if (!crit) continue;
      var nombreCol = String(sheet.getRange(1, c, 1, 1).getValue() || '').trim();
      var ocultos = [];
      try { ocultos = crit.getHiddenValues() || []; } catch (eH) {}
      var visibles = [];
      try { visibles = crit.getVisibleValues() || []; } catch (eV) {}
      L.push('  criterio en col ' + c + ' ("' + nombreCol + '"): ' +
             ocultos.length + ' valores ocultos, ' + visibles.length + ' visibles');
      if (nombreCol === col) {
        L.push('  !! EL FILTRO ACTÚA SOBRE LA MISMA COLUMNA QUE EL BORRADO (' + col + ')');
      }
    }
  }

  // --- 3. Rangos protegidos ---
  L.push('');
  L.push('--- PROTECCIONES ---');
  try {
    var prot = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE) || [];
    L.push(prot.length + ' rango(s) protegido(s)');
    prot.forEach(function(p){ L.push('  ' + p.getRange().getA1Notation() + ' — ' + p.getDescription()); });
  } catch (eP) { L.push('no se pudieron leer: ' + eP.message); }

  // --- 4. Las filas que casan, con los bytes a la vista ---
  L.push('');
  L.push('--- FILAS QUE CASAN CON "' + objetivo + '" ---');
  var filas = filasConValor_(sheet, col, objetivo);
  if (!filas.length) {
    L.push('ninguna (el negocio no tiene filas en esta hoja)');
  } else {
    var datos = rango.getValues();
    filas.forEach(function(f){
      var oculta = '';
      try { oculta = sheet.isRowHiddenByFilter(f) ? '  [OCULTA POR EL FILTRO]' : ''; } catch (eO) {}
      L.push('  fila ' + f + ': ' + JSON.stringify(datos[f - 1]) + oculta);
    });
    // Bloques contiguos que borrarFilasPorColumna_ calcularía — SIN borrarlos.
    var orden = filas.slice().sort(function(a, b){ return b - a; });
    var bloques = [], i = 0;
    while (i < orden.length) {
      var fin = orden[i], n = 1;
      while (i + n < orden.length && orden[i + n] === fin - n) n++;
      bloques.push('deleteRows(' + (fin - n + 1) + ', ' + n + ')');
      i += n;
    }
    L.push('  bloques que se borrarían: ' + bloques.join('  '));
  }

  // --- 5. Cuántas filas de la hoja están ocultas ahora mismo ---
  L.push('');
  L.push('--- FILAS OCULTAS ---');
  try {
    var ocultasN = 0, ultima = sheet.getLastRow();
    if (ultima > 300) {
      // isRowHiddenByFilter es una llamada por fila: en hojas grandes agota los 6 minutos.
      L.push('hoja de ' + ultima + ' filas: no se cuentan las ocultas (sería demasiado lento)');
    } else {
      for (var r = 1; r <= ultima; r++) if (sheet.isRowHiddenByFilter(r)) ocultasN++;
      L.push(ocultasN + ' de ' + ultima + ' filas ocultas por el filtro');
    }
  } catch (eR) { L.push('no se pudo calcular: ' + eR.message); }

  var msg = L.join('\n');
  Logger.log(msg);
  return msg;
}

// ===== ATAJOS PARA EL MENÚ "Ejecutar" DEL EDITOR =====
// El desplegable de Ejecutar no permite pasar argumentos, así que aquí quedan las
// cuatro acciones listas para elegir y darle ▶. El resultado sale en "Registro de
// ejecución" (Ver → Registro, o el panel de abajo).
//
//   1) verReparacionDuplicados            -> informe, NO toca nada
//   2) aplicarReparacionDuplicados        -> borra duplicados y filas huérfanas
//   3) verMarcaPagadosHastaJulio2026      -> informe, NO toca nada
//   4) aplicarMarcaPagadosHastaJulio2026  -> marca pagado todo lo anterior a julio 2026
//   5) diagnosticarBorradoARR243          -> informe, NO toca nada (por qué falla el borrado)
//   6) verNegociosIncompletos             -> informe, NO toca nada (negocios sin asesores/partes)
//   7) verFiltrosActivos                  -> informe, NO toca nada (qué hojas tienen filtro básico)
//   8) quitarFiltrosHojas                 -> quita el filtro básico de todas las hojas
//   9) verFechasPagoCorridas              -> informe, NO toca nada (fecha_pago vs mes_pago/año_pago)
//  10) aplicarFechasPagoCorridas          -> corrige fecha_pago de los hitos corridos el 14-oct-2026
//  11) verFechasPagoAlMesGuardado         -> informe, NO toca nada (hitos migrados con fecha de relleno)
//  12) aplicarFechasPagoAlMesGuardado     -> pone fecha_pago = día 1 del mes guardado en esos hitos

function verReparacionDuplicados() {
  return repararDuplicados();
}

function aplicarReparacionDuplicados() {
  return repararDuplicados(true);
}

function verMarcaPagadosHastaJulio2026() {
  return marcarPagadosHasta(false, 2026, 7);
}

function aplicarMarcaPagadosHastaJulio2026() {
  return marcarPagadosHasta(true, 2026, 7);
}

function diagnosticarBorradoARR243() {
  return diagnosticarBorrado('ARR-243');
}

// 6) verNegociosIncompletos -> informe, NO toca nada.
// Lista arriendos y ventas vigentes (no cancelados) a los que les faltan comisiones, partes
// o (ventas) pagos: el rastro que deja una edición que falló a mitad antes del 14-oct-2026
// (borraba partes y comisiones y luego fallaba en Pagos/Cobros sin restaurar).
function verNegociosIncompletos() {
  var cuenta = function(hoja, col){
    var m = {};
    leerHoja(hoja).forEach(function(r){ var k = String(r[col] || '').trim(); if (k) m[k] = (m[k] || 0) + 1; });
    return m;
  };
  var com = cuenta(HOJAS.comisiones, 'id_negocio');
  var par = cuenta(HOJAS.partes, 'id_negocio');
  var pag = cuenta(HOJAS.pagos, 'id_venta');
  var L = ['=== NEGOCIOS INCOMPLETOS (solo lectura) ==='];
  var revisar = function(id, tipo, extra){
    var falta = [];
    if (!com[id]) falta.push('SIN COMISIONES (ningún asesor)');
    if (!par[id]) falta.push('sin partes');
    if (extra) falta.push(extra);
    if (falta.length) L.push(tipo + ' ' + id + ': ' + falta.join(', '));
  };
  leerHoja(HOJAS.ventas).forEach(function(v){
    var id = String(v.id_venta || '').trim();
    if (!id || String(v.estado_venta || '').toUpperCase() === 'CANCELADA') return;
    revisar(id, 'venta', pag[id] ? '' : 'sin pagos/hitos');
  });
  leerHoja(HOJAS.arriendos).forEach(function(a){
    var id = String(a.id_arriendo || '').trim();
    if (!id || String(a.estado_arriendo || '').toUpperCase() === 'CANCELADO') return;
    revisar(id, 'arriendo', '');
  });
  if (L.length === 1) L.push('Ninguno: todos los negocios vigentes tienen comisiones y partes.');
  var msg = L.join('\n');
  Logger.log(msg);
  return msg;
}

// ===== FILTROS BÁSICOS DE LAS HOJAS (7 y 8) =====
// Un filtro básico activo esconde filas a quien revisa la hoja y, el 14-oct-2026, dejó la
// columna fecha_pago de Pagos corrida al reescribir (ver borrarPorReescritura_). Las hojas
// que escribe la app (Pagos, Ventas, Comisiones, Partes, CobrosArriendo) no deben tener filtro.
function informeFiltros_(quitar) {
  var L = [quitar ? '=== QUITAR FILTROS BÁSICOS ===' : '=== FILTROS BÁSICOS ACTIVOS ==='];
  var hojas = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  var n = 0;
  hojas.forEach(function(sh){
    var f = null;
    try { f = sh.getFilter(); } catch (e) { f = null; }
    if (!f) return;
    n++;
    var rf = f.getRange();
    // Encabezados en UNA lectura; nada de recorrer filas una por una (isRowHiddenByFilter por
    // fila agotó los 6 minutos de ejecución el 27-oct-2026 con hojas de 600-900 filas).
    var ultimaCol = sh.getLastColumn();
    var encab = ultimaCol > 0 ? sh.getRange(1, 1, 1, ultimaCol).getValues()[0] : [];
    var cols = [];
    for (var c = rf.getColumn(); c <= rf.getLastColumn(); c++) {
      var crit = null;
      try { crit = f.getColumnFilterCriteria(c); } catch (e2) { crit = null; }
      if (crit) cols.push(String(encab[c - 1] || ('col ' + c)).trim());
    }
    L.push('  ' + sh.getName() + ': filtro en ' + rf.getA1Notation() +
      (cols.length ? ' · criterio en: ' + cols.join(', ') : ' · sin criterios') +
      (rf.getLastRow() < sh.getLastRow() ? ' · !! el rango del filtro no cubre las filas nuevas' : ''));
    if (quitar) { f.remove(); L.push('    → filtro quitado'); }
  });
  if (!n) L.push('  Ninguna hoja tiene filtro básico.');
  if (quitar && n) SpreadsheetApp.flush();
  var msg = L.join('\n');
  Logger.log(msg);
  return msg;
}
function verFiltrosActivos() { return informeFiltros_(false); }
function quitarFiltrosHojas() { return informeFiltros_(true); }

// ===== FECHAS DE PAGO CORRIDAS (9 y 10) =====
// El 14-oct-2026 17:42 la primera reescritura de Pagos (edición de VNT-051) corrió con el
// filtro básico de la hoja activo (solo mostraba VNT-051). En las filas ocultas (99-114) las
// columnas A,B,D..L subieron dos filas, como debía ser, pero fecha_pago (C) conservó el valor
// viejo: cada hito quedó con la fecha del hito dos filas más arriba. Las listas (mes_pago /
// año_pago) seguían bien; el editor (fecha_pago) mostraba otra fecha. Las fechas correctas
// salen del historial de versiones de la hoja (7-oct 17:25 y 14-oct 17:44). VNT-075 y VNT-092
// también quedaron corridas, pero se re-editaron el 16-oct y sus filas nuevas están bien.
var FECHAS_PAGO_RECUPERADAS_20261014 = {
  'PAG-153': '2026-08-01', 'PAG-154': '2027-11-30',                        // VNT-086
  'PAG-158': '2026-05-04', 'PAG-159': '2026-08-28', 'PAG-160': '2026-12-28', // VNT-076
  'PAG-172': '2026-04-24', 'PAG-173': '2026-10-10',                        // VNT-074
  'PAG-174': '2026-10-01', 'PAG-175': '2026-11-30'                         // VNT-093
};

// aplicar=false: informe. aplicar=true: escribe SOLO la celda fecha_pago de los ids del mapa
// que todavía estén corridos (idempotente). Nunca toca mes_pago/año_pago ni otras filas.
function repararFechasPagoCorridas_(aplicar, mapa) {
  mapa = mapa || FECHAS_PAGO_RECUPERADAS_20261014;
  var L = ['=== FECHA_PAGO vs MES GUARDADO (hoja Pagos) ' + (aplicar ? '[APLICAR]' : '[solo informe]') + ' ==='];
  var sheet = getSheet(HOJAS.pagos);
  if (!sheet) { L.push('!! La hoja Pagos no existe'); Logger.log(L.join('\n')); return L.join('\n'); }
  var data = sheet.getDataRange().getValues();
  var H = data[0] || [];
  var ix = {};
  ['id_pago', 'id_venta', 'fecha_pago', 'año_pago', 'mes_pago', 'observacion', 'comision_pagada']
    .forEach(function(c){ ix[c] = indiceColumna_(H, c); });
  if (ix.id_pago === -1 || ix.fecha_pago === -1 || ix.mes_pago === -1 || ix['año_pago'] === -1) {
    throw new Error('La hoja Pagos no tiene las columnas id_pago / fecha_pago / mes_pago / año_pago.');
  }
  var g = function(fila, c){ return ix[c] === -1 ? '' : fila[ix[c]]; };
  var txtF = function(v){ return v instanceof Date ? fechaTexto_(v) + ' [Date]' : "'" + String(v) + "'"; };

  // 1. Tipo de las celdas de fecha_pago y filtro
  var nDate = 0, nTexto = 0, nVacio = 0, inconsistentes = [];
  for (var r = 1; r < data.length; r++) {
    var f = data[r];
    var id = String(g(f, 'id_pago') || '').trim();
    if (!id) continue;
    var fp = g(f, 'fecha_pago');
    if (fp instanceof Date) nDate++; else if (fp === '' || fp === null || fp === undefined) nVacio++; else nTexto++;
    var am = anioMesDe_(fp);
    var ap = parseInt(g(f, 'año_pago'), 10) || 0, mp = parseInt(g(f, 'mes_pago'), 10) || 0;
    if (am && ap && mp && (am.anio !== ap || am.mes !== mp)) {
      inconsistentes.push('  fila ' + (r + 1) + ' · ' + id + ' · ' + g(f, 'id_venta') + ' · fecha_pago=' + txtF(fp) +
        ' · guardado ' + mp + '/' + ap + ' · "' + g(f, 'observacion') + '"' +
        (comisionPagada_({ comision_pagada: g(f, 'comision_pagada') }) ? ' · COMISIÓN PAGADA' : ''));
    }
  }
  var filtro = null;
  try { filtro = sheet.getFilter(); } catch (eF) { filtro = null; }
  L.push('--- 1. Columna fecha_pago: ' + nDate + ' Date · ' + nTexto + ' texto · ' + nVacio + ' vacías · filtro: ' +
    (filtro ? '!! ACTIVO (' + filtro.getRange().getA1Notation() + ')' : 'ninguno'));
  L.push('--- 2. Filas cuyo mes de fecha_pago NO coincide con mes_pago/año_pago: ' + inconsistentes.length);
  inconsistentes.forEach(function(l){ L.push(l); });

  // 3. Plan sobre los ids con fecha recuperada
  L.push('--- 3. Plan de reparación (' + Object.keys(mapa).length + ' ids con fecha recuperada del historial):');
  var candidatas = [], yaBien = 0, omitidas = 0;
  Object.keys(mapa).forEach(function(idM){
    var nueva = mapa[idM];
    var filas = filasConValor_(sheet, 'id_pago', idM);
    if (filas.length !== 1) { omitidas++; L.push('  ' + idM + ': omitida (' + filas.length + ' filas con ese id)'); return; }
    var fila = data[filas[0] - 1];
    var apM = parseInt(g(fila, 'año_pago'), 10) || 0, mpM = parseInt(g(fila, 'mes_pago'), 10) || 0;
    var amN = anioMesDe_(nueva);
    if (!amN || amN.anio !== apM || amN.mes !== mpM) {
      omitidas++;
      L.push('  ' + idM + ': omitida (la fecha recuperada ' + nueva + ' no cae en el mes guardado ' + mpM + '/' + apM + ')');
      return;
    }
    var actual = g(fila, 'fecha_pago');
    var amA = anioMesDe_(actual);
    var actualTxt = fechaTexto_(actual);
    if (amA && amA.anio === apM && amA.mes === mpM) {
      if (actualTxt === nueva) { yaBien++; L.push('  ' + idM + ': ya estaba bien (' + nueva + ')'); }
      else { omitidas++; L.push('  ' + idM + ': omitida (ya tiene una fecha del mes correcto, ' + actualTxt + ', distinta de la recuperada ' + nueva + ')'); }
      return;
    }
    candidatas.push({ id: idM, fila: filas[0], actual: actualTxt, nueva: nueva });
    L.push('  ' + idM + ' (' + g(fila, 'id_venta') + ', fila ' + filas[0] + ', "' + g(fila, 'observacion') + '"): ' +
      txtF(actual) + ' → ' + nueva);
  });

  if (!aplicar) {
    L.push('Nada se modificó: ' + candidatas.length + ' por escribir · ' + yaBien + ' ya bien · ' + omitidas +
      ' omitidas. Ejecuta aplicarFechasPagoCorridas() para aplicar.');
  } else if (filtro) {
    L.push('!! La hoja Pagos tiene un filtro activo: ejecuta quitarFiltrosHojas() y vuelve a intentar. Nada se modificó.');
  } else {
    candidatas.forEach(function(c){ sheet.getRange(c.fila, ix.fecha_pago + 1).setValue(c.nueva); });
    SpreadsheetApp.flush();
    var escritas = 0, fallidas = [];
    candidatas.forEach(function(c){
      var leido = sheet.getRange(c.fila, ix.fecha_pago + 1).getValue();
      if (fechaTexto_(leido) === c.nueva) escritas++; else fallidas.push(c.id + ' (leído: ' + leido + ')');
    });
    invalidarCacheHojas([HOJAS.pagos]);
    L.push('APLICADO → escritas ' + escritas + ' · ya bien ' + yaBien + ' · omitidas ' + omitidas +
      (fallidas.length ? ' · !! NO verificadas: ' + fallidas.join(', ') : ''));
  }
  var msg = L.join('\n');
  Logger.log(msg);
  return msg;
}
function verFechasPagoCorridas() { return repararFechasPagoCorridas_(false); }
function aplicarFechasPagoCorridas() { return repararFechasPagoCorridas_(true); }

// ===== FECHA_PAGO AL DÍA 1 DEL MES GUARDADO: hitos migrados (11 y 12) =====
// Los hitos "Migrado desde Pipeline" (abr-2026) quedaron con fecha_pago = día 1 del mes de la
// VENTA (un relleno) y mes_pago/año_pago = mes esperado de pago; ya estaban así en los respaldos
// de jul/ago-2026 (27-oct-2026: 15 filas, PAG-032..064). Como el mes que manda es
// mes_pago/año_pago, se normaliza fecha_pago al día 1 de ese mes. Solo toca filas con fecha
// cuyo mes no coincide y que NO están en el mapa del 14-oct (esas van por aplicarFechasPagoCorridas).
function normalizarFechasPagoAlMes_(aplicar) {
  var L = ['=== FECHA_PAGO → DÍA 1 DEL MES GUARDADO (hoja Pagos) ' + (aplicar ? '[APLICAR]' : '[solo informe]') + ' ==='];
  var sheet = getSheet(HOJAS.pagos);
  if (!sheet) { L.push('!! La hoja Pagos no existe'); Logger.log(L.join('\n')); return L.join('\n'); }
  var data = sheet.getDataRange().getValues();
  var H = data[0] || [];
  var ix = {};
  ['id_pago', 'id_venta', 'fecha_pago', 'año_pago', 'mes_pago', 'observacion', 'comision_pagada']
    .forEach(function(c){ ix[c] = indiceColumna_(H, c); });
  if (ix.id_pago === -1 || ix.fecha_pago === -1 || ix.mes_pago === -1 || ix['año_pago'] === -1) {
    throw new Error('La hoja Pagos no tiene las columnas id_pago / fecha_pago / mes_pago / año_pago.');
  }
  var g = function(fila, c){ return ix[c] === -1 ? '' : fila[ix[c]]; };
  var txtF = function(v){ return v instanceof Date ? fechaTexto_(v) + ' [Date]' : "'" + String(v) + "'"; };
  var filtro = null;
  try { filtro = sheet.getFilter(); } catch (eF) { filtro = null; }
  var candidatas = [];
  for (var r = 1; r < data.length; r++) {
    var f = data[r];
    var id = String(g(f, 'id_pago') || '').trim();
    if (!id || FECHAS_PAGO_RECUPERADAS_20261014[id]) continue;
    var ap = parseInt(g(f, 'año_pago'), 10) || 0, mp = parseInt(g(f, 'mes_pago'), 10) || 0;
    if (!ap || !mp) continue;
    var actual = g(f, 'fecha_pago');
    var am = anioMesDe_(actual);
    if (!am || (am.anio === ap && am.mes === mp)) continue;   // sin fecha o ya coherente: no se toca
    var nueva = ap + '-' + (mp < 10 ? '0' : '') + mp + '-01';
    candidatas.push({ id: id, fila: r + 1, nueva: nueva });
    L.push('  fila ' + (r + 1) + ' · ' + id + ' · ' + g(f, 'id_venta') + ' · ' + txtF(actual) + ' → ' + nueva +
      ' · "' + g(f, 'observacion') + '"' +
      (comisionPagada_({ comision_pagada: g(f, 'comision_pagada') }) ? ' · COMISIÓN PAGADA' : ''));
  }
  L.push('Filas a normalizar: ' + candidatas.length + ' · filtro: ' + (filtro ? '!! ACTIVO' : 'ninguno'));
  if (!aplicar) {
    L.push('Nada se modificó. Ejecuta aplicarFechasPagoAlMesGuardado() para aplicar.');
  } else if (filtro) {
    L.push('!! La hoja Pagos tiene un filtro activo: ejecuta quitarFiltrosHojas() y vuelve a intentar. Nada se modificó.');
  } else {
    candidatas.forEach(function(c){ sheet.getRange(c.fila, ix.fecha_pago + 1).setValue(c.nueva); });
    SpreadsheetApp.flush();
    var escritas = 0, fallidas = [];
    candidatas.forEach(function(c){
      var leido = sheet.getRange(c.fila, ix.fecha_pago + 1).getValue();
      if (fechaTexto_(leido) === c.nueva) escritas++; else fallidas.push(c.id + ' (leído: ' + leido + ')');
    });
    invalidarCacheHojas([HOJAS.pagos]);
    L.push('APLICADO → escritas ' + escritas + (fallidas.length ? ' · !! NO verificadas: ' + fallidas.join(', ') : ''));
  }
  var msg = L.join('\n');
  Logger.log(msg);
  return msg;
}
function verFechasPagoAlMesGuardado() { return normalizarFechasPagoAlMes_(false); }
function aplicarFechasPagoAlMesGuardado() { return normalizarFechasPagoAlMes_(true); }

// ===== TOPE DE 12 MESES EN LA COMISIÓN DEL ASESOR: arriendos ya guardados (22-nov-2026) =====
// Hasta esta fecha la comisión de un arriendo de administración (% oficina ≤ 10%) se guardaba
// prorrateada × meses_contrato/12 SIN tope: un contrato de 24 meses pagaba el doble. La regla es
// máximo 12 meses para el asesor; el excedente es de la empresa. Como el valor guardado es lineal
// en meses/12, se corrige con valor_comision × 12 / meses. Incluye los arriendos ya marcados
// "Pagado" (decisión de gerencia). Los referidos no llevan ese factor: no se tocan.
// Los arriendos corregidos se anotan en la propiedad TOPE12_CORREGIDOS para no reducirlos dos veces.
// OJO: ejecutar aplicarTope12Meses() apenas se despliegue; un arriendo de más de 12 meses que se
// edite y guarde ANTES con la página nueva ya queda con tope y aquí se reduciría otra vez.
var PROP_TOPE12_CORREGIDOS = 'TOPE12_CORREGIDOS';
function corregirTope12Meses_(aplicar) {
  var L = ['=== TOPE 12 MESES · comisión del asesor en arriendos ya guardados ' + (aplicar ? '[APLICAR]' : '[solo informe]') + ' ==='];
  var props = PropertiesService.getScriptProperties();
  var yaHechos = {};
  String(props.getProperty(PROP_TOPE12_CORREGIDOS) || '').split(',').forEach(function(id){ if (id) yaHechos[id] = true; });

  // Arriendos de administración (≤10%) con más de 12 meses, no cancelados y aún sin corregir
  var objetivo = {}, nObjetivo = 0, nYa = 0;
  leerHoja(HOJAS.arriendos).forEach(function(a) {
    var pct = numVal(a.pct_comision_oficina);
    if (!(pct > 0 && pct <= 0.10)) return;
    var meses = mesesContratoDe(a);
    if (meses <= MESES_TOPE_ASESOR) return;
    if (String(a.estado_arriendo || '').toUpperCase() === 'CANCELADO') return;
    if (yaHechos[a.id_arriendo]) { nYa++; return; }
    objetivo[a.id_arriendo] = { meses: meses, pagado: String(a.pagado || '').trim().toUpperCase() === 'SI', mes: a.mes, anio: a['año'] };
    nObjetivo++;
  });

  var sheet = getSheet(HOJAS.comisiones);
  if (!sheet) { L.push('!! La hoja Comisiones no existe'); Logger.log(L.join('\n')); return L.join('\n'); }
  var data = sheet.getDataRange().getValues();
  var H = data[0] || [];
  var ix = {};
  ['id_asesor', 'id_negocio', 'valor_comision', 'punta', 'estado'].forEach(function(c){ ix[c] = indiceColumna_(H, c); });
  if (ix.id_negocio === -1 || ix.valor_comision === -1) {
    throw new Error('La hoja Comisiones no tiene las columnas id_negocio / valor_comision.');
  }
  var g = function(fila, c){ return ix[c] === -1 ? '' : fila[ix[c]]; };
  var filtro = null;
  try { filtro = sheet.getFilter(); } catch (eF) { filtro = null; }

  var candidatas = [], totalAntes = 0, totalDespues = 0, conFilas = {};
  for (var r = 1; r < data.length; r++) {
    var f = data[r];
    var idNeg = String(g(f, 'id_negocio') || '').trim();
    var o = objetivo[idNeg];
    if (!o) continue;
    if (String(g(f, 'estado') || '').toUpperCase() === 'ANULADA') continue;
    var actual = Number(g(f, 'valor_comision')) || 0;
    var nuevo = Math.round(actual * MESES_TOPE_ASESOR / o.meses * 100) / 100;
    conFilas[idNeg] = true;
    totalAntes += actual; totalDespues += nuevo;
    candidatas.push({ fila: r + 1, idNeg: idNeg, nuevo: nuevo });
    L.push('  fila ' + (r + 1) + ' · ' + idNeg + ' (' + o.mes + '/' + o.anio + ') · ' + g(f, 'id_asesor') + ' · ' + g(f, 'punta') +
      ' · ' + o.meses + ' meses · ' + Math.round(actual) + ' → ' + Math.round(nuevo) +
      ' (−' + Math.round(actual - nuevo) + ')' + (o.pagado ? ' · PAGADO' : ''));
  }
  L.push('Arriendos de más de 12 meses por corregir: ' + nObjetivo + ' · ya corregidos antes: ' + nYa +
    ' · filas de Comisiones: ' + candidatas.length);
  L.push('Comisión asesores: ' + Math.round(totalAntes) + ' → ' + Math.round(totalDespues) +
    ' (la empresa recupera ' + Math.round(totalAntes - totalDespues) + ') · filtro: ' + (filtro ? '!! ACTIVO' : 'ninguno'));

  if (!aplicar) {
    L.push('Nada se modificó. Ejecuta aplicarTope12Meses() para aplicar.');
  } else if (filtro) {
    L.push('!! La hoja Comisiones tiene un filtro activo: ejecuta quitarFiltrosHojas() y vuelve a intentar. Nada se modificó.');
  } else {
    candidatas.forEach(function(c){ sheet.getRange(c.fila, ix.valor_comision + 1).setValue(c.nuevo); });
    SpreadsheetApp.flush();
    var escritas = 0, fallidas = [], negFallidos = {};
    candidatas.forEach(function(c){
      var leido = Number(sheet.getRange(c.fila, ix.valor_comision + 1).getValue());
      if (Math.abs(leido - c.nuevo) < 0.01) escritas++;
      else { fallidas.push('fila ' + c.fila + ' ' + c.idNeg + ' (leído: ' + leido + ')'); negFallidos[c.idNeg] = true; }
    });
    // Se anotan como corregidos los arriendos verificados (y los que no tenían filas que corregir)
    Object.keys(objetivo).forEach(function(id){ if (!negFallidos[id]) yaHechos[id] = true; });
    props.setProperty(PROP_TOPE12_CORREGIDOS, Object.keys(yaHechos).join(','));
    invalidarCacheHojas([HOJAS.comisiones]);
    L.push('APLICADO → escritas ' + escritas + (fallidas.length ? ' · !! NO verificadas: ' + fallidas.join(', ') : ''));
  }
  var msg = L.join('\n');
  Logger.log(msg);
  return msg;
}
function verTope12Meses() { return corregirTope12Meses_(false); }
function aplicarTope12Meses() { return corregirTope12Meses_(true); }

// ===== ASESOR DUPLICADO: Gloria Lema (ASE-011 bueno / ASE-068 duplicado) — ejecutar a mano =====
// Gloria tenía dos usuarios con la misma cédula. La bonificación de octubre 2026 (BNM-215) se
// liquidó y cobró el 3-nov con parte de sus datos en ASE-068: quedó PISO 4% = 62.400 cuando con
// todo unificado es PIEDRA (1/2) = 78.250 + 4% × 2.712.000 = 186.730. liquidarMes no permite
// re-liquidar un mes ya cobrado, así que esta función:
//   1. Pasa a ASE-011 lo que siga en ASE-068 (Comisiones, Acciones, Inmuebles.id_asesor_captador).
//   2. Deja ASE-068 en estado Inactivo (no se borra la fila).
//   3. Recalcula octubre 2026 de ASE-011 con el MISMO motor de liquidarMes y sobrescribe esa fila
//      de BonificacionesMes (cobrada_en se conserva). Solo escribe si el total da el esperado.
// La diferencia (124.330) se gira por fuera del portal. Es idempotente: re-ejecutarla no duplica nada.
var DUP_GLORIA = { bueno: 'ASE-011', dup: 'ASE-068', anio: 2026, mes: 10, totalEsperado: 186730 };
function corregirDuplicadoGloria_(aplicar) {
  var D = DUP_GLORIA;
  var L = ['=== ASESOR DUPLICADO ' + D.dup + ' → ' + D.bueno + ' ' + (aplicar ? '[APLICAR]' : '[solo informe]') + ' ==='];
  var filtrosActivos = [];
  var cambios = []; // { sheet, hoja, fila, col, nuevo, desc }

  function leerTabla(nombre) {
    var sheet = getSheet(nombre);
    if (!sheet) throw new Error('La hoja ' + nombre + ' no existe');
    var f = null;
    try { f = sheet.getFilter(); } catch (eF) { f = null; }
    if (f) filtrosActivos.push(nombre);
    var data = sheet.getDataRange().getValues();
    return { sheet: sheet, nombre: nombre, data: data, H: data[0] || [] };
  }
  function col(t, c) {
    var i = indiceColumna_(t.H, c);
    if (i === -1) throw new Error('La hoja ' + t.nombre + ' no tiene la columna ' + c);
    return i;
  }

  // Asesores: validar que los dos existen y son la misma persona (misma cédula)
  var tAse = leerTabla(HOJAS.asesores);
  var cIdA = col(tAse, 'id_asesor'), cEst = col(tAse, 'estado'), cCed = col(tAse, 'cedula'), cNom = col(tAse, 'nombre');
  var filaBueno = null, filaDup = null;
  for (var r = 1; r < tAse.data.length; r++) {
    var id = String(tAse.data[r][cIdA] || '').trim();
    if (id === D.bueno) filaBueno = r;
    if (id === D.dup) filaDup = r;
  }
  if (filaBueno === null) throw new Error('No existe ' + D.bueno + ' en Asesores');
  if (filaDup !== null) {
    var cedB = String(tAse.data[filaBueno][cCed]).trim(), cedD = String(tAse.data[filaDup][cCed]).trim();
    if (!cedB || cedB !== cedD) throw new Error('Las cédulas de ' + D.bueno + ' y ' + D.dup + ' no coinciden: no se toca nada');
    L.push('Asesores: ' + D.bueno + ' "' + tAse.data[filaBueno][cNom] + '" y ' + D.dup + ' "' + tAse.data[filaDup][cNom] + '" · cédula ' + cedB);
    if (String(tAse.data[filaDup][cEst] || '').toLowerCase() !== 'inactivo') {
      cambios.push({ sheet: tAse.sheet, hoja: tAse.nombre, fila: filaDup + 1, col: cEst, nuevo: 'Inactivo',
        desc: D.dup + ' estado ' + tAse.data[filaDup][cEst] + ' → Inactivo' });
    }
  } else {
    L.push('Asesores: ' + D.dup + ' ya no existe en la hoja');
  }

  // Referencias al código duplicado → código bueno
  [[HOJAS.comisiones, 'id_asesor', 'id_negocio'], [HOJAS.acciones, 'id_asesor', 'id_accion'],
   [HOJAS.inmuebles, 'id_asesor_captador', 'id_inmueble']].forEach(function(spec) {
    var t = leerTabla(spec[0]);
    var c = col(t, spec[1]), cRef = indiceColumna_(t.H, spec[2]);
    for (var r = 1; r < t.data.length; r++) {
      if (String(t.data[r][c] || '').trim() !== D.dup) continue;
      cambios.push({ sheet: t.sheet, hoja: t.nombre, fila: r + 1, col: c, nuevo: D.bueno,
        desc: (cRef === -1 ? '' : t.data[r][cRef] + ' · ') + spec[1] + ' ' + D.dup + ' → ' + D.bueno });
    }
  });
  // Si el duplicado tuviera bonificaciones propias, no se fusionan a ciegas: se avisa.
  var tBon = leerTabla(HOJAS.bonificaciones_mes);
  var cBA = col(tBon, 'id_asesor');
  var bonDup = 0;
  for (var rb = 1; rb < tBon.data.length; rb++) if (String(tBon.data[rb][cBA] || '').trim() === D.dup) bonDup++;
  if (bonDup) L.push('!! ' + D.dup + ' tiene ' + bonDup + ' fila(s) en BonificacionesMes: revisar a mano (no se tocan).');

  // Recalcular octubre de ASE-011 como si ya estuviera unificado (en memoria)
  var remap = function(lista, campo) {
    return lista.map(function(o) {
      if (String(o[campo] || '').trim() !== D.dup) return o;
      var c = {}; for (var k in o) c[k] = o[k]; c[campo] = D.bueno; return c;
    });
  };
  var datos = {
    arriendos: leerHoja(HOJAS.arriendos),
    ventas: leerHoja(HOJAS.ventas),
    pagos: leerHoja(HOJAS.pagos),
    comisiones: remap(leerHoja(HOJAS.comisiones), 'id_asesor'),
    acciones: remap(leerHoja(HOJAS.acciones), 'id_asesor'),
    tipos_accion: leerHoja(HOJAS.tipos_accion),
    bonificaciones: leerHoja(HOJAS.bonificaciones)
  };
  var actual = calcularCategoriaMes(D.bueno, D.mes, D.anio, datos);
  var bases = basesBonificacion_(D.bueno, D.mes, D.anio, datos, actual);
  var vinc = String(tAse.data[filaBueno][col(tAse, 'vinculacion')] || '').toLowerCase();
  var factorVinc = vinc === 'empleado' ? (1 / 1.3) : 1;
  var nuevaBon = {
    categoria: actual.categoria + (actual.esMedio ? ' (1/2)' : ''),
    comision_generada: actual.comisionGeneradaOficina,
    acciones_mes: actual.numAcciones,
    fijo: bases.fijoBase * factorVinc,
    pct_variable: bases.pctVariable,
    variable: bases.variableBase * factorVinc,
    continuidad: actual.escalon ? (bases.esContinuidad ? 'CONTINUA' : 'INICIAL') : 'N/A'
  };
  nuevaBon.total = nuevaBon.fijo + nuevaBon.variable;
  L.push('Recalculo ' + D.mes + '/' + D.anio + ' de ' + D.bueno + ': ' + nuevaBon.categoria + ' · comisión generada ' +
    Math.round(nuevaBon.comision_generada) + ' · acciones ' + nuevaBon.acciones_mes + ' · fijo ' + Math.round(nuevaBon.fijo) +
    ' + variable ' + Math.round(nuevaBon.variable) + ' (' + (nuevaBon.pct_variable * 100) + '%) = ' + Math.round(nuevaBon.total));
  (actual.detalleNegocios || []).forEach(function(d) {
    L.push('    ' + d.id_negocio + ' · generado ' + Math.round(d.generado_oficina) + ' · aporte ' + Math.round(d.aporte));
  });

  var filaBon = null;
  for (var rb2 = 1; rb2 < tBon.data.length; rb2++) {
    var fb = tBon.data[rb2];
    if (String(fb[cBA] || '').trim() === D.bueno && parseInt(fb[col(tBon, 'año')], 10) === D.anio &&
        parseInt(fb[col(tBon, 'mes')], 10) === D.mes) { filaBon = rb2; break; }
  }
  var totalCuadra = Math.abs(nuevaBon.total - D.totalEsperado) < 1;
  if (filaBon === null) {
    L.push('!! No hay fila de ' + D.mes + '/' + D.anio + ' para ' + D.bueno + ' en BonificacionesMes');
  } else {
    var fBon = tBon.data[filaBon];
    var anterior = Number(fBon[col(tBon, 'total')]) || 0;
    L.push('BonificacionesMes fila ' + (filaBon + 1) + ' (' + fBon[col(tBon, 'id_bonmes')] + '): ' + fBon[col(tBon, 'categoria')] +
      ' · total ' + Math.round(anterior) + ' → ' + Math.round(nuevaBon.total) + ' · diferencia a girar ' + Math.round(nuevaBon.total - anterior) +
      (fBon[col(tBon, 'cobrada_en')] ? ' · (cobrada_en se conserva)' : ''));
    if (!totalCuadra) {
      L.push('!! El total recalculado no es ' + D.totalEsperado + ': NO se sobrescribe la bonificación. Revisar antes de seguir.');
    } else if (Math.abs(anterior - nuevaBon.total) >= 1) {
      Object.keys(nuevaBon).forEach(function(k) {
        cambios.push({ sheet: tBon.sheet, hoja: tBon.nombre, fila: filaBon + 1, col: col(tBon, k), nuevo: nuevaBon[k], desc: null });
      });
    } else {
      L.push('La bonificación ya estaba corregida.');
    }
  }

  L.push('Cambios pendientes (' + cambios.length + '):');
  cambios.forEach(function(c) { if (c.desc) L.push('  ' + c.hoja + ' fila ' + c.fila + ' · ' + c.desc); });
  if (cambios.some(function(c){ return c.hoja === HOJAS.bonificaciones_mes; })) L.push('  BonificacionesMes fila ' + (filaBon + 1) + ' · 8 campos de la liquidación');
  L.push('Filtros activos: ' + (filtrosActivos.length ? '!! ' + filtrosActivos.join(', ') : 'ninguno'));

  if (!aplicar) {
    L.push('Nada se modificó. Ejecuta aplicarDuplicadoGloria() para aplicar.');
  } else if (filtrosActivos.length) {
    L.push('!! Hay filtros activos: ejecuta quitarFiltrosHojas() y vuelve a intentar. Nada se modificó.');
  } else if (!cambios.length) {
    L.push('No hay nada que cambiar.');
  } else {
    cambios.forEach(function(c){ c.sheet.getRange(c.fila, c.col + 1).setValue(c.nuevo); });
    SpreadsheetApp.flush();
    var ok = 0, fallidas = [];
    cambios.forEach(function(c){
      var leido = c.sheet.getRange(c.fila, c.col + 1).getValue();
      var igual = typeof c.nuevo === 'number' ? Math.abs(Number(leido) - c.nuevo) < 0.01 : String(leido) === String(c.nuevo);
      if (igual) ok++; else fallidas.push(c.hoja + ' fila ' + c.fila + ' col ' + (c.col + 1) + ' (leído: ' + leido + ')');
    });
    invalidarCacheHojas([HOJAS.asesores, HOJAS.comisiones, HOJAS.acciones, HOJAS.inmuebles, HOJAS.bonificaciones_mes]);
    L.push('APLICADO → verificadas ' + ok + '/' + cambios.length + (fallidas.length ? ' · !! NO verificadas: ' + fallidas.join(', ') : ''));
  }
  var msg = L.join('\n');
  Logger.log(msg);
  return msg;
}
function verDuplicadoGloria() { return corregirDuplicadoGloria_(false); }
function aplicarDuplicadoGloria() { return corregirDuplicadoGloria_(true); }

// ===== MARCA MASIVA DE COMISIONES PAGADAS (ejecutar a mano desde el editor de GAS) =====
// Escribe varias filas de una hoja de un solo golpe (una llamada setValues por columna
// en vez de una por fila): para 200 arriendos la diferencia es de minutos a segundos.
// `predicado(fila)` decide si esa fila se marca; las demás conservan su valor actual.
function escribirColumnasSiCumple_(nombreHoja, columnas, valores, predicado) {
  var sheet = getSheet(nombreHoja);
  if (!sheet) throw new Error('Hoja "' + nombreHoja + '" no encontrada');
  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return 0;
  var headers = data[0].map(function(h){ return String(h == null ? '' : h).trim(); });
  var idx = columnas.map(function(c){ return indiceColumna_(headers, c); });
  idx.forEach(function(i, k){
    if (i === -1) throw new Error('La hoja "' + nombreHoja + '" no tiene la columna "' + columnas[k] +
      '". Ejecuta prepararColumnasNuevas primero.');
  });
  var cols = columnas.map(function(){ return []; });
  var n = 0;
  for (var r = 1; r < data.length; r++) {
    var fila = {};
    headers.forEach(function(h, i){ fila[h] = data[r][i]; });
    var marcar = !!predicado(fila);
    if (marcar) n++;
    for (var c = 0; c < columnas.length; c++) {
      cols[c].push([ marcar ? valores[c] : data[r][idx[c]] ]);
    }
  }
  if (n > 0) {
    for (var c2 = 0; c2 < columnas.length; c2++) {
      sheet.getRange(2, idx[c2] + 1, data.length - 1, 1).setValues(cols[c2]);
    }
    SpreadsheetApp.flush();
  }
  return n;
}

// Recalcula Ventas.pagado para TODAS las ventas a partir de sus hitos (masivo).
function recalcularPagadoTodasLasVentas_(idAsesor) {
  var resumen = {};
  leerHoja(HOJAS.pagos).forEach(function(p){
    if (String(p.estado || '').toUpperCase() === 'ANULADO') return;
    var id = String(p.id_venta || '').trim();
    if (!id) return;
    if (!resumen[id]) resumen[id] = { total: 0, pagados: 0 };
    resumen[id].total++;
    if (comisionPagada_(p)) resumen[id].pagados++;
  });
  var completas = 0;
  escribirColumnasSiCumple_(HOJAS.ventas, ['pagado', 'fecha_pagado', 'pagado_por'],
    ['SI', hoyISO_(), idAsesor || ''],
    function(v){
      var r = resumen[String(v.id_venta || '').trim()];
      var todos = !!r && r.total > 0 && r.pagados === r.total;
      if (todos) completas++;
      return todos;
    });
  // Las que NO quedaron completas deben quedar sin marca (por si venían marcadas).
  escribirColumnasSiCumple_(HOJAS.ventas, ['pagado', 'fecha_pagado', 'pagado_por'], ['', '', ''],
    function(v){
      var r = resumen[String(v.id_venta || '').trim()];
      return !(r && r.total > 0 && r.pagados === r.total);
    });
  return completas;
}

// Marca como PAGADAS las comisiones de todo lo ANTERIOR a un corte (año, mes):
//   - Arriendos cuyo (año, mes) es anterior al corte  -> Arriendos.pagado = 'SI'
//     (la comisión del arriendo se paga una sola vez, en su mes).
//   - Hitos de venta cuyo (año_pago, mes_pago) es anterior al corte -> comision_pagada = 'SI'.
//     Los hitos del corte en adelante quedan SIN marcar; por eso una venta con 3 hitos,
//     dos antes del corte y uno futuro, queda como PAGADO 2/3 y no en verde completo.
// Ignora cancelados/anulados, lo que ya estaba marcado y los hitos sin fecha.
//
//   marcarPagadosHasta()               -> SOLO INFORMA, con corte julio 2026
//   marcarPagadosHasta(true)           -> aplica ese corte
//   marcarPagadosHasta(true, 2026, 7)  -> aplica el corte que le indiques
function marcarPagadosHasta(aplicar, anioCorte, mesCorte) {
  var soloInforme = aplicar !== true;
  var ac = parseInt(anioCorte, 10) || 2026;
  var mc = parseInt(mesCorte, 10) || 7;
  var corte = ac * 12 + mc;   // se marca TODO lo estrictamente anterior a este mes
  var meses = ['','enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
  var lineas = ['=== MARCAR PAGADO TODO LO ANTERIOR A ' + (meses[mc] || mc).toUpperCase() + ' ' + ac + ' ===',
                'modo: ' + (soloInforme ? 'INFORME (no se escribe nada)' : 'APLICAR')];

  var gerente = leerHoja(HOJAS.asesores).find(esGerente_);
  var idGerente = gerente ? gerente.id_asesor : '';

  var periodo = function(a, m) {
    var an = parseInt(a, 10) || 0, me = parseInt(m, 10) || 0;
    return (an > 0 && me > 0) ? an * 12 + me : 0;
  };

  // --- Arriendos ---
  var arriendos = leerHoja(HOJAS.arriendos);
  var arrMarcar = arriendos.filter(function(a){
    return String(a.estado_arriendo || '').toUpperCase() !== 'CANCELADO'
      && String(a.pagado || '').trim().toUpperCase() !== 'SI'
      && periodo(a['año'], a.mes) > 0
      && periodo(a['año'], a.mes) < corte;
  });
  var arrYa = arriendos.filter(function(a){ return String(a.pagado || '').trim().toUpperCase() === 'SI'; }).length;
  var arrSinFecha = arriendos.filter(function(a){ return periodo(a['año'], a.mes) === 0; }).length;
  lineas.push('Arriendos a marcar: ' + arrMarcar.length + ' (ya marcados: ' + arrYa +
    (arrSinFecha ? ' · sin año/mes válido: ' + arrSinFecha : '') + ')');
  lineas.push('   ejemplos: ' + arrMarcar.slice(0, 8).map(function(a){ return a.id_arriendo + ' (' + a.mes + '/' + a['año'] + ')'; }).join(', '));

  // --- Hitos de venta ---
  var ventasCanceladas = {};
  leerHoja(HOJAS.ventas).forEach(function(v){
    if (String(v.estado_venta || '').toUpperCase() === 'CANCELADA') ventasCanceladas[String(v.id_venta).trim()] = true;
  });
  var pagos = leerHoja(HOJAS.pagos);
  var vivo = function(p){
    return String(p.estado || '').toUpperCase() !== 'ANULADO'
      && !ventasCanceladas[String(p.id_venta || '').trim()];
  };
  var hitoPeriodo = function(p){ return periodo(p['año_pago'] || p['ano_pago'], p.mes_pago); };
  var hitosMarcar = pagos.filter(function(p){
    return vivo(p) && !comisionPagada_(p) && hitoPeriodo(p) > 0 && hitoPeriodo(p) < corte;
  });
  var hitosFuturos = pagos.filter(function(p){ return vivo(p) && hitoPeriodo(p) >= corte; });
  var hitosSinFecha = pagos.filter(function(p){ return vivo(p) && hitoPeriodo(p) === 0; });
  lineas.push('Hitos de venta a marcar: ' + hitosMarcar.length);
  lineas.push('   quedan SIN marcar por ser del corte en adelante: ' + hitosFuturos.length +
    (hitosSinFecha.length ? ' · sin fecha de pago: ' + hitosSinFecha.length : ''));
  lineas.push('   ejemplos a marcar: ' + hitosMarcar.slice(0, 8).map(function(p){ return p.id_pago + ' ' + p.id_venta + ' (' + p.mes_pago + '/' + (p['año_pago'] || p['ano_pago']) + ')'; }).join(', '));
  lineas.push('   ejemplos que NO se marcan: ' + hitosFuturos.slice(0, 8).map(function(p){ return p.id_pago + ' ' + p.id_venta + ' (' + p.mes_pago + '/' + (p['año_pago'] || p['ano_pago']) + ')'; }).join(', '));

  // Ventas que quedarán completas vs parciales
  var porVenta = {};
  pagos.forEach(function(p){
    if (!vivo(p)) return;
    var id = String(p.id_venta || '').trim();
    if (!porVenta[id]) porVenta[id] = { total: 0, quedan: 0 };
    porVenta[id].total++;
    var quedaPagado = comisionPagada_(p) || (hitoPeriodo(p) > 0 && hitoPeriodo(p) < corte);
    if (quedaPagado) porVenta[id].quedan++;
  });
  var completas = 0, parciales = 0, sinNada = 0;
  Object.keys(porVenta).forEach(function(id){
    var v = porVenta[id];
    if (v.quedan === 0) sinNada++;
    else if (v.quedan === v.total) completas++;
    else parciales++;
  });
  lineas.push('Ventas que quedarán: ' + completas + ' completas · ' + parciales + ' parciales · ' + sinNada + ' sin marcar');

  if (soloInforme) {
    lineas.push('Nada se modificó. Ejecuta marcarPagadosHasta(true) para aplicar.');
  } else {
    asegurarColumnasPagado_();
    var nArr = escribirColumnasSiCumple_(HOJAS.arriendos, ['pagado', 'fecha_pagado', 'pagado_por'],
      ['SI', hoyISO_(), idGerente],
      function(a){
        return String(a.estado_arriendo || '').toUpperCase() !== 'CANCELADO'
          && String(a.pagado || '').trim().toUpperCase() !== 'SI'
          && periodo(a['año'], a.mes) > 0 && periodo(a['año'], a.mes) < corte;
      });
    var nHit = escribirColumnasSiCumple_(HOJAS.pagos, ['comision_pagada', 'fecha_comision_pagada', 'comision_pagada_por'],
      ['SI', hoyISO_(), idGerente],
      function(p){
        return String(p.estado || '').toUpperCase() !== 'ANULADO'
          && !ventasCanceladas[String(p.id_venta || '').trim()]
          && String(p.comision_pagada || '').trim().toUpperCase() !== 'SI'
          && hitoPeriodo(p) > 0 && hitoPeriodo(p) < corte;
      });
    var nVen = recalcularPagadoTodasLasVentas_(idGerente);
    invalidarCacheHojas([HOJAS.arriendos, HOJAS.ventas, HOJAS.pagos]);
    lineas.push('APLICADO → arriendos marcados: ' + nArr + ' · hitos marcados: ' + nHit +
      ' · ventas que quedaron completas: ' + nVen);
  }

  var msg = lineas.join('\n');
  Logger.log(msg);
  return msg;
}

// Se invocan solas desde las acciones que escriben (y desde prepararColumnasNuevas).
function asegurarColumnasCaptacion_() {
  asegurarColumnas_(HOJAS.acciones, ['id_inmueble']);
  asegurarColumnas_(HOJAS.inmuebles, ['fecha_captacion', 'id_asesor_captador', 'id_accion_captacion']);
  asegurarColumnaEstadoArriendo();
  asegurarColumnas_(HOJAS.arriendos, ['bono_captacion_pct']);
}
// Columnas de la marca "Pagado" (comisiones del negocio ya pagadas por gerencia).
function asegurarColumnasPagado_() {
  asegurarColumnas_(HOJAS.arriendos, ['pagado', 'fecha_pagado', 'pagado_por']);
  asegurarColumnas_(HOJAS.ventas, ['pagado', 'fecha_pagado', 'pagado_por']);
  // En ventas la comisión se paga por hito: la marca fina vive en la hoja Pagos y la
  // columna Ventas.pagado queda como resumen (SI solo cuando TODOS los hitos están pagados).
  asegurarColumnas_(HOJAS.pagos, ['comision_pagada', 'fecha_comision_pagada', 'comision_pagada_por']);
}

// Fecha de hoy en formato ISO (zona Bogotá) para las marcas de pago.
function hoyISO_() {
  return Utilities.formatDate(new Date(), 'America/Bogota', 'yyyy-MM-dd');
}

function comisionPagada_(pago) {
  return String(pago && pago.comision_pagada || '').trim().toUpperCase() === 'SI';
}

// Marca/desmarca la comisión de UN hito (fila de la hoja Pagos).
function marcarComisionPago_(idPago, marcar, idAsesor) {
  actualizarFila(HOJAS.pagos, 'id_pago', idPago, {
    comision_pagada: marcar ? 'SI' : '',
    fecha_comision_pagada: marcar ? hoyISO_() : '',
    comision_pagada_por: marcar ? idAsesor : ''
  });
}

// Ventas.pagado es el RESUMEN de los hitos: 'SI' solo si todos los hitos vivos están
// pagados. Se recalcula cada vez que cambia un hito.
function recalcularPagadoVenta_(idVenta, idAsesor) {
  var pagos = leerHoja(HOJAS.pagos).filter(function(p){
    return String(p.id_venta || '').trim() === String(idVenta).trim()
      && String(p.estado || '').toUpperCase() !== 'ANULADO';
  });
  var pagados = pagos.filter(comisionPagada_).length;
  var todos = pagos.length > 0 && pagados === pagos.length;
  actualizarFila(HOJAS.ventas, 'id_venta', idVenta, {
    pagado: todos ? 'SI' : '',
    fecha_pagado: todos ? hoyISO_() : '',
    pagado_por: todos ? (idAsesor || '') : ''
  });
  return { total: pagos.length, pagados: pagados, todos: todos };
}

function asegurarColumnasColegaje_() {
  asegurarColumnaEstadoArriendo();
  asegurarColumnas_(HOJAS.arriendos, ['bono_captacion_pct', 'modalidad', 'tipo_colega', 'nombre_colega', 'pct_colega', 'comision_bruta']);
  asegurarColumnas_(HOJAS.ventas, ['modalidad', 'tipo_colega', 'nombre_colega', 'pct_colega', 'comision_bruta']);
}

// ===== CAPTACIÓN DE INMUEBLES (bono +2 pp / +1 pp) =====
// Regla de gerencia: si un inmueble se capta y se arrienda el MISMO mes, los asesores
// del arriendo (captador y cerrador) suman 2 puntos a su % de comisión; si se arrienda
// el mes SIGUIENTE, 1 punto; después, nada. La fecha de captación no se digita: la
// sella la acción comercial de tipo "Captación…" más reciente del inmueble.
var BONO_CAPTACION = { 0: 0.02, 1: 0.01 };

function esTipoCaptacion_(tipo) {
  return normalizarNombre(tipo).indexOf('captacion') === 0;
}

// {anio, mes, dia} de un valor de fecha que puede venir como Date, ISO, 'yyyy-MM-dd' o
// 'dd/MM/yyyy'. null si no se puede interpretar. Lee el texto tal cual: nunca pasa
// 'yyyy-MM-dd' por new Date(), que lo toma como UTC y en Colombia cae al día anterior.
function anioMesDe_(valor) {
  if (valor === null || valor === undefined || valor === '') return null;
  if (valor instanceof Date) {
    return isNaN(valor.getTime()) ? null : { anio: valor.getFullYear(), mes: valor.getMonth() + 1, dia: valor.getDate() };
  }
  var s = String(valor).trim();
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return { anio: parseInt(m[1], 10), mes: parseInt(m[2], 10), dia: parseInt(m[3], 10) };
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return { anio: parseInt(m[3], 10), mes: parseInt(m[2], 10), dia: parseInt(m[1], 10) };
  var d = new Date(s);
  return isNaN(d.getTime()) ? null : { anio: d.getFullYear(), mes: d.getMonth() + 1, dia: d.getDate() };
}

// Date LOCAL (medianoche) de un valor de fecha, o null. Para comparar "¿ya pasó?" y
// agrupar por mes sin el corrimiento UTC de new Date('yyyy-MM-dd').
function fechaLocalDe_(valor) {
  var am = anioMesDe_(valor);
  if (!am || !am.anio || !am.mes) return null;
  var d = new Date(am.anio, am.mes - 1, am.dia || 1, 0, 0, 0, 0);
  return isNaN(d.getTime()) ? null : d;
}

// Bono (fracción) que corresponde a un arriendo de (anio, mes) sobre un inmueble.
function bonoCaptacionDe_(inmueble, anio, mes) {
  if (!inmueble) return 0;
  var cap = anioMesDe_(inmueble.fecha_captacion);
  if (!cap) return 0;
  var diff = (parseInt(anio, 10) * 12 + parseInt(mes, 10)) - (cap.anio * 12 + cap.mes);
  return BONO_CAPTACION[diff] || 0;
}

// Recalcula y escribe en Inmuebles la captación vigente del inmueble: la acción de
// tipo "Captación…" más reciente (por fecha; a igual fecha, la de id mayor). Si no
// queda ninguna, vacía las tres columnas. Se llama al registrar y al eliminar acciones.
function recalcularCaptacionInmueble_(idInmueble) {
  if (!idInmueble) return;
  asegurarColumnasCaptacion_();
  var caps = leerHoja(HOJAS.acciones).filter(function(a) {
    return String(a.id_inmueble || '') === String(idInmueble) && esTipoCaptacion_(a.tipo);
  });
  var mejor = null, mejorKey = -1;
  caps.forEach(function(a) {
    var am = anioMesDe_(a.fecha);
    var d = a.fecha instanceof Date ? a.fecha : new Date(String(a.fecha).indexOf('T') > -1 ? a.fecha : String(a.fecha) + 'T12:00:00');
    var t = (!isNaN(d.getTime())) ? d.getTime() : (am ? new Date(am.anio, am.mes - 1, 1).getTime() : 0);
    var idn = parseInt(String(a.id_accion || '').split('-')[1], 10) || 0;
    var key = t * 10000 + idn;
    if (key > mejorKey) { mejorKey = key; mejor = a; }
  });
  var cambios = mejor
    ? { fecha_captacion: fechaTexto_(mejor.fecha), id_asesor_captador: mejor.id_asesor || '', id_accion_captacion: mejor.id_accion || '' }
    : { fecha_captacion: '', id_asesor_captador: '', id_accion_captacion: '' };
  try { actualizarFila(HOJAS.inmuebles, 'id_inmueble', idInmueble, cambios); }
  catch (e) { /* inmueble inexistente: nada que sellar */ }
  invalidarCacheHojas([HOJAS.inmuebles]);
}

// 'yyyy-MM-dd' a partir de Date o string; devuelve el texto original si no parsea.
function fechaTexto_(valor) {
  if (valor instanceof Date && !isNaN(valor.getTime())) {
    return Utilities.formatDate(valor, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  var s = String(valor || '').trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? m[1] + '-' + m[2] + '-' + m[3] : s;
}

// ===== COLEGAJE =====
// Negocio compartido con otra inmobiliaria/agente: parte de la comisión va al colega
// y TODO lo de REDA3 (comisiones de asesores, bonificaciones, plan de pagos, cobros,
// PDFs, dashboard) se calcula sobre la parte neta. Constantes espejo en asesor.html.
var COLEGAJE_PCT_ARRIENDO = 0.30;
var COLEGAJE_PCT_VENTA = { 'Inmobiliaria': 0.5, 'Persona natural': 1 / 3 };
var TIPOS_COLEGA = ['Inmobiliaria', 'Persona natural'];
function pctColegaDe(tipoNeg, tipoColega) {
  return tipoNeg === 'arriendo' ? COLEGAJE_PCT_ARRIENDO : (COLEGAJE_PCT_VENTA[tipoColega] || 0);
}

// Valida y normaliza los campos de colegaje del payload (MUTA datos). Deriva
// pct_colega en servidor (nunca se confía del cliente). Deja SIEMPRE las claves
// presentes ('' en modalidad normal) para que actualizarFila limpie al editar
// colegaje → normal. Devuelve string de error o null.
function normalizarColegaje_(datos, tipoNeg) {
  var modalidad = String(datos.modalidad || '').trim().toUpperCase();
  if (modalidad === '' || modalidad === 'NORMAL') {
    datos.modalidad = ''; datos.tipo_colega = ''; datos.nombre_colega = ''; datos.pct_colega = '';
    return null;
  }
  if (modalidad !== 'COLEGAJE') return 'Modalidad inválida: ' + datos.modalidad;
  datos.modalidad = 'COLEGAJE';
  datos.nombre_colega = String(datos.nombre_colega || '').trim();
  if (tipoNeg === 'arriendo') {
    datos.tipo_colega = '';
  } else {
    if (TIPOS_COLEGA.indexOf(datos.tipo_colega) === -1) {
      return 'En una venta por colegaje debes indicar el tipo de colega (Inmobiliaria o Persona natural)';
    }
  }
  datos.pct_colega = pctColegaDe(tipoNeg, datos.tipo_colega);
  return null;
}

// Factor que queda para REDA3 (1 en modalidad normal o filas antiguas sin el campo).
function factorColegaDe_(fila) {
  if (!fila || String(fila.modalidad || '').toUpperCase() !== 'COLEGAJE') return 1;
  return 1 - numVal(fila.pct_colega);
}

// Fija comision_bruta y comision_oficina (neta) en datos; devuelve la neta.
// En colegaje se redondea a 2 decimales (1/3 produce dízimas); en normal no se toca
// para que los negocios de siempre queden idénticos.
function aplicarColegaje_(datos, comisionBruta) {
  var factor = factorColegaDe_(datos);
  datos.comision_bruta = comisionBruta;
  datos.comision_oficina = factor === 1 ? comisionBruta : Math.round(comisionBruta * factor * 100) / 100;
  return datos.comision_oficina;
}

// En edición, un cliente viejo (sin campo modalidad) no debe convertir un colegaje
// en normal por omisión: se heredan los campos de la fila existente.
function heredarColegajeSiFalta_(datos, filaExistente) {
  if (datos.modalidad !== undefined) return;
  datos.modalidad = filaExistente.modalidad || '';
  datos.tipo_colega = filaExistente.tipo_colega || '';
  datos.nombre_colega = filaExistente.nombre_colega || '';
}

// Actualiza una fila existente buscando por ID
function actualizarFila(nombreHoja, colId, idBuscado, datos) {
  var sheet = getSheet(nombreHoja);
  if (!sheet) throw new Error('Hoja "' + nombreHoja + '" no encontrada');
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var colIdx = indiceColumna_(headers, colId);
  if (colIdx === -1) throw new Error('Columna "' + colId + '" no encontrada en "' + nombreHoja + '"');
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][colIdx]).trim() === String(idBuscado).trim()) {
      Object.keys(datos).forEach(function(key) {
        // indiceColumna_ normaliza (trim): un encabezado con espacios ya no hace que el
        // campo se pierda en silencio.
        var ci = indiceColumna_(headers, key);
        if (ci !== -1) sheet.getRange(i + 1, ci + 1).setValue(datos[key]);
      });
      return true;
    }
  }
  throw new Error(colId + ' "' + idBuscado + '" no encontrado');
}

// Barrera dura contra duplicados por edición: si un registro nuevo trae señales de
// que el formulario venía de EDITAR un negocio existente (id del negocio en el body,
// o `datos.origen_prefill` apuntando a una fila real), se rechaza sin opción de
// confirmar. El cliente tiene sus propias guardas; ésta es la que no depende de él.
function rechazarRegistroDesdeEdicion_(body, tipoNeg) {
  var esArr = tipoNeg === 'arriendo';
  var hoja = esArr ? HOJAS.arriendos : HOJAS.ventas;
  var colId = esArr ? 'id_arriendo' : 'id_venta';
  var idBody = body[colId];
  var origen = body.datos && body.datos.origen_prefill;
  var candidatos = [idBody, origen].filter(function(x){ return x && String(x).trim() !== ''; });
  if (!candidatos.length) return null;
  var filas = leerHoja(hoja);
  for (var i = 0; i < candidatos.length; i++) {
    var idC = String(candidatos[i]).trim();
    var existe = filas.some(function(f){ return String(f[colId]) === idC; });
    if (existe) {
      return 'Este formulario venía de EDITAR ' + idC + '. No se registró nada para no duplicarlo: ' +
        'vuelve a Mis Negocios, pulsa Editar sobre ' + idC + ' y guarda desde ahí.';
    }
  }
  return null;
}

// Año de una acción comercial. La hoja Acciones no tiene columna 'año', así que se
// deriva de 'fecha'. Si la fecha falta o no parsea, retorna null (acción sin año
// determinable → se cuenta de forma indulgente para no perder acciones legítimas).
function anioDeAccion_(ac) {
  if (!ac || !ac.fecha || ac.fecha === '') return null;
  var f = new Date(ac.fecha);
  return isNaN(f.getTime()) ? null : f.getFullYear();
}

// Calcula la categoría de bonificación de un asesor en un mes/año específico.
// Usa los datos pre-cargados (datos.arriendos, ventas, comisiones, acciones, bonificaciones)
// para evitar releer las hojas.
// IMPORTANTE: filtra por mes Y año. Sin el filtro de año, meses homónimos de distintos
// años (p.ej. Junio 2025 y Junio 2026) se sumaban juntos e inflaban la bonificación.
// Retorna: { categoria, esMedio, escalon, comisionGeneradaOficina, totalRecibido, numAcciones }
function calcularCategoriaMes(idAsesor, mes, anio, datos) {
  anio = parseInt(anio, 10) || 0;
  var arriendos = datos.arriendos;
  var ventas = datos.ventas;
  var pagos = datos.pagos;
  var comisiones = datos.comisiones;
  var acciones = datos.acciones;
  var bonificaciones = datos.bonificaciones;

  // Comisiones del asesor (excluye ANULADAS por cancelación de venta)
  var misCom = comisiones.filter(function(c) {
    if (c.id_asesor !== idAsesor) return false;
    if (String(c.estado || '').toUpperCase() === 'ANULADA') return false;
    return true;
  });
  var negociosIds = misCom.map(function(c) { return c.id_negocio; });

  // Función auxiliar para sumar participación del asesor en un negocio
  function sumParticipacion(idNegocio) {
    return misCom
      .filter(function(c) { return c.id_negocio === idNegocio; })
      .reduce(function(acc, c) {
        var p = c.participacion === '' || c.participacion === null || c.participacion === undefined
          ? 1 : (Number(c.participacion) || 0);
        return acc + p;
      }, 0);
  }

  var comisionGeneradaOficina = 0;
  var totalRecibido = 0;
  var hoy = new Date();
  // Detalle por negocio de lo que compone la bonificación del mes (para mostrar
  // al asesor qué negocios suman y cuánto). Mismos números del cálculo.
  var detalleNegocios = [];

  // Mi comisión pactada en un negocio (suma de mis puntas, sin prorratear)
  function miComisionEn(idNegocio) {
    return misCom
      .filter(function(c) { return c.id_negocio === idNegocio; })
      .reduce(function(acc, c) { return acc + (Number(c.valor_comision) || 0); }, 0);
  }

  // --- Arriendos: filtran por mes del arriendo, anualizados según meses_contrato ---
  arriendos.forEach(function(a) {
    if (parseInt(a.mes, 10) !== mes) return;
    if (parseInt(a['año'], 10) !== anio) return;
    if (negociosIds.indexOf(a.id_arriendo) === -1) return;
    var meses = mesesComisionablesDe_(a);   // tope de 12 meses para el asesor
    var generadoArr = (Number(a.comision_oficina) || 0) * meses;
    var aporteArr = generadoArr * 0.5 * sumParticipacion(a.id_arriendo);
    comisionGeneradaOficina += aporteArr;
    detalleNegocios.push({
      tipo: 'arriendo',
      id_negocio: a.id_arriendo,
      id_inmueble: a.id_inmueble,
      mi_comision: miComisionEn(a.id_arriendo),
      generado_oficina: generadoArr,
      aporte: aporteArr
    });
  });

  // Pagos del mes: base de caja para las ventas y para el total recibido
  var pagosDelMes = pagos.filter(function(p) {
    if (parseInt(p.mes_pago, 10) !== mes) return false;
    if (parseInt(p['año_pago'] || p['ano_pago'], 10) !== anio) return false;
    if (!p.fecha_pago || p.fecha_pago === '') return true;
    // Comparar usando año_pago y mes_pago si la fecha no parsea bien
    var fp = fechaLocalDe_(p.fecha_pago);
    if (!fp) {
      // Fallback: si tiene año_pago y mes_pago, comparar solo año-mes
      var ap = Number(p.año_pago) || 0;
      var mp = Number(p.mes_pago) || 0;
      if (ap && mp) {
        var hoyAM = hoy.getFullYear() * 100 + (hoy.getMonth() + 1);
        return (ap * 100 + mp) <= hoyAM;
      }
      return true;
    }
    return fp <= hoy;
  });

  // --- Ventas: CAJA PURA — cada pago cuenta en la bonificación del mes en que
  // ingresa a la oficina, sin importar de qué mes sea el negocio. Igual que las
  // comisiones del asesor: si la venta se paga en 3 cuotas, cada cuota aporta a
  // la bonificación de su propio mes. (Regla validada con la gerencia.)
  var ingresadoPorVenta = {};
  pagosDelMes.forEach(function(p) {
    ingresadoPorVenta[p.id_venta] = (ingresadoPorVenta[p.id_venta] || 0) + (Number(p.valor_cobrado) || 0);
  });
  Object.keys(ingresadoPorVenta).forEach(function(idVenta) {
    if (negociosIds.indexOf(idVenta) === -1) return;
    var venta = ventas.find(function(v) { return v.id_venta === idVenta; });
    if (!venta) return;
    if (String(venta.estado_venta).toUpperCase() === 'CANCELADA') return;
    var ingresadoMes = ingresadoPorVenta[idVenta];
    var comOfiV = Number(venta.comision_oficina) || 0;
    // Tope: lo ingresado en un mes nunca supera la comisión pactada del negocio
    // (protege contra pagos duplicados en la hoja).
    if (comOfiV > 0 && ingresadoMes > comOfiV) ingresadoMes = comOfiV;
    var aporteVnt = ingresadoMes * 0.5 * sumParticipacion(idVenta);
    comisionGeneradaOficina += aporteVnt;
    detalleNegocios.push({
      tipo: 'venta',
      id_negocio: idVenta,
      id_inmueble: venta.id_inmueble,
      // Mi comisión de las cuotas de este mes (proporcional a lo ingresado)
      mi_comision: comOfiV > 0 ? miComisionEn(idVenta) * (ingresadoMes / comOfiV) : 0,
      generado_oficina: ingresadoMes,
      aporte: aporteVnt
    });
  });

  // Total recibido: arriendos del mes + ventas proporcional a pagos del mes
  misCom.forEach(function(c) {
    var arriendo = arriendos.find(function(a) { return a.id_arriendo === c.id_negocio; });
    if (arriendo && parseInt(arriendo.mes, 10) === mes && parseInt(arriendo['año'], 10) === anio) {
      totalRecibido += Number(c.valor_comision) || 0;
    }
  });

  pagosDelMes.forEach(function(p) {
    var venta = ventas.find(function(v) { return v.id_venta === p.id_venta; });
    if (!venta) return;
    if (String(venta.estado_venta).toUpperCase() === 'CANCELADA') return;
    var comOficina = Number(venta.comision_oficina) || 0;
    if (comOficina === 0) return;
    var fraccion = (Number(p.valor_cobrado) || 0) / comOficina;
    misCom.filter(function(c) { return c.id_negocio === venta.id_venta; })
      .forEach(function(c) {
        totalRecibido += (Number(c.valor_comision) || 0) * fraccion;
      });
  });

  // Acciones comerciales del mes: suma ponderada por puntaje de cada tipo
  // (cada tipo tiene su peso en TipoAccion.puntaje; tipo no encontrado → 1).
  var mapaPuntajes = construirMapaPuntajesAccion(datos.tipos_accion);
  var numAcciones = acciones.reduce(function(sum, ac) {
    if (ac.id_asesor !== idAsesor) return sum;
    if (parseInt(ac.mes, 10) !== mes) return sum;
    var anioAcc = anioDeAccion_(ac);
    if (anioAcc !== null && anioAcc !== anio) return sum; // sin fecha → se cuenta (indulgente)
    return sum + puntajeDeTipo(ac.tipo, mapaPuntajes);
  }, 0);

  // Filtrar escalones vigentes para el mes consultado y ordenar por 'orden' asc
  // (asume año actual; vigente_desde/vigente_hasta son strings YYYY-MM-DD)
  var escalones = bonificaciones.slice().sort(function(a, b) {
    return (Number(a.orden) || 0) - (Number(b.orden) || 0);
  });

  // Evaluación en cascada: el primer escalón cuyas condiciones cumple el asesor.
  // Nota: PIEDRA tiene un caso especial — si cumple acciones pero no el umbral monetario,
  // y generó comisión > 0, cae en PIEDRA con fijo medio (PIEDRA 1/2). Esto se evalúa
  // dentro del mismo paso de PIEDRA para que tenga prioridad sobre ARENA en la cascada.
  var escalonAsignado = null;
  var esMedio = false;
  for (var i = 0; i < escalones.length; i++) {
    var e = escalones[i];
    var minCom = Number(e.min_comision_oficina) || 0;
    var minAcc = Number(e.min_acciones) || 0;

    // Caso normal: cumple ambos umbrales
    if (comisionGeneradaOficina >= minCom && numAcciones >= minAcc) {
      escalonAsignado = e;
      esMedio = false;
      break;
    }

    // Caso especial PIEDRA medio: cumple acciones y generó comisión > 0 pero no llegó al umbral
    if (String(e.categoria).toUpperCase() === 'PIEDRA' &&
        Number(e.fijo_medio) > 0 &&
        numAcciones >= minAcc &&
        comisionGeneradaOficina > 0 &&
        comisionGeneradaOficina < minCom) {
      escalonAsignado = e;
      esMedio = true;
      break;
    }
  }

  // Si aún no cae en ninguno: ARENA (cumple acciones mínimas pero no comisión),
  // PISO 4% (no cumple acciones pero sí generó comisión a la oficina) o ARENA MOVEDIZA
  var categoria;
  var esPiso4 = false;
  if (escalonAsignado) {
    categoria = String(escalonAsignado.categoria).toUpperCase();
  } else {
    // Buscar fila ARENA en la tabla para usar su min_acciones
    var arenaRow = escalones.find(function(e) { return String(e.categoria).toUpperCase() === 'ARENA'; });
    var arenaMin = arenaRow ? (Number(arenaRow.min_acciones) || 5) : 5;
    if (numAcciones >= arenaMin) {
      categoria = 'ARENA';
      escalonAsignado = arenaRow || null;
    } else if (comisionGeneradaOficina > 0) {
      // Cerró venta o arriendo pero no llegó al mínimo de acciones
      // → 4% de la comisión generada a la oficina (no se persiste escalón)
      categoria = 'PISO 4%';
      escalonAsignado = null;
      esPiso4 = true;
    } else {
      categoria = 'ARENA MOVEDIZA';
      escalonAsignado = null;
    }
  }

  return {
    categoria: categoria,
    esMedio: esMedio,
    esPiso4: esPiso4,
    escalon: escalonAsignado,
    comisionGeneradaOficina: comisionGeneradaOficina,
    totalRecibido: totalRecibido,
    numAcciones: numAcciones,
    detalleNegocios: detalleNegocios
  };
}

// ===== CONTINUIDAD DE CATEGORÍA (regla del % variable) =====
// Regla de negocio: el primer mes en una categoría paga pct_variable_inicial (4%).
// Si el mes siguiente el asesor MANTIENE la misma categoría, sube a
// pct_variable_continuidad (5%). Si cambia de categoría (superior o inferior),
// la continuidad se reinicia: vuelve al inicial (4%) en la nueva categoría.
// Ej.: Junio BRONCE → 4% · Julio BRONCE → 5% · Agosto PLATA → 4%.
//
// Fuente de verdad del mes anterior: la categoría CERRADA en BonificacionesMes
// (lo que quedó liquidado/pagado). Solo si ese mes no fue liquidado se recalcula
// en vivo. PIEDRA y PIEDRA (1/2) cuentan como la misma categoría.
// Enero (mes 1) siempre arranca en inicial: la continuidad no cruza de año.
function categoriaAnteriorContinuidad_(idAsesor, mes, anio, datos) {
  if (mes <= 1) return null;
  var liq = leerHojaCache(HOJAS.bonificaciones_mes).find(function(b) {
    return b.id_asesor === idAsesor
      && parseInt(b['año'], 10) === anio
      && parseInt(b.mes, 10) === mes - 1;
  });
  if (liq && liq.categoria) {
    return String(liq.categoria).toUpperCase().replace(/\s*\(1\/2\)\s*$/, '').trim();
  }
  var ant = calcularCategoriaMes(idAsesor, mes - 1, anio, datos);
  return ant && ant.categoria ? String(ant.categoria).toUpperCase() : null;
}

// AJUSTE MANUAL — SOLO cierre julio 2026: asesores con continuidad de categoría
// desde junio que el dashboard no puede detectar (junio nunca se liquidó en
// BonificacionesMes). Liquidan con pct de continuidad (5%). Eliminar tras el cierre.
var AJUSTE_CONTINUIDAD_2026_07 = ['ASE-024', 'ASE-032', 'ASE-013']; // Mariana Rosero, Sandra Zapata, Jeisson Naranjo
function ajusteManualContinuidad_(idAsesor, mes, anio) {
  return parseInt(anio, 10) === 2026 && parseInt(mes, 10) === 7
    && AJUSTE_CONTINUIDAD_2026_07.indexOf(idAsesor) !== -1;
}

// True si `actual` (resultado de calcularCategoriaMes) repite la categoría del mes
// anterior y por tanto aplica pct_variable_continuidad. PISO 4% y categorías sin
// escalón nunca tienen continuidad.
function esContinuidad_(idAsesor, mes, anio, datos, actual) {
  if (!actual || !actual.escalon) return false;
  if (ajusteManualContinuidad_(idAsesor, mes, anio)) return true;
  var catAnt = categoriaAnteriorContinuidad_(idAsesor, mes, anio, datos);
  return catAnt !== null && catAnt === String(actual.categoria).toUpperCase();
}

// Bases de la bonificación de un asesor/mes a partir del resultado de
// calcularCategoriaMes. Único punto donde se decide % variable y fijo, usado por
// liquidarMes, mis_bonificaciones y cobrar_bonificacion (antes estaba triplicado).
// Retorna { pctVariable, fijoBase, variableBase, esContinuidad }.
function basesBonificacion_(idAsesor, mes, anio, datos, actual) {
  var esContinuidad = esContinuidad_(idAsesor, mes, anio, datos, actual);
  var pctVariable = 0, fijoBase = 0, variableBase = 0;
  if (actual.escalon) {
    pctVariable = esContinuidad
      ? (Number(actual.escalon.pct_variable_continuidad) || 0)
      : (Number(actual.escalon.pct_variable_inicial) || 0);
    fijoBase = actual.esMedio
      ? (Number(actual.escalon.fijo_medio) || 0)
      : (Number(actual.escalon.fijo) || 0);
    variableBase = actual.comisionGeneradaOficina * pctVariable;
  } else if (actual.esPiso4) {
    // PISO 4%: % de la comisión generada a la oficina, sin fijo.
    // El ajuste manual de continuidad también sube este % a 5%.
    pctVariable = ajusteManualContinuidad_(idAsesor, mes, anio) ? 0.05 : 0.04;
    fijoBase = 0;
    variableBase = actual.comisionGeneradaOficina * pctVariable;
  }
  return {
    pctVariable: pctVariable,
    fijoBase: fijoBase,
    variableBase: variableBase,
    esContinuidad: esContinuidad
  };
}

// ===== LIQUIDADO vs COBRADO (1-dic-2026) =====
// En BonificacionesMes hay filas de DOS orígenes:
//   - liquidación del gerente (liquidarMes): una fila por asesor activo, sin cobrada_en;
//   - cobro directo: el asesor pulsó "Cobrar" sin que el mes estuviera liquidado, y
//     cobrar_bonificacion creó la fila con calculado_en = cobrada_en (el mismo instante).
// Un mes está LIQUIDADO solo si el gerente lo liquidó. Que un asesor cobre NO liquida el
// mes: antes bastaba una fila de cobro para que Gestión mostrara "LIQUIDADO" (noviembre
// 2026: 5 cobros del día 30 y la dirección creyó que había liquidado a todo el equipo).
function instanteDe_(v) {
  if (v === '' || v === null || v === undefined) return NaN;
  return (v instanceof Date) ? v.getTime() : new Date(v).getTime();   // leerHojaCache devuelve texto ISO
}
function esCobroDirecto_(b) {
  if (!b || !b.cobrada_en) return false;
  var tCalc = instanteDe_(b.calculado_en), tCob = instanteDe_(b.cobrada_en);
  if (isNaN(tCalc) || isNaN(tCob)) return false;
  return Math.abs(tCalc - tCob) <= 2000;
}

// Fila con la que el gerente liquidó a ese asesor en ese mes (cobrada o no), o null si el mes
// no está liquidado para él. Las filas de cobro directo no cuentan.
function filaLiquidada_(idAsesor, anio, mes, filas) {
  var f = (filas || []).find(function(b) {
    return b.id_asesor === idAsesor
      && parseInt(b['año'], 10) === anio
      && parseInt(b.mes, 10) === mes
      && !esCobroDirecto_(b);
  });
  return f || null;
}

// Valores guardados en una fila de BonificacionesMes, en la forma que usan mis_bonificaciones
// y cobrar_bonificacion. fijo/variable/total ya traen aplicado el factor de vinculación.
function valoresDeFila_(liq) {
  var label = String(liq.categoria || '').toUpperCase().trim();
  var esMedio = /\(1\/2\)\s*$/.test(label);
  var categoria = label.replace(/\s*\(1\/2\)\s*$/, '').trim();
  return {
    categoria: categoria,
    esMedio: esMedio,
    esPiso4: categoria === 'PISO 4%',
    comisionGenerada: numVal(liq.comision_generada),
    numAcciones: numVal(liq.acciones_mes),
    fijo: numVal(liq.fijo),
    pctVariable: numVal(liq.pct_variable),
    variable: numVal(liq.variable),
    total: numVal(liq.total),
    esContinuidad: String(liq.continuidad || '').toUpperCase() === 'CONTINUA'
  };
}

// ¿Ya se puede cobrar la bonificación de ese mes/año? Un mes pasa a cobrable en su ÚLTIMO
// día; los meses anteriores (también los de años anteriores: diciembre se cobra en enero)
// siempre lo son; los futuros nunca.
function periodoCobrable_(anio, mes, hoy) {
  anio = parseInt(anio, 10); mes = parseInt(mes, 10);
  if (!anio || !mes || mes < 1 || mes > 12) return false;
  var anioHoy = hoy.getFullYear(), mesHoy = hoy.getMonth() + 1;
  var periodo = anio * 100 + mes, actual = anioHoy * 100 + mesHoy;
  if (periodo < actual) return true;
  if (periodo > actual) return false;
  return hoy.getDate() === new Date(anioHoy, mesHoy, 0).getDate();
}

// Decora el detalle por negocio de calcularCategoriaMes con nombre de inmueble
// y participantes (asesores con comisión no anulada). Compartido por
// mis_bonificaciones y bonificaciones_asesores.
function decorarDetalleNegocios_(detalleNegocios, comisiones, inmuebles, asesores) {
  var nombreInm = function(id) {
    var i = inmuebles.find(function(x) { return x.id_inmueble === id; });
    return i ? i.nombre : (id || '—');
  };
  var nombreAse = function(id) {
    var a = asesores.find(function(x) { return x.id_asesor === id; });
    return a ? a.nombre : id;
  };
  return (detalleNegocios || []).map(function(d) {
    var participantes = comisiones
      .filter(function(c) {
        return c.id_negocio === d.id_negocio && String(c.estado || '').toUpperCase() !== 'ANULADA';
      })
      .map(function(c) { return { nombre: nombreAse(c.id_asesor), punta: c.punta }; });
    return {
      tipo: d.tipo,
      id_negocio: d.id_negocio,
      inmueble: nombreInm(d.id_inmueble),
      participantes: participantes,
      mi_comision: d.mi_comision,
      generado_oficina: d.generado_oficina,
      aporte: d.aporte
    };
  });
}

// ===== LIQUIDACIÓN MENSUAL DE BONIFICACIONES =====
// Calcula la bonificación de todos los asesores activos para un año/mes dado
// y la persiste en la hoja BonificacionesMes (sobreescribe el periodo si ya existía).
// Retorna { ok, filas_escritas, asesores_procesados, errores }
function liquidarMes(anio, mes) {
  anio = parseInt(anio, 10);
  mes = parseInt(mes, 10);
  if (!anio || anio < 2020 || anio > 2100) throw new Error('Año inválido');
  if (!mes || mes < 1 || mes > 12) throw new Error('Mes inválido (1-12)');

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getSheetByName(HOJAS.bonificaciones_mes);
  if (!hoja) throw new Error('Hoja ' + HOJAS.bonificaciones_mes + ' no existe');

  // Pre-cargar datos (una sola vez, evita N lecturas)
  var datos = {
    arriendos: leerHoja(HOJAS.arriendos),
    ventas: leerHoja(HOJAS.ventas),
    pagos: leerHoja(HOJAS.pagos),
    comisiones: leerHoja(HOJAS.comisiones),
    acciones: leerHoja(HOJAS.acciones),
    tipos_accion: leerHoja(HOJAS.tipos_accion),
    bonificaciones: leerHoja(HOJAS.bonificaciones)
  };
  var asesores = leerHoja(HOJAS.asesores).filter(function(a){
    return String(a.estado || '').toLowerCase() === 'activo';
  });

  // Filas que ya existen del periodo. (1-dic-2026) Antes, si UN asesor ya había cobrado, la
  // liquidación completa se rechazaba; como el asesor puede cobrar desde el último día del
  // mes, el gerente no pudo volver a liquidar desde agosto de 2026. Ahora:
  //   - fila COBRADA      → se conserva tal cual (ya salió su cuenta de cobro en PDF);
  //   - fila sin cobrar   → se sobrescribe en su sitio con el cálculo nuevo;
  //   - asesor sin fila   → se agrega.
  asegurarColumnaCobradaEn();
  var existentes = leerHoja(HOJAS.bonificaciones_mes).filter(function(row){
    return parseInt(row['año'], 10) === anio && parseInt(row.mes, 10) === mes;
  });
  var cobradaDe = {};      // id_asesor → fila cobrada (intocable)
  var pendientesDe = {};   // id_asesor → [filas sin cobrar]
  existentes.forEach(function(row){
    if (row.cobrada_en) { if (!cobradaDe[row.id_asesor]) cobradaDe[row.id_asesor] = row; return; }
    if (!String(row.id_bonmes || '').trim()) {
      throw new Error('Hay una fila de ' + mes + '/' + anio + ' sin id_bonmes en BonificacionesMes (asesor ' +
        row.id_asesor + '). Corrígela en la hoja antes de liquidar; no se modificó nada.');
    }
    (pendientesDe[row.id_asesor] = pendientesDe[row.id_asesor] || []).push(row);
  });

  var filasEscritas = 0;
  var errores = [];
  var filasReporte = []; // detalle por asesor para el PDF que se envía por correo
  var ahora = new Date();
  var nombreDe = {};
  leerHoja(HOJAS.asesores).forEach(function(a){ nombreDe[a.id_asesor] = a.nombre; });

  // Las cobradas van al informe con los valores con los que se cobraron.
  var conservadas = 0;
  Object.keys(cobradaDe).forEach(function(idA){
    var c = cobradaDe[idA];
    conservadas++;
    filasReporte.push({
      nombre: (nombreDe[idA] || idA) + ' (ya cobrada)',
      categoria: String(c.categoria || ''),
      comision_generada: numVal(c.comision_generada),
      acciones: numVal(c.acciones_mes),
      fijo: numVal(c.fijo),
      variable: numVal(c.variable),
      total: numVal(c.total),
      continuidad: String(c.continuidad || '')
    });
  });

  asesores.forEach(function(asesor) {
    if (cobradaDe[asesor.id_asesor]) return;   // ya cobró: su fila no se toca
    try {
      var actual = calcularCategoriaMes(asesor.id_asesor, mes, anio, datos);

      // Continuidad: misma categoría que el mes anterior → 5%; cambio o primer mes → 4%
      var bases = basesBonificacion_(asesor.id_asesor, mes, anio, datos, actual);
      var esContinuidad = bases.esContinuidad;
      var pctVariable = bases.pctVariable, fijoBase = bases.fijoBase, variableBase = bases.variableBase;

      // Factor vinculación: empleado /1.3, freelance ×1
      var vinculacion = String(asesor.vinculacion || '').toLowerCase();
      var factorVinc = vinculacion === 'empleado' ? (1 / 1.3) : 1;
      var fijo = fijoBase * factorVinc;
      var variable = variableBase * factorVinc;

      var categoriaLabel = actual.categoria + (actual.esMedio ? ' (1/2)' : '');
      var continuidadLabel = actual.escalon
        ? (esContinuidad ? 'CONTINUA' : 'INICIAL')
        : 'N/A';

      var valoresFila = {
        categoria: categoriaLabel,
        comision_generada: actual.comisionGeneradaOficina,
        acciones_mes: actual.numAcciones,
        fijo: fijo,
        pct_variable: pctVariable,
        variable: variable,
        total: fijo + variable,
        continuidad: continuidadLabel,
        calculado_en: ahora
      };
      var previas = pendientesDe[asesor.id_asesor] || [];
      if (previas.length) {
        // Re-liquidación: se sobrescribe la fila que ya tenía (conserva su id_bonmes).
        actualizarFila(HOJAS.bonificaciones_mes, 'id_bonmes', String(previas[0].id_bonmes).trim(), valoresFila);
        previas[0]._usada = true;
      } else {
        agregarFila(HOJAS.bonificaciones_mes, COLUMNAS.bonificaciones_mes, Object.assign({
          id_bonmes: siguienteId(HOJAS.bonificaciones_mes, 'BNM'),
          id_asesor: asesor.id_asesor,
          'año': anio,
          mes: mes,
          fecha: new Date(anio, mes - 1, 1)
        }, valoresFila));
      }
      filasEscritas++;
      filasReporte.push({
        nombre: asesor.nombre || asesor.id_asesor,
        categoria: categoriaLabel,
        comision_generada: actual.comisionGeneradaOficina,
        acciones: actual.numAcciones,
        fijo: fijo,
        variable: variable,
        total: fijo + variable,
        continuidad: continuidadLabel
      });
    } catch (err) {
      errores.push({ id_asesor: asesor.id_asesor, error: err.message });
    }
  });

  // Filas sin cobrar que sobran: de un asesor que ya no está activo, o repetidas del mismo
  // asesor. Se borran por id con el borrado verificado (quita filtros y relee la hoja).
  Object.keys(pendientesDe).forEach(function(idA){
    pendientesDe[idA].forEach(function(row){
      if (row._usada) return;
      try {
        borrarFilasPorColumna_(HOJAS.bonificaciones_mes, 'id_bonmes', String(row.id_bonmes).trim());
      } catch (errB) {
        errores.push({ id_asesor: idA, error: 'No se pudo borrar la fila sobrante ' + row.id_bonmes + ': ' + errB.message });
      }
    });
  });

  return {
    ok: true,
    filas_escritas: filasEscritas,
    conservadas: conservadas,
    asesores_procesados: asesores.length,
    errores: errores,
    filas_reporte: filasReporte,
    anio: anio,
    mes: mes
  };
}

// Genera un PDF con la tabla de la liquidación mensual (todos los asesores) y lo envía
// por correo a gerencia (GERENTE_EMAIL) con copia a la(s) directora(s) comercial(es).
// `filas` son los objetos acumulados por liquidarMes. Retorna { enviado, total, error }.
function enviarCorreoLiquidacionMensual_(anio, mes, filas) {
  if (!filas || filas.length === 0) return { enviado: false, error: 'Sin asesores liquidados' };
  var mesesEs = ['','enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
  var nombreMes = mesesEs[mes] || String(mes);
  var titulo = 'Liquidación de bonificaciones - ' + nombreMes + ' ' + anio;
  var fmtCop = function(n){ return '$' + Number(Math.round(n)).toLocaleString('es-CO'); };

  var doc = DocumentApp.create(titulo);
  try {
    var body = doc.getBody();
    var hEmp = body.appendParagraph(EMPRESA_RAZON_SOCIAL);
    hEmp.editAsText().setBold(true);
    var hTit = body.appendParagraph(titulo.toUpperCase());
    hTit.setHeading(DocumentApp.ParagraphHeading.HEADING2);
    hTit.editAsText().setBold(true);

    var rows = [['Asesor','Categoría','Com. generada','Acciones','Fijo','Variable','Total','Continuidad']];
    var totalGeneral = 0;
    filas.forEach(function(f){
      totalGeneral += Number(f.total) || 0;
      rows.push([
        String(f.nombre || ''),
        String(f.categoria || ''),
        fmtCop(f.comision_generada),
        String(f.acciones),
        fmtCop(f.fijo),
        fmtCop(f.variable),
        fmtCop(f.total),
        String(f.continuidad || '')
      ]);
    });
    rows.push(['TOTAL','','','','','', fmtCop(totalGeneral), '']);
    var tbl = body.appendTable(rows);
    tbl.getRow(0).editAsText().setBold(true);
    tbl.getRow(rows.length - 1).editAsText().setBold(true);
    doc.saveAndClose();

    var pdf = DriveApp.getFileById(doc.getId()).getAs('application/pdf').setName(titulo + '.pdf');
    var asunto = 'Liquidación de bonificaciones ' + nombreMes + ' ' + anio;
    var cuerpo = 'Adjunto el informe de liquidación de bonificaciones del mes de ' + nombreMes + ' ' + anio + ', ' +
                 'generado automáticamente por el portal REDA3.\n\n' +
                 'Asesores liquidados: ' + filas.length + '\n' +
                 'Total bonificaciones del mes: ' + fmtCop(totalGeneral) + '\n';
    var opts = { attachments: [pdf] };
    // Copia a la(s) directora(s) comercial(es), sin duplicar el destinatario principal.
    var ccList = [];
    var emailRe = /^[^\s,]+@[^\s,]+\.[^\s,]+$/;
    emailsDirectora_().forEach(function(em){
      em = String(em || '').trim();
      if (em && em !== GERENTE_EMAIL && emailRe.test(em) && ccList.indexOf(em) === -1) ccList.push(em);
    });
    if (ccList.length) opts.cc = ccList.join(',');
    MailApp.sendEmail(GERENTE_EMAIL, asunto, cuerpo, opts);
    return { enviado: true, total: totalGeneral };
  } finally {
    // Borrar el Doc temporal pase lo que pase (el PDF ya quedó adjuntado al correo).
    try { DriveApp.getFileById(doc.getId()).setTrashed(true); } catch (_) {}
  }
}

// Respuesta JSON con CORS
function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ===== ENDPOINTS =====

// Endpoints que NO requieren sesión validada (login + catálogos básicos).
// Cualquier action fuera de esta lista debe traer id_asesor + password válidos.
var ENDPOINTS_PUBLICOS = ['login', 'catalogos', 'login_password'];

// Puentes para google.script.run (frontend servido desde la propia Web App).
// El iframe sandbox de Apps Script bloquea fetch directo, así que el cliente
// llama a estas funciones globales y aquí se reusa la lógica de doPost/doGet.
function api(body) {
  var output = doPost({ postData: { contents: JSON.stringify(body || {}) } });
  return JSON.parse(output.getContent());
}
function apiGet(params) {
  var output = doGet({ parameter: params || {} });
  // Si no viene action, doGet devuelve HtmlOutput; aquí asumimos params.action existe.
  return JSON.parse(output.getContent());
}

// Valida que el id_asesor + password coincidan con la hoja Asesores.
// Retorna null si OK, mensaje de error si falla.
function validarSesion(idAsesor, password) {
  if (!idAsesor || !password) return 'Sesión inválida: faltan credenciales';
  var asesor = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === idAsesor; });
  if (!asesor) return 'Sesión inválida: asesor no existe';
  if (!asesor.password || String(asesor.password) !== String(password)) {
    return 'Sesión inválida: credenciales incorrectas';
  }
  return null;
}

// Roles con poderes de gestión: gerencia y dirección comercial.
// La directora comercial (rol "directora") VE y GESTIONA todo lo del gerente (todos los
// negocios, bonificaciones por asesor, acciones, editar/cancelar/eliminar, pagos y cobros),
// pero NO puede: marcar pagado, liquidar el mes ni correr los setup. Para eso está esGerente_.
function esGestor_(asesor) {
  if (!asesor) return false;
  var rol = String(asesor.rol || '').toLowerCase();
  return rol === 'gerente' || rol === 'directora';
}

// SOLO el gerente (Germán Zuluaga, ASE-055). Más estricto que esGestor_: la directora
// comercial comparte los permisos de gestión, pero estas acciones son exclusivas del gerente:
//   - marcar_pagado            (marcar/quitar comisiones pagadas de un negocio o hito)
//   - liquidar_bonificaciones  (recalcula y sobrescribe el mes de TODOS los asesores)
//   - setup_cobros_arriendo / setup_puntajes_accion (one-shot que reescriben catálogos)
function esGerente_(asesor) {
  if (!asesor) return false;
  return String(asesor.rol || '').toLowerCase() === 'gerente';
}

// Gestor (gerente/directora) O asesor que figura en las Comisiones del negocio.
// Incluye filas ANULADAS para no perder acceso tras una cancelación/reedición previa.
function puedeGestionarNegocio_(asesor, idNegocio) {
  if (!asesor) return false;
  if (esGestor_(asesor)) return true;
  return leerHoja(HOJAS.comisiones).some(function(c){
    return String(c.id_negocio) === String(idNegocio) && c.id_asesor === asesor.id_asesor;
  });
}

// Correos de la(s) directora(s) comercial(es): asesores con rol "directora" que tengan email.
// Se usa para que las cuentas de cobro también lleguen a la dirección comercial.
function emailsDirectora_() {
  return leerHoja(HOJAS.asesores)
    .filter(function(a){ return String(a.rol || '').toLowerCase() === 'directora' && a.email; })
    .map(function(a){ return String(a.email).trim(); })
    .filter(Boolean);
}

// Construye la cadena CC de una cuenta de cobro: asesor + directora(s), sin el gerente
// (que va como destinatario principal). Limpia correos mal formados y evita comas
// internas que romperían el join. Devuelve '' si no hay copias válidas.
function ccCobro_(asesorEmail) {
  var lista = [];
  var emailRe = /^[^\s,]+@[^\s,]+\.[^\s,]+$/;
  function add(em){
    em = String(em || '').trim();
    if (em && em !== GERENTE_EMAIL && emailRe.test(em) && lista.indexOf(em) === -1) lista.push(em);
  }
  add(asesorEmail);
  emailsDirectora_().forEach(add);
  return lista.join(',');
}

function doGet(e) {
  // Sin candado: doGet solo sirve el HTML y acciones de lectura. El candado global
  // queda reservado a las escrituras (doPost); así abrir la app nunca se bloquea
  // detrás de un cálculo o liquidación en curso.
  try {
    // Manejo seguro de parámetros (a veces e o e.parameter pueden venir vacíos)
    var params = {};
    if (e && e.parameter) {
      params = e.parameter;
    } else if (e && e.queryString) {
      // Parsear manualmente si parameter viene vacío
      e.queryString.split('&').forEach(function(pair) {
        var kv = pair.split('=');
        params[decodeURIComponent(kv[0])] = decodeURIComponent(kv[1] || '');
      });
    }
    var action = params.action || '';

    // --- SERVIR LA PÁGINA: si no viene action, devolver el HTML del frontend ---
    // Permite que la web app entregue tanto el HTML como las llamadas API desde la misma URL.
    // Requiere un archivo HTML en el proyecto Apps Script llamado "asesor" (sin extensión).
    if (!action) {
      return HtmlService.createHtmlOutputFromFile('asesor')
        .setTitle('REDA3 — Portal de Asesores')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    }

    // Validar sesión para cualquier endpoint que no sea público
    if (ENDPOINTS_PUBLICOS.indexOf(action) === -1) {
      var errSesGet = validarSesion(params.id_asesor, params.password);
      if (errSesGet) return jsonResponse({ ok: false, error: errSesGet });
    }

    return dispatchGet(params);

  } catch (err) {
    return jsonResponse({ ok: false, error: err.message, stack: err.stack });
  }
}

// Despacha las acciones de LECTURA (las mismas que entran por doGet). Se extrae para
// reusarla desde doPost cuando el frontend envía las lecturas por POST (credenciales en
// el cuerpo, no en la URL → no quedan en logs). NO toma lock: lo gestiona quien la llama.
function dispatchGet(params) {
  var e = null; // compat: el bloque de "acción no reconocida" referencia 'e'
  var action = params.action || '';

    // --- LOGIN: devuelve SOLO lista para el dropdown (sin passwords ni datos sensibles) ---
    if (action === 'login') {
      var asesores = leerHojaCache(HOJAS.asesores);
      var listado = asesores.map(function(a){
        return {
          id_asesor: a.id_asesor,
          nombre: a.nombre,
          estado: a.estado,
          vinculacion: a.vinculacion
        };
      });
      return jsonResponse({ ok: true, asesores: listado });
    }

    // --- CATALOGOS: devuelve todos los catálogos para los selects ---
    if (action === 'catalogos') {
      // Sólo clientes activos (activo != FALSE) para los selects del formulario
      var clientesCat = leerHojaCache(HOJAS.clientes).filter(function(c){
        var a = c.activo;
        if (a === false || String(a).toUpperCase() === 'FALSE') return false;
        return true;
      });
      return jsonResponse({
        ok: true,
        inmuebles: leerHojaCache(HOJAS.inmuebles),
        clientes: clientesCat,
        oficinas: leerHojaCache(HOJAS.oficina),
        origenes: leerHojaCache(HOJAS.origen),
        zonas: leerHojaCache(HOJAS.zona),
        tipos_accion: leerHojaCache(HOJAS.tipos_accion)
      });
    }

    // --- MIS NEGOCIOS: todo lo del asesor ---
    if (action === 'mis_negocios') {
      var idAsesor = params.id_asesor || '';
      if (!idAsesor) return jsonResponse({ ok: false, error: 'Falta id_asesor' });

      var arriendos = leerHojaCache(HOJAS.arriendos);
      var ventas = leerHojaCache(HOJAS.ventas);
      var pagos = leerHojaCache(HOJAS.pagos);
      var comisiones = leerHojaCache(HOJAS.comisiones);
      var inmuebles = leerHojaCache(HOJAS.inmuebles);
      var clientes = leerHojaCache(HOJAS.clientes);
      var partes = leerHojaCache(HOJAS.partes);

      var misComisiones = comisiones.filter(function(c) { return c.id_asesor === idAsesor; });
      var misNegocioIds = misComisiones.map(function(c) { return c.id_negocio; });

      // Los negocios cancelados no se devuelven: para el asesor "simplemente no aparecen".
      var misArriendos = arriendos.filter(function(a) {
        return misNegocioIds.indexOf(a.id_arriendo) !== -1
          && String(a.estado_arriendo || '').toUpperCase() !== 'CANCELADO';
      });
      var misVentas = ventas.filter(function(v) {
        return misNegocioIds.indexOf(v.id_venta) !== -1
          && String(v.estado_venta || '').toUpperCase() !== 'CANCELADA';
      });
      var misVentaIds = misVentas.map(function(v) { return v.id_venta; });
      var misPagos = pagos.filter(function(p) { return misVentaIds.indexOf(p.id_venta) !== -1; });
      var misPartes = partes.filter(function(p) { return misNegocioIds.indexOf(p.id_negocio) !== -1; });
      var misArriendoIds = misArriendos.map(function(a) { return a.id_arriendo; });
      var misCobros = leerHojaCache(HOJAS.cobros_arriendo)
        .filter(function(c){ return misArriendoIds.indexOf(c.id_arriendo) !== -1; });

      // Calcular flag p.efectuado para cada pago (antes lo hacía server.js como proxy)
      var hoyMN = new Date();
      var hoyAM = hoyMN.getFullYear() * 12 + (hoyMN.getMonth() + 1);
      misPagos.forEach(function(p) {
        if (!p.fecha_pago || p.fecha_pago === '') {
          p.efectuado = true;
          return;
        }
        var fp = fechaLocalDe_(p.fecha_pago);
        if (!fp) {
          var ap = Number(p['año_pago']) || Number(p['ano_pago']) || 0;
          var mp = Number(p.mes_pago) || 0;
          p.efectuado = (ap && mp) ? ((ap * 12 + mp) <= hoyAM) : true;
        } else {
          p.efectuado = fp <= hoyMN;
        }
      });

      // Comisiones de TODOS los asesores en mis negocios (para mostrar quién
      // participó, con qué punta y %). Por privacidad se omite valor_comision
      // en las filas de otros asesores; el propio ya viaja en `comisiones`.
      var comisionesNegocio = comisiones
        .filter(function(c) {
          return misNegocioIds.indexOf(c.id_negocio) !== -1
            && String(c.estado || '').toUpperCase() !== 'ANULADA';
        })
        .map(function(c) {
          return {
            id_asesor: c.id_asesor, id_negocio: c.id_negocio,
            punta: c.punta, participacion: c.participacion,
            valor_comision: c.id_asesor === idAsesor ? c.valor_comision : ''
          };
        });

      return jsonResponse({
        ok: true,
        arriendos: misArriendos,
        ventas: misVentas,
        pagos: misPagos,
        comisiones: misComisiones,
        inmuebles: inmuebles,
        clientes: clientes,
        partes: misPartes,
        cobros_arriendo: misCobros,
        comisiones_negocio: comisionesNegocio,
        origen: leerHojaCache(HOJAS.origen),
        oficina: leerHojaCache(HOJAS.oficina),
        asesores: leerHojaCache(HOJAS.asesores).map(function(a) {
          return { id_asesor: a.id_asesor, nombre: a.nombre };
        })
      });
    }

    // --- SIGUIENTE ID ---
    if (action === 'siguiente_id') {
      var tipo = params.tipo || '';
      var prefijos = { arriendos: 'ARR', ventas: 'VNT', inmuebles: 'INM', clientes: 'CLI', pagos: 'PAG', partes: 'PRT' };
      var hoja = HOJAS[tipo];
      var prefijo = prefijos[tipo];
      if (!hoja || !prefijo) return jsonResponse({ ok: false, error: 'Tipo inválido' });
      return jsonResponse({ ok: true, id: siguienteId(hoja, prefijo) });
    }

    // --- MIS BONIFICACIONES: calcula bonificación del mes para un asesor ---
    if (action === 'mis_bonificaciones') {
      var idAsesorB = params.id_asesor || '';
      var mesB = parseInt(params.mes || '0', 10);
      var anioB = parseInt(params['año'] || params.anio || '0', 10) || (new Date()).getFullYear();
      if (!idAsesorB || !mesB) return jsonResponse({ ok: false, error: 'Faltan parámetros (id_asesor, mes)' });

      var datosBon = {
        arriendos: leerHojaCache(HOJAS.arriendos),
        ventas: leerHojaCache(HOJAS.ventas),
        pagos: leerHojaCache(HOJAS.pagos),
        comisiones: leerHojaCache(HOJAS.comisiones),
        acciones: leerHojaCache(HOJAS.acciones),
        tipos_accion: leerHojaCache(HOJAS.tipos_accion),
        bonificaciones: leerHojaCache(HOJAS.bonificaciones)
      };

      // Cargar asesor para conocer la vinculación (Empleado vs Freelance)
      var asesorB = leerHojaCache(HOJAS.asesores).find(function(a){ return a.id_asesor === idAsesorB; });
      var vinculacion = asesorB ? String(asesorB.vinculacion || '').toLowerCase() : '';
      // Empleado: el total se divide por 1.3 (G41 del Excel Comisiones.xlsx)
      var factorVinc = vinculacion === 'empleado' ? (1 / 1.3) : 1;

      // Categoría del mes actual
      var actual = calcularCategoriaMes(idAsesorB, mesB, anioB, datosBon);

      // Determinar pct_variable según continuidad con el mes anterior
      // (usa la categoría cerrada en BonificacionesMes; ver esContinuidad_)
      var catAnterior = categoriaAnteriorContinuidad_(idAsesorB, mesB, anioB, datosBon);
      var basesB = basesBonificacion_(idAsesorB, mesB, anioB, datosBon, actual);
      var esContinuidad = basesB.esContinuidad;
      var pctVariable = basesB.pctVariable;
      var fijoBase = basesB.fijoBase;
      var variableBase = basesB.variableBase;

      // Aplicar factor de vinculación (empleado: ÷1.3; freelance: ×1)
      var fijo = fijoBase * factorVinc;
      var variable = variableBase * factorVinc;
      var bonificacionTotal = fijo + variable;

      // Decorar el detalle por negocio con nombre de inmueble y participantes
      var detalleBon = decorarDetalleNegocios_(
        actual.detalleNegocios, datosBon.comisiones,
        leerHojaCache(HOJAS.inmuebles), leerHojaCache(HOJAS.asesores));

      // Estado del mes para este asesor. Si ya hay fila guardada (el gerente liquidó, o el
      // asesor ya cobró), lo que se muestra es LO GUARDADO: es lo que se paga. El cálculo en
      // vivo solo aplica mientras el mes sigue preliminar.
      var filasMesB = leerHojaCache(HOJAS.bonificaciones_mes).filter(function(b){
        return b.id_asesor === idAsesorB && parseInt(b['año'], 10) === anioB && parseInt(b.mes, 10) === mesB;
      });
      var filaCobradaB = filasMesB.find(function(b){ return !!b.cobrada_en; }) || null;
      var filaLiqB = filaLiquidada_(idAsesorB, anioB, mesB, filasMesB);
      var filaOficialB = filaCobradaB || filaLiqB;
      var catB = actual.categoria, esMedioB = actual.esMedio, esPiso4B = actual.esPiso4;
      var comGenB = actual.comisionGeneradaOficina, numAccB = actual.numAcciones;
      if (filaOficialB) {
        var vB = valoresDeFila_(filaOficialB);
        catB = vB.categoria; esMedioB = vB.esMedio; esPiso4B = vB.esPiso4;
        comGenB = vB.comisionGenerada; numAccB = vB.numAcciones;
        fijo = vB.fijo; variable = vB.variable; bonificacionTotal = vB.total;
        pctVariable = vB.pctVariable; esContinuidad = vB.esContinuidad;
        fijoBase = factorVinc ? fijo / factorVinc : fijo;
        variableBase = factorVinc ? variable / factorVinc : variable;
      }

      return jsonResponse({
        ok: true,
        mes: mesB,
        'año': anioB,
        comision_generada_oficina: comGenB,
        total_recibido: actual.totalRecibido,
        num_acciones: numAccB,
        categoria: catB,
        es_medio: esMedioB,
        es_piso4: esPiso4B,
        bonificacion_fija: fijo,
        bonificacion_variable: variable,
        bonificacion_total: bonificacionTotal,
        bonificacion_fija_freelance: fijoBase,
        bonificacion_variable_freelance: variableBase,
        bonificacion_total_freelance: fijoBase + variableBase,
        vinculacion: asesorB ? asesorB.vinculacion : '',
        factor_vinculacion: factorVinc,
        pct_variable: pctVariable,
        es_continuidad: esContinuidad,
        categoria_mes_anterior: catAnterior,
        liquidado: !!filaLiqB,
        cobrada: !!filaCobradaB,
        cobrada_en: filaCobradaB ? filaCobradaB.cobrada_en : '',
        cobrable: periodoCobrable_(anioB, mesB, new Date()),
        detalle: detalleBon
      });
    }

    // --- BONIFICACIONES DE TODOS LOS ASESORES (solo gerente/directora) ---
    // Tabla por asesor para un año/mes: si el periodo ya se liquidó devuelve lo
    // persistido en BonificacionesMes; si no, calcula un preliminar en vivo.
    if (action === 'bonificaciones_asesores') {
      var idAsesorBA = params.id_asesor || '';
      var asesoresBA = leerHojaCache(HOJAS.asesores);
      var solicitanteBA = asesoresBA.find(function(a){ return a.id_asesor === idAsesorBA; });
      if (!esGestor_(solicitanteBA)) {
        return jsonResponse({ ok:false, error:'Sólo gerencia o dirección comercial pueden ver esta información' });
      }
      var mesBA = parseInt(params.mes || '0', 10);
      var anioBA = parseInt(params['año'] || params.anio || '0', 10) || (new Date()).getFullYear();
      if (!mesBA || mesBA < 1 || mesBA > 12) return jsonResponse({ ok:false, error:'Mes inválido' });

      var datosBA = {
        arriendos: leerHojaCache(HOJAS.arriendos),
        ventas: leerHojaCache(HOJAS.ventas),
        pagos: leerHojaCache(HOJAS.pagos),
        comisiones: leerHojaCache(HOJAS.comisiones),
        acciones: leerHojaCache(HOJAS.acciones),
        tipos_accion: leerHojaCache(HOJAS.tipos_accion),
        bonificaciones: leerHojaCache(HOJAS.bonificaciones)
      };
      var liqRowsBA = leerHojaCache(HOJAS.bonificaciones_mes).filter(function(b){
        return parseInt(b['año'], 10) === anioBA && parseInt(b.mes, 10) === mesBA;
      });
      var activosBA = asesoresBA.filter(function(a){
        return String(a.estado || '').toLowerCase() === 'activo';
      });
      var inmueblesBA = leerHojaCache(HOJAS.inmuebles);

      var filasBA = activosBA.map(function(a) {
        var liq = liqRowsBA.find(function(b){ return b.id_asesor === a.id_asesor; });
        if (liq) {
          // Los valores oficiales salen de BonificacionesMes; el detalle por negocio
          // no se persiste, así que se recalcula en vivo solo como información.
          var detalleLiq = [];
          try {
            var recalcBA = calcularCategoriaMes(a.id_asesor, mesBA, anioBA, datosBA);
            detalleLiq = decorarDetalleNegocios_(recalcBA.detalleNegocios, datosBA.comisiones, inmueblesBA, asesoresBA);
          } catch (eDet) {}
          return {
            id_asesor: a.id_asesor, nombre: a.nombre, vinculacion: a.vinculacion,
            categoria: liq.categoria, comision_generada: Number(liq.comision_generada) || 0,
            acciones: Number(liq.acciones_mes) || 0, pct_variable: Number(liq.pct_variable) || 0,
            fijo: Number(liq.fijo) || 0, variable: Number(liq.variable) || 0,
            total: Number(liq.total) || 0, continuidad: liq.continuidad || '',
            liquidado: !esCobroDirecto_(liq), guardado: true, cobrada: !!liq.cobrada_en,
            detalle: detalleLiq, detalle_recalculado: true
          };
        }
        var actualBA = calcularCategoriaMes(a.id_asesor, mesBA, anioBA, datosBA);
        var basesBA = basesBonificacion_(a.id_asesor, mesBA, anioBA, datosBA, actualBA);
        var factorBA = String(a.vinculacion || '').toLowerCase() === 'empleado' ? (1 / 1.3) : 1;
        return {
          id_asesor: a.id_asesor, nombre: a.nombre, vinculacion: a.vinculacion,
          categoria: actualBA.categoria + (actualBA.esMedio ? ' (1/2)' : ''),
          comision_generada: actualBA.comisionGeneradaOficina,
          acciones: actualBA.numAcciones, pct_variable: basesBA.pctVariable,
          fijo: basesBA.fijoBase * factorBA, variable: basesBA.variableBase * factorBA,
          total: (basesBA.fijoBase + basesBA.variableBase) * factorBA,
          continuidad: actualBA.escalon ? (basesBA.esContinuidad ? 'CONTINUA' : 'INICIAL') : 'N/A',
          liquidado: false, guardado: false, cobrada: false,
          detalle: decorarDetalleNegocios_(actualBA.detalleNegocios, datosBA.comisiones, inmueblesBA, asesoresBA),
          detalle_recalculado: false
        };
      });

      // LIQUIDADO = el gerente liquidó el mes. Las filas que dejó un asesor al cobrar por su
      // cuenta NO liquidan el mes: solo se cuentan aparte (cobradas).
      return jsonResponse({
        ok: true, mes: mesBA, 'año': anioBA,
        liquidado: liqRowsBA.some(function(b){ return !esCobroDirecto_(b); }),
        cobradas: liqRowsBA.filter(function(b){ return !!b.cobrada_en; }).length,
        filas: filasBA,
        total_mes: filasBA.reduce(function(s, f){ return s + (Number(f.total) || 0); }, 0)
      });
    }

    // --- MIS ACCIONES ---
    if (action === 'mis_acciones') {
      var idAsesorA = params.id_asesor || '';
      var mesA = params.mes ? parseInt(params.mes, 10) : null;
      var verTodosA = params.ver_todos === '1' || params.ver_todos === 1 || params.ver_todos === true;
      var todasAcciones = leerHojaCache(HOJAS.acciones);
      var asesoresA = leerHojaCache(HOJAS.asesores);
      var solicitanteA = asesoresA.find(function(a){ return a.id_asesor === idAsesorA; });
      // Gerente/directora pueden ver TODAS las acciones (de todos los asesores).
      var gestorA = verTodosA && esGestor_(solicitanteA);
      var nombrePorId = {};
      asesoresA.forEach(function(a){ nombrePorId[a.id_asesor] = a.nombre; });
      var filt = todasAcciones.filter(function(a) {
        if (!gestorA && a.id_asesor !== idAsesorA) return false;
        if (mesA && parseInt(a.mes, 10) !== mesA) return false;
        return true;
      }).map(function(a){
        return Object.assign({}, a, { asesor_nombre: nombrePorId[a.id_asesor] || a.id_asesor });
      });
      return jsonResponse({ ok: true, acciones: filt, es_gestor: !!gestorA });
    }

    // --- TODOS LOS NEGOCIOS (gerencia o dirección comercial) ---
    if (action === 'todos_negocios') {
      var idAsesorG = params.id_asesor || '';
      // Verificar que tenga rol de gestión (gerente o directora)
      var asesoresG = leerHojaCache(HOJAS.asesores);
      var asesorG = asesoresG.find(function(a) { return a.id_asesor === idAsesorG; });
      if (!esGestor_(asesorG)) {
        return jsonResponse({ ok: false, error: 'Acceso denegado' });
      }
      return jsonResponse({
        ok: true,
        arriendos: leerHojaCache(HOJAS.arriendos),
        ventas: leerHojaCache(HOJAS.ventas),
        pagos: leerHojaCache(HOJAS.pagos),
        comisiones: leerHojaCache(HOJAS.comisiones),
        inmuebles: leerHojaCache(HOJAS.inmuebles),
        clientes: leerHojaCache(HOJAS.clientes),
        partes: leerHojaCache(HOJAS.partes),
        cobros_arriendo: leerHojaCache(HOJAS.cobros_arriendo),
        ppto: leerHojaCache(HOJAS.ppto),
        acciones: leerHojaCache(HOJAS.acciones),
        oficina: leerHojaCache(HOJAS.oficina),
        origen: leerHojaCache(HOJAS.origen),
        zona: leerHojaCache(HOJAS.zona),
        bonificaciones_mes: leerHojaCache(HOJAS.bonificaciones_mes),
        bonificaciones: leerHojaCache(HOJAS.bonificaciones),
        asesores: asesoresG.map(function(a) { return { id_asesor: a.id_asesor, nombre: a.nombre, estado: a.estado, rol: a.rol }; })
      });
    }

    // --- COBROS DE UN ARRIENDO (lectura) ---
    if (action === 'mis_cobros_arriendo') {
      var idArrCob = params.id_arriendo || '';
      if (!idArrCob) return jsonResponse({ ok:false, error:'Falta id_arriendo' });
      var cobrosArr = leerHojaCache(HOJAS.cobros_arriendo)
        .filter(function(c){ return String(c.id_arriendo) === String(idArrCob); });
      return jsonResponse({ ok:true, cobros: cobrosArr });
    }

    // --- VERIFICAR DUPLICADO ---
    if (action === 'verificar_duplicado') {
      var tipoDup = params.tipo || '';
      var idInmueble = params.id_inmueble || '';
      var mesDup = params.mes || '';
      // compradores/vendedores pueden venir como CSV: "CLI-001,CLI-003"
      var compradoresCSV = params.id_comprador || '';
      var compradoresList = compradoresCSV
        ? String(compradoresCSV).split(',').map(function(s){ return s.trim(); }).filter(Boolean)
        : [];
      var hojaDup = tipoDup === 'arriendos' ? HOJAS.arriendos : HOJAS.ventas;
      var datosDup = leerHojaCache(hojaDup);
      var duplicado = null;

      // Los negocios cancelados no cuentan como duplicado (deben poder recrearse)
      function noCancelado(d){
        var e = String(d.estado_arriendo || d.estado_venta || '').toUpperCase();
        return e !== 'CANCELADO' && e !== 'CANCELADA';
      }

      // 1) Duplicado por inmueble + mes
      for (var i = 0; i < datosDup.length; i++) {
        var d = datosDup[i];
        if (String(d.id_inmueble) === String(idInmueble) && String(d.mes) === String(mesDup) && noCancelado(d)) {
          duplicado = d;
          break;
        }
      }

      // 2) Duplicado por inmueble + comprador (ventas): usa hoja Partes
      if (!duplicado && tipoDup === 'ventas' && compradoresList.length > 0) {
        var partesAll = leerHojaCache(HOJAS.partes);
        var ventasConInm = datosDup.filter(function(v){
          return String(v.id_inmueble) === String(idInmueble) && noCancelado(v);
        });
        for (var vi = 0; vi < ventasConInm.length && !duplicado; vi++) {
          var compsVenta = partesAll.filter(function(p){
            return String(p.id_negocio) === String(ventasConInm[vi].id_venta) && p.rol === 'comprador';
          }).map(function(p){ return String(p.id_cliente); });
          for (var ci = 0; ci < compradoresList.length; ci++) {
            if (compsVenta.indexOf(compradoresList[ci]) !== -1) { duplicado = ventasConInm[vi]; break; }
          }
        }
      }

      return jsonResponse({ ok: true, duplicado: !!duplicado, negocio: duplicado });
    }

    // Si no se reconoce, mostrar debug
    return jsonResponse({
      ok: false,
      error: 'Acción no reconocida: ' + action,
      debug: { params: params, hasE: !!e, hasParam: !!(e && e.parameter), queryString: e ? e.queryString : 'sin e' }
    });
}

function doPost(e) {
  // Parseo, sesión, lecturas y login corren SIN candado: son de solo lectura y no
  // deben quedar bloqueados detrás de una escritura o cálculo largo. El candado
  // global se toma únicamente para las acciones que escriben en las hojas.
  var body, action;
  AVISOS_OP_ = [];
  try {
    body = JSON.parse(e.postData.contents);
    action = body.action || '';

    // Validar sesión para cualquier endpoint que no sea público
    if (ENDPOINTS_PUBLICOS.indexOf(action) === -1) {
      var errSesPost = validarSesion(body.id_asesor, body.password);
      if (errSesPost) return jsonResponse({ ok: false, error: errSesPost });
    }

    // Lecturas enviadas por POST (credenciales en el cuerpo, NO en la URL → no quedan en
    // logs de navegador/servidor/proxy). Se delegan al mismo despachador de doGet.
    var READ_ACTIONS = ['login','catalogos','mis_negocios','siguiente_id','mis_bonificaciones',
                        'mis_acciones','todos_negocios','mis_cobros_arriendo','verificar_duplicado',
                        'bonificaciones_asesores'];
    if (READ_ACTIONS.indexOf(action) !== -1) {
      return dispatchGet(body);
    }

    // --- LOGIN CON CONTRASEÑA ---
    // body: { action, id_asesor, password }
    // Devuelve el asesor (sin password) si las credenciales son válidas
    if (action === 'login_password') {
      var idLog = body.id_asesor || '';
      var pwdLog = body.password || '';
      if (!idLog || !pwdLog) return jsonResponse({ ok:false, error:'Ingrese asesor y contraseña' });
      var asesoresLog = leerHoja(HOJAS.asesores);
      var found = asesoresLog.find(function(a){ return a.id_asesor === idLog; });
      if (!found) return jsonResponse({ ok:false, error:'Asesor no encontrado' });
      if (!found.password || String(found.password).trim() === '') {
        return jsonResponse({ ok:false, error:'Este asesor aún no tiene contraseña asignada. Contacta al administrador.' });
      }
      if (String(found.password) !== String(pwdLog)) {
        return jsonResponse({ ok:false, error:'Contraseña incorrecta' });
      }
      // Eliminar password del objeto antes de devolverlo
      var safe = {};
      Object.keys(found).forEach(function(k){ if (k !== 'password') safe[k] = found[k]; });
      return jsonResponse({ ok:true, asesor: safe });
    }
  } catch (errLectura) {
    return jsonResponse({ ok: false, error: errLectura.message, stack: errLectura.stack });
  }

  // A partir de aquí solo hay escrituras: candado global para serializarlas entre sí.
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    // --- REGISTRAR ARRIENDO ---
    if (action === 'registrar_arriendo') {
      const datos = body.datos;
      // Barrera dura anti-duplicados: un formulario que venía de EDITAR un negocio
      // existente nunca puede registrarse como negocio nuevo (sin opción de confirmar).
      var errPreA = rechazarRegistroDesdeEdicion_(body, 'arriendo');
      if (errPreA) { lock.releaseLock(); return jsonResponse({ ok:false, error: errPreA }); }
      delete datos.origen_prefill;
      // Año automático
      if (!datos['año']) datos['año'] = new Date().getFullYear();

      // Validar valores no negativos
      if (numVal(datos.valor_canon) < 0 || numVal(datos.administracion) < 0 || numVal(datos.pct_comision_oficina) < 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Canon, administración y porcentaje de comisión no pueden ser negativos' });
      }
      if (numVal(datos.valor_canon) === 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'El valor del canon debe ser mayor a 0' });
      }

      // Integridad referencial del inmueble
      var inmRef = leerHoja(HOJAS.inmuebles);
      var cliRef = leerHoja(HOJAS.clientes);
      var inmArr = inmRef.find(function(i){ return String(i.id_inmueble) === String(datos.id_inmueble); });
      if (!inmArr) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Inmueble "' + datos.id_inmueble + '" no existe' });
      }
      if (String(inmArr.estado || '').toLowerCase() === 'inactivo') {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'El inmueble "' + datos.id_inmueble + '" está inactivo. Reactívelo antes de registrar un arriendo.' });
      }

      // Retrocompat: si no vienen partes[] pero sí id_arrendador/id_arrendatario legacy, convertir
      var partesArr = body.partes;
      if ((!partesArr || partesArr.length === 0) && (datos.id_arrendador || datos.id_arrendatario)) {
        partesArr = [];
        if (datos.id_arrendador) partesArr.push({ rol:'arrendador', id_cliente:datos.id_arrendador, participacion_pct:1 });
        if (datos.id_arrendatario) partesArr.push({ rol:'arrendatario', id_cliente:datos.id_arrendatario, participacion_pct:1 });
      }

      // Bloquear duplicado: mismo inmueble + mes + año
      var arrExist = leerHoja(HOJAS.arriendos);
      var dup = arrExist.find(function(a){
        return String(a.id_inmueble) === String(datos.id_inmueble)
            && String(a.mes) === String(datos.mes)
            && String(a['año']) === String(datos['año'])
            && String(a.estado_arriendo || '').toUpperCase() !== 'CANCELADO';
      });
      if (dup) {
        lock.releaseLock();
        return jsonResponse({
          ok:false,
          error:'Ya existe un arriendo para este inmueble en ' + datos.mes + '/' + datos['año'] + ' (' + dup.id_arriendo + ')',
          duplicado: dup
        });
      }

      // Generar ID
      datos.id_arriendo = siguienteId(HOJAS.arriendos, 'ARR');
      // Colegaje: valida/normaliza y deriva pct_colega en servidor
      var errColA = normalizarColegaje_(datos, 'arriendo');
      if (errColA) { lock.releaseLock(); return jsonResponse({ ok:false, error: errColA }); }
      // Calcular comisión sobre canon + administración (consistente con frontend);
      // comision_oficina = parte NETA de REDA3 (bruta × factor colegaje), comision_bruta = total
      var canonTotalArr = numVal(datos.valor_canon) + numVal(datos.administracion);
      aplicarColegaje_(datos, canonTotalArr * numVal(datos.pct_comision_oficina));
      // Bono de captación (+2 pp / +1 pp) derivado del inmueble, no del cliente
      datos.bono_captacion_pct = bonoCaptacionDe_(inmArr, datos['año'], datos.mes);
      // Meses del contrato: obligatorio. El frontend lo valida; acá se rechaza
      // si falta para evitar registros sin duración (requerido por CobrosArriendo).
      var mesesContratoNum = parseInt(datos.meses_contrato, 10);
      if (!mesesContratoNum || mesesContratoNum <= 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'meses_contrato es obligatorio y debe ser un entero positivo' });
      }
      datos.meses_contrato = mesesContratoNum;

      // Validar y guardar partes (arrendador + arrendatario, suma=100% por rol)
      var errPartes = validarYGuardarPartes(
        datos.id_arriendo, 'arriendo', ['arrendador','arrendatario'], partesArr, cliRef
      );
      if (errPartes) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error: errPartes });
      }

      // Validar comisiones ANTES de escribir nada
      var errComArr = validarComisionesAsesores(body.comisiones_asesores, leerHoja(HOJAS.asesores));
      if (errComArr) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error: errComArr });
      }

      // Validar coherencia de referidos
      var errRefArr = validarReferidos(datos);
      if (errRefArr) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error: errRefArr });
      }

      // Guardar arriendo
      asegurarColumnasColegaje_();
      agregarFila(HOJAS.arriendos, COLUMNAS.arriendos, datos);

      // Auto-generar cobros proyectados (uno por cada mes del contrato)
      try { generarCobrosProyectados(datos); } catch(eCob) { /* no bloquear el registro si falla */ }

      // Guardar comisiones de los asesores (filasComisiones_ colapsa repetidos por
      // id_asesor+punta: un mismo asesor nunca queda dos veces en la misma punta)
      filasComisiones_(datos.id_arriendo, body.comisiones_asesores).forEach(function(fila){
        agregarFila(HOJAS.comisiones, COLUMNAS.comisiones, fila);
      });

      invalidarCacheHojas([HOJAS.arriendos, HOJAS.comisiones, HOJAS.partes, HOJAS.cobros_arriendo]);
      lock.releaseLock();
      return jsonResponse({ ok: true, id: datos.id_arriendo, mensaje: 'Arriendo registrado' });
    }

    // --- REGISTRAR VENTA ---
    if (action === 'registrar_venta') {
      const datos = body.datos;
      // Barrera dura anti-duplicados: un formulario que venía de EDITAR un negocio
      // existente nunca puede registrarse como negocio nuevo (sin opción de confirmar).
      var errPreV = rechazarRegistroDesdeEdicion_(body, 'venta');
      if (errPreV) { lock.releaseLock(); return jsonResponse({ ok:false, error: errPreV }); }
      delete datos.origen_prefill;
      if (!datos['año']) datos['año'] = new Date().getFullYear();

      // Validar valores no negativos
      if (numVal(datos.valor_base_comision) < 0 || numVal(datos.pct_comision_oficina) < 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Valor base y porcentaje de comisión no pueden ser negativos' });
      }
      if (numVal(datos.valor_base_comision) === 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'El valor base de la venta debe ser mayor a 0' });
      }

      // Integridad referencial del inmueble
      var inmRefV = leerHoja(HOJAS.inmuebles);
      var cliRefV = leerHoja(HOJAS.clientes);
      var inmVnt = inmRefV.find(function(i){ return String(i.id_inmueble) === String(datos.id_inmueble); });
      if (!inmVnt) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Inmueble "' + datos.id_inmueble + '" no existe' });
      }
      if (String(inmVnt.estado || '').toLowerCase() === 'inactivo') {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'El inmueble "' + datos.id_inmueble + '" está inactivo. Reactívelo antes de registrar una venta.' });
      }

      // Retrocompat: si no vienen partes[] pero sí id_vendedor/id_comprador legacy, convertir
      var partesArrV = body.partes;
      if ((!partesArrV || partesArrV.length === 0) && (datos.id_vendedor || datos.id_comprador)) {
        partesArrV = [];
        if (datos.id_vendedor) partesArrV.push({ rol:'vendedor', id_cliente:datos.id_vendedor, participacion_pct:1 });
        if (datos.id_comprador) partesArrV.push({ rol:'comprador', id_cliente:datos.id_comprador, participacion_pct:1 });
      }

      // Posible duplicado: mismo inmueble + mes + año con venta activa. No se bloquea
      // en seco porque en mercado Primario un proyecto puede vender varias unidades el
      // mismo mes; se exige confirmación explícita (body.confirmar_duplicado).
      if (!body.confirmar_duplicado) {
        var dupVnt = leerHoja(HOJAS.ventas).find(function(v){
          return String(v.id_inmueble) === String(datos.id_inmueble)
              && String(v.mes) === String(datos.mes)
              && String(v['año']) === String(datos['año'])
              && String(v.estado_venta || '').toUpperCase() !== 'CANCELADA';
        });
        if (dupVnt) {
          lock.releaseLock();
          return jsonResponse({
            ok:false, posible_duplicado:true,
            error:'Ya existe la venta ' + dupVnt.id_venta + ' de este inmueble en ' + datos.mes + '/' + datos['año'] +
              ' por $' + numVal(dupVnt.valor_base_comision).toLocaleString() + '. Si querías EDITARLA, usa el botón Editar de esa venta.',
            duplicado: { id_venta: dupVnt.id_venta, valor_base_comision: dupVnt.valor_base_comision }
          });
        }
      }

      datos.id_venta = siguienteId(HOJAS.ventas, 'VNT');
      // Colegaje: valida/normaliza y deriva pct_colega; comision_oficina = parte NETA de REDA3
      var errColV = normalizarColegaje_(datos, 'venta');
      if (errColV) { lock.releaseLock(); return jsonResponse({ ok:false, error: errColV }); }
      aplicarColegaje_(datos, numVal(datos.valor_base_comision) * numVal(datos.pct_comision_oficina));
      datos.comision_por_punta = datos.comision_oficina / 2;
      datos.estado_venta = 'ACTIVA';

      // Validar y guardar partes (vendedor + comprador, suma=100% por rol)
      var errPartesV = validarYGuardarPartes(
        datos.id_venta, 'venta', ['vendedor','comprador'], partesArrV, cliRefV
      );
      if (errPartesV) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error: errPartesV });
      }

      // Validar comisiones ANTES de escribir la venta
      var errComVnt = validarComisionesAsesores(body.comisiones_asesores, leerHoja(HOJAS.asesores));
      if (errComVnt) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error: errComVnt });
      }

      // Validar coherencia de referidos
      var errRefVnt = validarReferidos(datos);
      if (errRefVnt) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error: errRefVnt });
      }

      asegurarColumnasColegaje_();
      agregarFila(HOJAS.ventas, COLUMNAS.ventas, datos);

      filasComisiones_(datos.id_venta, body.comisiones_asesores).forEach(function(fila){
        agregarFila(HOJAS.comisiones, COLUMNAS.comisiones, fila);
      });

      // Registrar pagos/cuotas.
      // Secundario: valor_pago (monto del inmueble) → comisión proporcional.
      // Primario: pct_pago (% de la comisión REDA3 por hito) → % × comisión.
      if (body.pagos && body.pagos.length > 0) {
        var resPagosV = construirPagosVenta_(body.pagos, datos);
        if (resPagosV.error) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error: resPagosV.error });
        }
        asegurarColumnaPctPago();
        resPagosV.filas.forEach(function(fila) {
          fila.id_pago = siguienteId(HOJAS.pagos, 'PAG');
          fila.id_venta = datos.id_venta;
          agregarFila(HOJAS.pagos, COLUMNAS.pagos, fila);
        });
      }

      invalidarCacheHojas([HOJAS.ventas, HOJAS.pagos, HOJAS.comisiones, HOJAS.partes]);
      lock.releaseLock();
      return jsonResponse({ ok: true, id: datos.id_venta, mensaje: 'Venta registrada' });
    }

    // --- REGISTRAR INMUEBLE ---
    if (action === 'registrar_inmueble') {
      const datos = body.datos;
      var inmExist = leerHoja(HOJAS.inmuebles);

      // Bloquear duplicado por codigo_plataforma (si viene)
      var codigo = String(datos.codigo_plataforma || '').trim();
      if (codigo) {
        var dupCod = inmExist.find(function(i){
          return String(i.codigo_plataforma || '').trim().toLowerCase() === codigo.toLowerCase();
        });
        if (dupCod) {
          lock.releaseLock();
          return jsonResponse({
            ok:false,
            error:'Ya existe un inmueble con código de plataforma "' + codigo + '" (' + dupCod.id_inmueble + ' — ' + (dupCod.nombre || '') + '). Use ese en vez de crear uno nuevo.',
            duplicado: dupCod
          });
        }
      }

      // Bloquear duplicado por nombre normalizado + ciudad
      var nmNorm = normalizarNombre_(datos.nombre);
      var ciudad = String(datos.ciudad || '').trim();
      if (nmNorm) {
        var dupNm = inmExist.find(function(i){
          return normalizarNombre_(i.nombre) === nmNorm && String(i.ciudad || '').trim() === ciudad;
        });
        if (dupNm) {
          lock.releaseLock();
          return jsonResponse({
            ok:false,
            error:'Ya existe un inmueble con ese nombre en ' + ciudad + ' (' + dupNm.id_inmueble + ' — ' + (dupNm.nombre || '') + '). Use ese en vez de crear uno nuevo.',
            duplicado: dupNm
          });
        }
      }

      datos.id_inmueble = siguienteId(HOJAS.inmuebles, 'INM');
      datos.estado = 'Disponible';
      agregarFila(HOJAS.inmuebles, COLUMNAS.inmuebles, datos);
      invalidarCacheHojas([HOJAS.inmuebles]);
      lock.releaseLock();
      return jsonResponse({ ok: true, id: datos.id_inmueble, mensaje: 'Inmueble registrado' });
    }

    // --- REGISTRAR CLIENTE ---
    if (action === 'registrar_cliente') {
      const datos = body.datos;

      // Bloquear duplicado por nombre normalizado
      var nmCliNorm = normalizarNombre_(datos.nombre);
      if (nmCliNorm) {
        var cliExist = leerHoja(HOJAS.clientes);
        var dupCli = cliExist.find(function(c){
          return normalizarNombre_(c.nombre) === nmCliNorm;
        });
        if (dupCli) {
          lock.releaseLock();
          return jsonResponse({
            ok:false,
            error:'Ya existe un cliente con ese nombre (' + dupCli.id_cliente + ' — ' + (dupCli.nombre || '') + '). Use ese en vez de crear uno nuevo.',
            duplicado: dupCli
          });
        }
      }

      datos.id_cliente = siguienteId(HOJAS.clientes, 'CLI');
      agregarFila(HOJAS.clientes, COLUMNAS.clientes, datos);
      invalidarCacheHojas([HOJAS.clientes]);
      lock.releaseLock();
      return jsonResponse({ ok: true, id: datos.id_cliente, mensaje: 'Cliente registrado' });
    }

    // --- IMPRIMIR CUENTA DE COBRO ---
    // body: { action, id_asesor, id_negocio, tipo: 'arriendo'|'venta'|'venta_pago' }
    // tipo 'venta_pago': id_negocio es un id_pago, calcula comisión proporcional al pago
    if (action === 'imprimir_cuenta_cobro') {
      var idAsesor  = body.id_asesor;
      var idNegocio = body.id_negocio;
      var tipoNeg   = body.tipo; // 'arriendo' | 'venta' | 'venta_pago'
      if (!idAsesor || !idNegocio || !tipoNeg) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Faltan parámetros (id_asesor, id_negocio, tipo)' });
      }
      if (!TEMPLATE_CUENTA_COBRO_ID || TEMPLATE_CUENTA_COBRO_ID === 'PEGAR_ID_DEL_GOOGLE_DOC_AQUI') {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Falta configurar TEMPLATE_CUENTA_COBRO_ID en apps_script.js' });
      }

      // Cargar asesor
      var asesores = leerHoja(HOJAS.asesores);
      var asesor = asesores.find(function(a){ return a.id_asesor === idAsesor; });
      if (!asesor) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Asesor no encontrado' }); }

      // Cargar negocio + inmueble
      var negocio, mesNeg, anoNeg, conceptoBase, nombreInmueble;
      var inmuebles = leerHoja(HOJAS.inmuebles);
      if (tipoNeg === 'arriendo') {
        negocio = leerHoja(HOJAS.arriendos).find(function(a){ return a.id_arriendo === idNegocio; });
        if (!negocio) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Arriendo no encontrado' }); }
        mesNeg = parseInt(negocio.mes,10); anoNeg = negocio['año'];
        var inmA = inmuebles.find(function(i){ return i.id_inmueble === negocio.id_inmueble; });
        nombreInmueble = inmA ? inmA.nombre : negocio.id_inmueble;
        conceptoBase = 'Comisión por arriendo del inmueble ' + nombreInmueble;
      } else if (tipoNeg === 'venta_pago') {
        // Cuenta de cobro por pago individual
        var pago = leerHoja(HOJAS.pagos).find(function(p){ return p.id_pago === idNegocio; });
        if (!pago) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Pago no encontrado' }); }
        negocio = leerHoja(HOJAS.ventas).find(function(v){ return v.id_venta === pago.id_venta; });
        if (!negocio) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Venta no encontrada' }); }
        idNegocio = negocio.id_venta; // para buscar comisiones
        mesNeg = parseInt(negocio.mes,10); anoNeg = negocio['año'];
        var inmP = inmuebles.find(function(i){ return i.id_inmueble === negocio.id_inmueble; });
        nombreInmueble = inmP ? inmP.nombre : negocio.id_inmueble;
        conceptoBase = 'Comisión por venta del inmueble ' + nombreInmueble +
          ' — Cuota ' + pago.id_pago + (pago.observacion ? ' (' + pago.observacion + ')' : '');
      } else {
        negocio = leerHoja(HOJAS.ventas).find(function(v){ return v.id_venta === idNegocio; });
        if (!negocio) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Venta no encontrada' }); }
        mesNeg = parseInt(negocio.mes,10); anoNeg = negocio['año'];
        var inmV = inmuebles.find(function(i){ return i.id_inmueble === negocio.id_inmueble; });
        nombreInmueble = inmV ? inmV.nombre : negocio.id_inmueble;
        conceptoBase = 'Comisión por venta del inmueble ' + nombreInmueble;
      }

      // Bloquear cuenta de cobro si la venta está CANCELADA
      if ((tipoNeg === 'venta' || tipoNeg === 'venta_pago') &&
          String(negocio.estado_venta).toUpperCase() === 'CANCELADA') {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'No se puede generar cuenta de cobro: la venta está cancelada' });
      }

      // Origen (para círculo de influencia). Espejo de origenTieneCirculo() del frontend:
      // un origen tiene círculo cuando circulo === 'con'.
      var origenes = leerHoja(HOJAS.origen);
      function origenCirculo(idOrigen){
        if (!idOrigen) return false;
        var o = origenes.find(function(x){ return x.id_origen === idOrigen; });
        return !!(o && (o.circulo === 'con' || o.circulo === true));
      }

      // Sumar comisiones del asesor en este negocio (puede tener varias puntas)
      var comisiones = leerHoja(HOJAS.comisiones);
      var misCom = comisiones.filter(function(c){
        return c.id_asesor === idAsesor && c.id_negocio === idNegocio;
      });
      if (misCom.length === 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'No hay comisión registrada para este asesor en este negocio' });
      }
      var valorTotal = misCom.reduce(function(s,c){ return s + (Number(c.valor_comision)||0); }, 0);

      // Si es cuenta de cobro por pago, aplicar proporción
      if (tipoNeg === 'venta_pago') {
        var comOficina = Number(negocio.comision_oficina) || 0;
        var fraccion = comOficina > 0 ? (Number(pago.valor_cobrado) || 0) / comOficina : 0;
        valorTotal = valorTotal * fraccion;
      }
      valorTotal = Math.round(valorTotal);

      // Detalle del NEGOCIO COMPLETO (todos los asesores que participaron), para que
      // la dirección comercial vea la totalidad además de la tabla individual del asesor.
      // Para cuenta de cobro por pago, se prorratea con la misma fracción del pago.
      var fraccionCC = 1;
      if (tipoNeg === 'venta_pago') {
        var comOfCC = Number(negocio.comision_oficina) || 0;
        fraccionCC = comOfCC > 0 ? (Number(pago.valor_cobrado) || 0) / comOfCC : 0;
      }
      var comisionesNegocio = comisiones.filter(function(c){
        return c.id_negocio === idNegocio && String(c.estado || '').toUpperCase() !== 'ANULADA';
      });
      var detalleNegocio = comisionesNegocio.map(function(c){
        var a = asesores.find(function(x){ return x.id_asesor === c.id_asesor; });
        return {
          nombre: a ? a.nombre : c.id_asesor,
          punta: c.punta || '',
          participacion: (c.participacion === '' || c.participacion === null || c.participacion === undefined) ? 1 : numVal(c.participacion),
          valor: Math.round((Number(c.valor_comision) || 0) * fraccionCC)
        };
      });
      var totalNegocio = detalleNegocio.reduce(function(s, d){ return s + d.valor; }, 0);

      // Fecha + concepto final
      var hoy = new Date();
      var mesesNom = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
      var fechaTexto = hoy.getDate() + ' de ' + mesesNom[hoy.getMonth()] + ' de ' + hoy.getFullYear();
      var concepto = conceptoBase + (mesNeg ? ' — mes de ' + mesesNom[mesNeg-1] + ' de ' + (anoNeg||hoy.getFullYear()) : '');

      // Reemplazos
      var reemplazos = {
        'ciudad_emision':       CIUDAD_EMISION,
        'fecha_texto':          fechaTexto,
        'empresa_razon_social': EMPRESA_RAZON_SOCIAL,
        'empresa_nit':          EMPRESA_NIT,
        'asesor_nombre':        asesor.nombre || '',
        'asesor_cedula':        asesor.cedula || '',
        'asesor_ciudad_cc':     asesor.ciudad_cc || '',
        'valor_numero':         '$' + Number(valorTotal).toLocaleString('es-CO'),
        'valor_letras':         numeroALetras(valorTotal) + ' pesos M/cte.',
        'concepto':             concepto,
        'asesor_direccion':     asesor.direccion || '',
        'banco':                asesor.banco || '',
        'tipo_cuenta':          asesor.tipo_cuenta || '',
        'numero_cuenta':        asesor.numero_cuenta || ''
      };

      // Copiar template, reemplazar, exportar PDF y enviar. La copia temporal se borra
      // SIEMPRE (finally), aunque falle el PDF o el correo, para no dejar basura en Drive.
      var templateFile = DriveApp.getFileById(TEMPLATE_CUENTA_COBRO_ID);
      var nombreCopia = 'Cuenta de cobro ' + (asesor.nombre||'') + ' - ' + idNegocio;
      var copia = templateFile.makeCopy(nombreCopia);
      try {
        var doc = DocumentApp.openById(copia.getId());
        var docBody = doc.getBody();
        Object.keys(reemplazos).forEach(function(k){
          docBody.replaceText('\\{\\{' + k + '\\}\\}', String(reemplazos[k]));
        });

        // Anexar al documento el detalle del negocio completo: tabla individual por asesor
        // + total del negocio (todos los participantes). Visible para la dirección comercial.
        var fmtCopCC = function(n){ return '$' + Number(Math.round(n)).toLocaleString('es-CO'); };

        // Bloque "DATOS DEL NEGOCIO": réplica del recuadro verde del frontend para que la
        // dirección comercial vea el negocio completo (valores crudos + calculados). En
        // cuenta de cobro por pago se muestran los valores TOTALES del negocio, sin prorratear.
        var ciCapCC = origenCirculo(negocio.origen_captacion);
        var ciCieCC = origenCirculo(negocio.origen_cierre);
        var pctNeg  = numVal(negocio.pct_comision_oficina);
        var rowsDatos = [['DATOS DEL NEGOCIO', '']];
        rowsDatos.push(['Inmueble', String(nombreInmueble || '—')]);
        rowsDatos.push(['Mercado', String(negocio.mercado || '—')]);
        // Colegaje: mostrar bruta, parte del colega y neta REDA3
        var factorColCC = factorColegaDe_(negocio);
        var esColCC = factorColCC < 1;
        var pctColCC = esColCC ? numVal(negocio.pct_colega) : 0;
        var brutaCC = esColCC ? (numVal(negocio.comision_bruta) || numVal(negocio.comision_oficina) / factorColCC) : 0;
        var etqColCC = 'Colegaje' + (negocio.tipo_colega ? ' — ' + negocio.tipo_colega : '') + (negocio.nombre_colega ? ' (' + negocio.nombre_colega + ')' : '');
        var etqPctColCC = 'Parte colega (' + parseFloat((pctColCC * 100).toFixed(2)) + '%)';
        if (tipoNeg === 'arriendo') {
          var canonCC = numVal(negocio.valor_canon);
          var admonCC = numVal(negocio.administracion);
          var mesesCC = numVal(negocio.meses_contrato) || 1;
          var comOfMensual = numVal(negocio.comision_oficina);
          rowsDatos.push(['Canon', fmtCopCC(canonCC)]);
          rowsDatos.push(['Administración', fmtCopCC(admonCC)]);
          rowsDatos.push(['Base mensual (canon + administración)', fmtCopCC(canonCC + admonCC)]);
          rowsDatos.push(['% comisión oficina', parseFloat((pctNeg * 100).toFixed(2)) + '%']);
          if (esColCC) {
            rowsDatos.push(['Modalidad', etqColCC]);
            rowsDatos.push(['Comisión bruta (mensual)', fmtCopCC(brutaCC)]);
            rowsDatos.push([etqPctColCC + ' mensual', fmtCopCC(brutaCC - comOfMensual)]);
            rowsDatos.push(['Comisión REDA3 neta (mensual)', fmtCopCC(comOfMensual)]);
          } else {
            rowsDatos.push(['Comisión oficina (mensual)', fmtCopCC(comOfMensual)]);
          }
          rowsDatos.push(['Meses de contrato', String(mesesCC)]);
          rowsDatos.push(['Ingreso empresa total', fmtCopCC(comOfMensual * mesesCC)]);
          var bonoCC = numVal(negocio.bono_captacion_pct);
          if (bonoCC > 0) rowsDatos.push(['Bono captación', '+' + parseFloat((bonoCC * 100).toFixed(2)) + ' puntos al % de los asesores']);
        } else {
          rowsDatos.push(['Valor del negocio', fmtCopCC(numVal(negocio.valor_base_comision))]);
          rowsDatos.push(['% comisión oficina', parseFloat((pctNeg * 100).toFixed(2)) + '%']);
          if (esColCC) {
            rowsDatos.push(['Modalidad', etqColCC]);
            rowsDatos.push(['Comisión bruta', fmtCopCC(brutaCC)]);
            rowsDatos.push([etqPctColCC, fmtCopCC(brutaCC - numVal(negocio.comision_oficina))]);
            rowsDatos.push(['Comisión REDA3 neta', fmtCopCC(numVal(negocio.comision_oficina))]);
          } else {
            rowsDatos.push(['Comisión oficina', fmtCopCC(numVal(negocio.comision_oficina))]);
          }
        }
        rowsDatos.push(['Círculo de influencia',
          'Captación: ' + (ciCapCC ? 'Con' : 'Sin') + ' · Cierre: ' + (ciCieCC ? 'Con' : 'Sin')]);
        // Referidos: sólo si hay nombre o valor, para no ensuciar el PDF en negocios sin referido.
        // El referido se paga según el dinero que va entrando, así que en la cuenta de cobro por
        // cuota (venta_pago) se prorratea con la misma fracción del pago (fraccionCC = 1 en arriendo
        // y venta completa).
        var refCapNom = String(negocio.referido_captador || '').trim();
        var refCapVal = Math.round(numVal(negocio.valor_ref_captador) * fraccionCC);
        if (refCapNom || refCapVal > 0) {
          rowsDatos.push(['Referido captador', refCapNom + (refCapVal > 0 ? ' — ' + fmtCopCC(refCapVal) : '')]);
        }
        var refCerNom = String(negocio.referido_cerrador || '').trim();
        var refCerVal = Math.round(numVal(negocio.valor_ref_cerrador) * fraccionCC);
        if (refCerNom || refCerVal > 0) {
          rowsDatos.push(['Referido cerrador', refCerNom + (refCerVal > 0 ? ' — ' + fmtCopCC(refCerVal) : '')]);
        }
        docBody.appendParagraph('').setSpacingBefore(12);
        var tblDatos = docBody.appendTable(rowsDatos);
        tblDatos.getRow(0).editAsText().setBold(true);

        // Cronograma de cuotas (solo ventas): muestra las fechas en que efectivamente se paga el
        // negocio. La columna "Valor cobrado" es la comisión de oficina por esa cuota. En cuenta
        // de cobro por pago (venta_pago) se marca la cuota que se está cobrando.
        if (tipoNeg === 'venta' || tipoNeg === 'venta_pago') {
          var pagosVenta = leerHoja(HOJAS.pagos).filter(function(p){ return p.id_venta === idNegocio; });
          if (pagosVenta.length) {
            var fechaCuota = function(p){
              if (p.fecha_pago) {
                var d = fechaLocalDe_(p.fecha_pago);
                if (d) return d.getDate() + ' de ' + mesesNom[d.getMonth()] + ' de ' + d.getFullYear();
              }
              var mp = parseInt(p.mes_pago, 10);
              var ap = parseInt(p['año_pago'] !== undefined ? p['año_pago'] : p.ano_pago, 10);
              if (mp && ap) return mesesNom[mp - 1] + ' de ' + ap;
              return '(sin fecha)';
            };
            docBody.appendParagraph('').setSpacingBefore(12);
            var hdCuotas = docBody.appendParagraph('CUOTAS / CRONOGRAMA DE PAGO');
            hdCuotas.setHeading(DocumentApp.ParagraphHeading.HEADING2);
            hdCuotas.editAsText().setBold(true);
            var rowsCuotas = [['Cuota', 'Fecha de pago', 'Valor cobrado', 'Estado']];
            pagosVenta.forEach(function(p, i){
              var esCobrada = (tipoNeg === 'venta_pago' && p.id_pago === pago.id_pago);
              rowsCuotas.push([
                'Cuota ' + (i + 1) + (esCobrada ? ' (en cobro)' : ''),
                fechaCuota(p),
                fmtCopCC(numVal(p.valor_cobrado)),
                String(p.estado || (p.observacion || ''))
              ]);
            });
            var tblCuotas = docBody.appendTable(rowsCuotas);
            tblCuotas.getRow(0).editAsText().setBold(true);
          }
        }

        docBody.appendParagraph('').setSpacingBefore(12);
        var hdNeg = docBody.appendParagraph('DETALLE DEL NEGOCIO ' + idNegocio);
        hdNeg.setHeading(DocumentApp.ParagraphHeading.HEADING2);
        hdNeg.editAsText().setBold(true);
        var rowsNeg = [['Asesor', 'Punta', 'Participación', 'Comisión']];
        detalleNegocio.forEach(function(d){
          rowsNeg.push([
            d.nombre,
            d.punta,
            Math.round(d.participacion * 100) + '%',
            fmtCopCC(d.valor)
          ]);
        });
        rowsNeg.push(['TOTAL DEL NEGOCIO', '', '', fmtCopCC(totalNegocio)]);
        var tblNeg = docBody.appendTable(rowsNeg);
        tblNeg.getRow(0).editAsText().setBold(true);
        tblNeg.getRow(rowsNeg.length - 1).editAsText().setBold(true);

        doc.saveAndClose();

        var pdfBlob = copia.getAs('application/pdf').setName(nombreCopia + '.pdf');

        // Enviar correo
        var asunto = 'Cuenta de cobro — ' + (asesor.nombre||'') + ' — ' + idNegocio;
        var cuerpo = 'Adjunto cuenta de cobro generada automáticamente por el portal REDA3.\n\n' +
                     'Asesor: ' + (asesor.nombre||'') + '\n' +
                     'Negocio: ' + idNegocio + ' (' + tipoNeg + ')\n' +
                     'Concepto: ' + concepto + '\n' +
                     'Valor del asesor: ' + reemplazos.valor_numero + '\n' +
                     'Total del negocio: $' + Number(totalNegocio).toLocaleString('es-CO') + '\n';
        // Destinatarios: gerente (principal) + dirección comercial + asesor (copia)
        var opts = { attachments: [pdfBlob] };
        var ccStr = ccCobro_(asesor.email);
        if (ccStr) opts.cc = ccStr;
        MailApp.sendEmail(GERENTE_EMAIL, asunto, cuerpo, opts);
      } catch (eEnvioCC) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'No se pudo generar o enviar la cuenta de cobro: ' + eEnvioCC.message + '. Revisa los correos e inténtalo de nuevo.' });
      } finally {
        // Borrar copia temporal del Doc pase lo que pase (el PDF ya fue adjuntado al correo)
        try { copia.setTrashed(true); } catch(_) {}
      }

      lock.releaseLock();
      return jsonResponse({
        ok:true,
        mensaje:'Cuenta de cobro enviada al gerente y a la dirección comercial' + (asesor.email ? ' (con copia a ' + asesor.email + ')' : ''),
        valor: valorTotal
      });
    }

    // --- COBRAR BONIFICACIÓN: PDF cuenta de cobro + Excel liquidación ---
    if (action === 'cobrar_bonificacion') {
      var idAsesorBon = body.id_asesor;
      var mesBon = parseInt(body.mes, 10);
      if (!idAsesorBon || !mesBon) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Faltan parámetros (id_asesor, mes)' }); }

      // Validación: el mes pasa a cobrable en su ÚLTIMO día (meses anteriores siempre cobrables).
      // El año viene del cliente; si no viene (página vieja en caché) es el año en curso.
      // Antes se asumía siempre el año en curso: en enero no se podía cobrar diciembre.
      var hoyB = new Date();
      var anioBon = parseInt(body['año'] || body.anio, 10) || hoyB.getFullYear();
      if (!periodoCobrable_(anioBon, mesBon, hoyB)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Sólo puede cobrar la bonificación del mes a partir de su último día' });
      }

      // Cargar asesor
      var asesoresBon = leerHoja(HOJAS.asesores);
      var asesorBon = asesoresBon.find(function(a){ return a.id_asesor === idAsesorBon; });
      if (!asesorBon) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Asesor no encontrado' }); }

      // Calcular bonificación (mismo cálculo que mis_bonificaciones)
      var datosBonC = {
        arriendos: leerHoja(HOJAS.arriendos),
        ventas: leerHoja(HOJAS.ventas),
        pagos: leerHoja(HOJAS.pagos),
        comisiones: leerHoja(HOJAS.comisiones),
        acciones: leerHoja(HOJAS.acciones),
        tipos_accion: leerHoja(HOJAS.tipos_accion),
        bonificaciones: leerHoja(HOJAS.bonificaciones)
      };
      var actualB = calcularCategoriaMes(idAsesorBon, mesBon, anioBon, datosBonC);
      // Continuidad: misma categoría que el mes anterior → 5%; cambio o primer mes → 4%
      var basesBon = basesBonificacion_(idAsesorBon, mesBon, anioBon, datosBonC, actualB);
      var esContB = basesBon.esContinuidad;
      var pctVarB = basesBon.pctVariable, fijoBaseB = basesBon.fijoBase, varBaseB = basesBon.variableBase;
      var vincB = String(asesorBon.vinculacion || '').toLowerCase();
      var factorB = vincB === 'empleado' ? (1 / 1.3) : 1;
      var fijoB = fijoBaseB * factorB;
      var variableB = varBaseB * factorB;
      var totalB = Math.round(fijoB + variableB);
      var catLabelB = actualB.categoria + (actualB.esMedio ? ' (1/2)' : '');
      var comGenBonB = actualB.comisionGeneradaOficina;
      var numAccBonB = actualB.numAcciones;

      // Validar que la bonificación no haya sido cobrada antes (anti doble cobro)
      asegurarColumnaCobradaEn();
      var liqsExistentesB = leerHoja(HOJAS.bonificaciones_mes).filter(function(b){
        return b.id_asesor === idAsesorBon
          && parseInt(b['año'], 10) === anioBon
          && parseInt(b.mes, 10) === mesBon;
      });
      var cobradaPrevB = liqsExistentesB.find(function(b){ return !!b.cobrada_en; });
      if (cobradaPrevB) {
        var fechaCob = cobradaPrevB.cobrada_en;
        var fechaStr = (fechaCob instanceof Date)
          ? fechaCob.toLocaleDateString('es-CO')
          : String(fechaCob);
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Ya cobraste la bonificación de ' + mesBon + '/' + anioBon + ' el ' + fechaStr });
      }
      // Si el gerente ya liquidó el mes, se cobra EXACTAMENTE lo liquidado (lo mismo que ve
      // gerencia en "Bonificaciones por asesor"), no un recálculo con los datos de hoy.
      var liqExistenteB = liqsExistentesB[0] || null;
      if (liqExistenteB) {
        var vLiqB = valoresDeFila_(liqExistenteB);
        fijoB = vLiqB.fijo; variableB = vLiqB.variable; totalB = Math.round(vLiqB.total);
        pctVarB = vLiqB.pctVariable; esContB = vLiqB.esContinuidad;
        catLabelB = String(liqExistenteB.categoria || catLabelB);
        comGenBonB = vLiqB.comisionGenerada; numAccBonB = vLiqB.numAcciones;
      }

      if (totalB <= 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'La bonificación de ' + mesBon + '/' + anioBon + ' es $0. No hay nada que cobrar.' });
      }

      // Datos para el Excel
      var inmueblesB = leerHoja(HOJAS.inmuebles);
      var nomInmB = function(id){ var i = inmueblesB.find(function(x){return x.id_inmueble===id;}); return i ? i.nombre : id; };
      var misComB = datosBonC.comisiones.filter(function(c){
        return c.id_asesor === idAsesorBon && String(c.estado||'').toUpperCase() !== 'ANULADA';
      });
      var misNegIdsB = misComB.map(function(c){ return c.id_negocio; });
      var sumPart = function(idNeg) {
        return misComB.filter(function(c){ return c.id_negocio === idNeg; })
          .reduce(function(s,c){ return s + (c.participacion === '' ? 1 : numVal(c.participacion)); }, 0);
      };

      // Cierres de arriendo del mes (mismo criterio mes/año que calcularCategoriaMes)
      var cierresArrB = datosBonC.arriendos.filter(function(a){
        return parseInt(a.mes,10) === mesBon
          && parseInt(a['año'],10) === anioBon
          && misNegIdsB.indexOf(a.id_arriendo) !== -1;
      });
      // Ventas: por CAJA — pagos que ingresaron en el mes liquidado (mismo criterio
      // que calcularCategoriaMes). Se agrupa lo ingresado del mes por venta.
      var ingresadoMesPorVentaB = {};
      datosBonC.pagos.forEach(function(p){
        if (parseInt(p.mes_pago,10) !== mesBon) return;
        if (parseInt(p['año_pago'] || p['ano_pago'],10) !== anioBon) return;
        if (!pagoYaIngresado_(p, hoyB)) return;
        ingresadoMesPorVentaB[p.id_venta] = (ingresadoMesPorVentaB[p.id_venta] || 0) + (numVal(p.valor_cobrado) || 0);
      });
      var cierresVntB = datosBonC.ventas.filter(function(v){
        return ingresadoMesPorVentaB[v.id_venta]
          && misNegIdsB.indexOf(v.id_venta) !== -1
          && String(v.estado_venta||'').toUpperCase() !== 'CANCELADA';
      });

      // PDF cuenta de cobro con tabla embebida
      var mesesEs = ['','enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
      var nombreMesB = mesesEs[mesBon];
      // Fecha del documento: primero del mes SIGUIENTE al mes liquidado (no la fecha
      // de generación). Bonificación de julio → "1 de agosto"; diciembre cruza de año.
      var mesSigB = mesBon === 12 ? 1 : mesBon + 1;
      var anioSigB = mesBon === 12 ? anioBon + 1 : anioBon;
      var fechaTextoB = '1 de ' + mesesEs[mesSigB] + ' de ' + anioSigB;
      var conceptoB = 'Bonificación correspondiente al mes de ' + nombreMesB + ' de ' + anioBon;
      var reemplazosB = {
        'ciudad_emision':       CIUDAD_EMISION,
        'fecha_texto':          fechaTextoB,
        'empresa_razon_social': EMPRESA_RAZON_SOCIAL,
        'empresa_nit':          EMPRESA_NIT,
        'asesor_nombre':        asesorBon.nombre || '',
        'asesor_cedula':        asesorBon.cedula || '',
        'asesor_ciudad_cc':     asesorBon.ciudad_cc || '',
        'valor_numero':         '$' + Number(totalB).toLocaleString('es-CO'),
        'valor_letras':         numeroALetras(totalB) + ' pesos M/cte.',
        'concepto':             conceptoB,
        'asesor_direccion':     asesorBon.direccion || '',
        'banco':                asesorBon.banco || '',
        'tipo_cuenta':          asesorBon.tipo_cuenta || '',
        'numero_cuenta':        asesorBon.numero_cuenta || ''
      };
      var templateFileB = DriveApp.getFileById(TEMPLATE_CUENTA_COBRO_ID);
      var nombreCopiaB = 'Cuenta de cobro ' + (asesorBon.nombre||'') + ' - Bonificación ' + nombreMesB + ' ' + anioBon;
      var copiaB = templateFileB.makeCopy(nombreCopiaB);
      try {
      var docB = DocumentApp.openById(copiaB.getId());
      var docBodyB = docB.getBody();
      Object.keys(reemplazosB).forEach(function(k){
        docBodyB.replaceText('\\{\\{' + k + '\\}\\}', String(reemplazosB[k]));
      });

      // Helper para formato de pesos en la tabla
      var fmtCop = function(n){ return '$' + Number(Math.round(n)).toLocaleString('es-CO'); };

      // Insertar tabla con detalle de negocios + bonificación al final del documento
      docBodyB.appendParagraph('').setSpacingBefore(12);
      var hd1 = docBodyB.appendParagraph('DETALLE DE NEGOCIOS — ' + nombreMesB.toUpperCase() + ' ' + anioBon);
      hd1.setHeading(DocumentApp.ParagraphHeading.HEADING2);
      hd1.editAsText().setBold(true);

      if (cierresVntB.length > 0) {
        var pVnt = docBodyB.appendParagraph('Ventas con ingreso en el mes');
        pVnt.editAsText().setBold(true);
        var rowsVnt = [['Inmueble','Valor venta','% Com.','Comisión oficina','Ingresado este mes','Mi part.','Comisión generada']];
        cierresVntB.forEach(function(v){
          var partV = sumPart(v.id_venta) * 0.5;
          // Caja: la venta aporta lo que ingresó en el mes liquidado (con tope en
          // la comisión pactada, protección contra pagos duplicados).
          var ingresadoV = ingresadoMesPorVentaB[v.id_venta] || 0;
          var comOfiPdf = numVal(v.comision_oficina);
          if (comOfiPdf > 0 && ingresadoV > comOfiPdf) ingresadoV = comOfiPdf;
          var comGen = ingresadoV * partV;
          rowsVnt.push([
            nomInmB(v.id_inmueble) + (factorColegaDe_(v) < 1 ? " [colegaje]" : ""),
            fmtCop(numVal(v.valor_base_comision)),
            (numVal(v.pct_comision_oficina)*100).toFixed(2) + '%',
            fmtCop(comOfiPdf),
            fmtCop(ingresadoV),
            (partV*100).toFixed(0) + '%',
            fmtCop(comGen)
          ]);
        });
        var tblVnt = docBodyB.appendTable(rowsVnt);
        tblVnt.getRow(0).editAsText().setBold(true);
      }

      if (cierresArrB.length > 0) {
        var pArr = docBodyB.appendParagraph('Cierres de arriendo');
        pArr.editAsText().setBold(true);
        var rowsArr = [['Inmueble','Canon+Admin','% Com.','Meses','Comisión total','Mi part.','Comisión generada']];
        cierresArrB.forEach(function(a){
          var mesesA = mesesComisionablesDe_(a);   // tope de 12 meses, igual que el cálculo
          var comTotalA = numVal(a.comision_oficina) * mesesA;
          var partA = sumPart(a.id_arriendo) * 0.5;
          var comGenA = comTotalA * partA;
          rowsArr.push([
            nomInmB(a.id_inmueble) + (factorColegaDe_(a) < 1 ? " [colegaje]" : ""),
            fmtCop(numVal(a.valor_canon) + numVal(a.administracion)),
            (numVal(a.pct_comision_oficina)*100).toFixed(2) + '%',
            String(mesesA),
            fmtCop(comTotalA),
            (partA*100).toFixed(0) + '%',
            fmtCop(comGenA)
          ]);
        });
        var tblArr = docBodyB.appendTable(rowsArr);
        tblArr.getRow(0).editAsText().setBold(true);
      }

      // Liquidación de bonificación
      docBodyB.appendParagraph('').setSpacingBefore(8);
      var hd2 = docBodyB.appendParagraph('LIQUIDACIÓN DE BONIFICACIÓN');
      hd2.setHeading(DocumentApp.ParagraphHeading.HEADING2);
      hd2.editAsText().setBold(true);

      var rowsLiq = [
        ['Concepto','Valor'],
        ['Comisión generada a la oficina (total)', fmtCop(comGenBonB)],
        ['Puntaje de acciones del mes', String(numAccBonB)],
        ['Categoría', catLabelB],
        ['Vinculación', String(asesorBon.vinculacion || '')],
        ['% Variable aplicado', (pctVarB*100).toFixed(0) + '%'],
        ['Bonificación fija', fmtCop(fijoB)],
        ['Bonificación variable', fmtCop(variableB)]
      ];
      if (vincB === 'empleado') rowsLiq.push(['Factor empleado', 'Total ÷ 1.3']);
      rowsLiq.push(['TOTAL A COBRAR', fmtCop(totalB)]);
      var tblLiq = docBodyB.appendTable(rowsLiq);
      tblLiq.getRow(0).editAsText().setBold(true);
      tblLiq.getRow(rowsLiq.length - 1).editAsText().setBold(true);

      docB.saveAndClose();
      var pdfBlobB = copiaB.getAs('application/pdf').setName(nombreCopiaB + '.pdf');

      // Enviar correo (solo PDF)
      var asuntoB = 'Cuenta de cobro - Bonificación ' + nombreMesB + ' ' + anioBon + ' - ' + asesorBon.nombre;
      var cuerpoB = 'Adjunto cuenta de cobro de bonificación generada automáticamente por el portal REDA3.\n\n' +
                    'Asesor: ' + asesorBon.nombre + '\n' +
                    'Mes liquidado: ' + nombreMesB + ' ' + anioBon + '\n' +
                    'Categoría: ' + catLabelB + '\n' +
                    'TOTAL: $' + Number(totalB).toLocaleString('es-CO') + '\n';
      var optsB = { attachments: [pdfBlobB] };
      var ccStrB = ccCobro_(asesorBon.email);
      if (ccStrB) optsB.cc = ccStrB;
      MailApp.sendEmail(GERENTE_EMAIL, asuntoB, cuerpoB, optsB);
      } catch (eEnvioBon) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'No se pudo generar o enviar la cuenta de cobro de bonificación: ' + eEnvioBon.message + '. Revisa los correos e inténtalo de nuevo.' });
      } finally {
        // Borrar copia temporal del Doc pase lo que pase (el PDF ya fue adjuntado)
        try { copiaB.setTrashed(true); } catch(_) {}
      }

      // Marcar la liquidación como cobrada (o crear fila si el mes no había sido liquidado)
      var ahoraCobro = new Date();
      if (liqExistenteB) {
        actualizarFila(HOJAS.bonificaciones_mes, 'id_bonmes', liqExistenteB.id_bonmes, { cobrada_en: ahoraCobro });
      } else {
        agregarFila(HOJAS.bonificaciones_mes, COLUMNAS.bonificaciones_mes, {
          id_bonmes: siguienteId(HOJAS.bonificaciones_mes, 'BNM'),
          id_asesor: idAsesorBon,
          'año': anioBon,
          mes: mesBon,
          fecha: new Date(anioBon, mesBon - 1, 1),
          categoria: actualB.categoria + (actualB.esMedio ? ' (1/2)' : ''),
          comision_generada: actualB.comisionGeneradaOficina,
          acciones_mes: actualB.numAcciones,
          fijo: fijoB,
          pct_variable: pctVarB,
          variable: variableB,
          total: totalB,
          continuidad: actualB.escalon ? (esContB ? 'CONTINUA' : 'INICIAL') : 'N/A',
          calculado_en: ahoraCobro,
          cobrada_en: ahoraCobro
        });
      }

      invalidarCacheHojas([HOJAS.bonificaciones_mes]);
      lock.releaseLock();
      return jsonResponse({
        ok: true,
        mensaje: 'Cuenta de cobro de bonificación enviada al gerente y a la dirección comercial' + (asesorBon.email ? ' (con copia a ' + asesorBon.email + ')' : ''),
        valor: totalB
      });
    }

    // --- REGISTRAR ACCIÓN COMERCIAL ---
    if (action === 'registrar_accion') {
      const datos = body.datos;
      if (!datos.id_asesor) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Falta id_asesor' });
      }
      // Validar asesor existe
      var asesorAcc = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === datos.id_asesor; });
      if (!asesorAcc) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Asesor "' + datos.id_asesor + '" no existe' });
      }
      // Validar fecha si viene
      if (datos.fecha) {
        var fechaP = new Date(datos.fecha);
        if (isNaN(fechaP.getTime())) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'Fecha inválida: ' + datos.fecha });
        }
        // El mes se deriva SIEMPRE del texto de la fecha (no de Date, que interpreta
        // 'YYYY-MM-DD' como UTC y corria el dia 1 al mes anterior en Colombia).
        var amAcc = anioMesDe_(datos.fecha);
        datos.mes = amAcc ? amAcc.mes : (datos.mes || fechaP.getMonth() + 1);
      } else if (!datos.mes) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Falta fecha o mes de la acción' });
      }
      // Captación: exige inmueble existente y observación; sella la fecha de captación
      // del inmueble (base del bono +2 pp / +1 pp en arriendos).
      var esCapAcc = esTipoCaptacion_(datos.tipo);
      if (esCapAcc) {
        if (!datos.id_inmueble) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'Una captación debe indicar el inmueble captado' });
        }
        var inmCapAcc = leerHoja(HOJAS.inmuebles).find(function(i){ return String(i.id_inmueble) === String(datos.id_inmueble); });
        if (!inmCapAcc) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'Inmueble "' + datos.id_inmueble + '" no existe' });
        }
        if (!String(datos.descripcion || '').trim()) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'Una captación debe llevar observación (qué se captó, condiciones, contacto…)' });
        }
        if (!datos.fecha) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'Una captación debe llevar fecha' });
        }
      } else {
        datos.id_inmueble = datos.id_inmueble || '';
      }
      asegurarColumnasCaptacion_();
      datos.id_accion = siguienteId(HOJAS.acciones, 'ACC');
      agregarFila(HOJAS.acciones, COLUMNAS.acciones, datos);
      invalidarCacheHojas([HOJAS.acciones]);
      if (esCapAcc) recalcularCaptacionInmueble_(datos.id_inmueble);
      lock.releaseLock();
      return jsonResponse({ ok: true, id: datos.id_accion, mensaje: esCapAcc ? 'Captación registrada: el inmueble queda con fecha de captación ' + fechaTexto_(datos.fecha) : 'Acción registrada' });
    }

    // --- ACTUALIZAR COBRO DE ARRIENDO (sólo gerente) ---
    if (action === 'actualizar_cobro_arriendo') {
      var idCobroU = body.id_cobro;
      var idAsesorU = body.id_asesor;
      if (!idCobroU || !idAsesorU) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Faltan parámetros (id_cobro, id_asesor)' });
      }
      // Validar rol gerente
      var asesorU = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === idAsesorU; });
      if (!esGestor_(asesorU)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Sólo gerencia o dirección comercial pueden modificar cobros de arriendo' });
      }
      var cobroExist = leerHoja(HOJAS.cobros_arriendo).find(function(c){ return c.id_cobro === idCobroU; });
      if (!cobroExist) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Cobro no encontrado' });
      }
      var datosUpdCob = {};
      if (body.estado !== undefined) {
        var estU = String(body.estado).toUpperCase();
        if (['COBRADO','NO_COBRADO','CANCELADO'].indexOf(estU) === -1) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'Estado inválido. Use COBRADO, NO_COBRADO o CANCELADO' });
        }
        datosUpdCob.estado = estU;
        // Inhabilitar o cancelar borra fecha_pago salvo que el gerente mande una explícita
        if ((estU === 'NO_COBRADO' || estU === 'CANCELADO') && body.fecha_pago === undefined) {
          datosUpdCob.fecha_pago = '';
        }
        // Rehabilitar a COBRADO sin fecha y sin fecha previa → usar hoy
        if (estU === 'COBRADO' && body.fecha_pago === undefined && !cobroExist.fecha_pago) {
          datosUpdCob.fecha_pago = new Date();
        }
      }
      if (body.fecha_pago !== undefined) datosUpdCob.fecha_pago = body.fecha_pago;
      if (body.valor_cobrado !== undefined) datosUpdCob.valor_cobrado = numVal(body.valor_cobrado);
      if (body.observacion !== undefined) datosUpdCob.observacion = body.observacion;

      actualizarFila(HOJAS.cobros_arriendo, 'id_cobro', idCobroU, datosUpdCob);
      invalidarCacheHojas([HOJAS.cobros_arriendo]);
      lock.releaseLock();
      return jsonResponse({ ok:true, mensaje:'Cobro actualizado' });
    }

    // --- SETUP COBROS ARRIENDO (one-shot, sólo gerente) ---
    if (action === 'setup_cobros_arriendo') {
      var idAsesorS = body.id_asesor;
      var asesorS = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === idAsesorS; });
      if (!esGerente_(asesorS)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Solo la gerencia puede ejecutar el setup' });
      }
      var res = setupCobrosArriendo();
      lock.releaseLock();
      return jsonResponse({ ok:true, mensaje:'Setup ejecutado', resultado: res });
    }

    // --- SETUP PUNTAJES ACCIÓN (one-shot, sólo gerente) ---
    if (action === 'setup_puntajes_accion') {
      var idAsesorPA = body.id_asesor;
      var asesorPA = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === idAsesorPA; });
      if (!esGerente_(asesorPA)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Solo la gerencia puede ejecutar el setup' });
      }
      var resPA = setupPuntajesAccion();
      lock.releaseLock();
      return jsonResponse({ ok:true, mensaje:'Catálogo de puntajes actualizado', resultado: resPA });
    }

    // --- LIQUIDAR BONIFICACIONES DEL MES (sólo gerente) ---
    if (action === 'liquidar_bonificaciones') {
      var idAsesorL = body.id_asesor;
      var asesorL = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === idAsesorL; });
      if (!esGerente_(asesorL)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Solo la gerencia puede liquidar las bonificaciones del mes' });
      }
      var anioL = parseInt(body['año'] || body.anio || body.year, 10);
      var mesL = parseInt(body.mes, 10);
      try {
        var resultadoL = liquidarMes(anioL, mesL);
        invalidarCacheHojas([HOJAS.bonificaciones_mes]);
        // Enviar el informe del mes por correo a gerencia y dirección comercial.
        // Un fallo de correo NO revierte la liquidación (ya quedó persistida): se reporta.
        var correoL = { enviado: false };
        try {
          if (resultadoL.filas_escritas > 0) {
            correoL = enviarCorreoLiquidacionMensual_(resultadoL.anio, resultadoL.mes, resultadoL.filas_reporte || []);
          }
        } catch (eMail) {
          correoL = { enviado: false, error: eMail.message };
        }
        resultadoL.correo_enviado = !!correoL.enviado;
        if (correoL.error) resultadoL.correo_error = correoL.error;
        delete resultadoL.filas_reporte; // no exponer el detalle crudo al cliente
        lock.releaseLock();
        return jsonResponse(resultadoL);
      } catch (eL) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error: eL.message });
      }
    }

    // --- ACTUALIZAR PAGO (sólo gerente) ---
    if (action === 'actualizar_pago') {
      var idPago = body.id_pago;
      var idAsesorP = body.id_asesor;
      if (!idPago) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Falta id_pago' }); }
      if (!idAsesorP) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Falta id_asesor' }); }
      var asesorP = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === idAsesorP; });
      if (!esGestor_(asesorP)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Sólo gerencia o dirección comercial pueden modificar pagos' });
      }
      // Buscar el pago para obtener id_venta
      var pagoActual = leerHoja(HOJAS.pagos).find(function(p) { return p.id_pago === idPago; });
      if (!pagoActual) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Pago no encontrado' }); }
      // Buscar la venta para calcular comisión proporcional
      var ventaPago = leerHoja(HOJAS.ventas).find(function(v) { return v.id_venta === pagoActual.id_venta; });
      if (!ventaPago) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Venta no encontrada' }); }

      var datosUpdate = {};
      if (body.fecha_pago !== undefined) {
        datosUpdate.fecha_pago = body.fecha_pago;
        var fp = body.fecha_pago ? new Date(body.fecha_pago + 'T12:00:00') : null;
        datosUpdate['año_pago'] = fp ? fp.getFullYear() : '';
        datosUpdate.mes_pago = fp ? (fp.getMonth() + 1) : '';
      }
      if (body.valor_pago !== undefined) {
        var valorBase = numVal(ventaPago.valor_base_comision);
        var comOficina = numVal(ventaPago.comision_oficina);
        var valorPago = numVal(body.valor_pago);
        if (valorPago < 0) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'El valor del pago no puede ser negativo' });
        }
        if (valorBase > 0 && valorPago > valorBase) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'El valor del pago (' + valorPago + ') excede el valor base de la venta (' + valorBase + ')' });
        }
        // Validar que la suma total de pagos (incluyendo el editado) no supere valorBase
        var todosPagos = leerHoja(HOJAS.pagos).filter(function(p){ return p.id_venta === pagoActual.id_venta; });
        var valorCobradoNuevo = valorBase > 0 ? Math.round((valorPago / valorBase) * comOficina) : 0;
        var sumCobradoFuturo = todosPagos.reduce(function(acc, p){
          var vc = numVal(p.valor_cobrado);
          return acc + (p.id_pago === idPago ? valorCobradoNuevo : vc);
        }, 0);
        if (comOficina > 0 && (sumCobradoFuturo - comOficina) > 1) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'La suma de pagos de esta venta superaría la comisión total ($' + Math.round(sumCobradoFuturo).toLocaleString() + ' vs $' + Math.round(comOficina).toLocaleString() + ')' });
        }
        datosUpdate.valor_cobrado = valorCobradoNuevo;
      }
      // Hitos de venta primario: se edita el % de la comisión (0-100)
      if (body.pct_pago !== undefined) {
        var pctNuevo = numVal(body.pct_pago);
        if (pctNuevo < 0 || pctNuevo > 100) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'El % del hito debe estar entre 0 y 100' });
        }
        var comOficinaPct = numVal(ventaPago.comision_oficina);
        var fraccionNueva = pctNuevo / 100;
        // La suma de % de los hitos de la venta no puede superar 100%
        var todosPagosPct = leerHoja(HOJAS.pagos).filter(function(p){ return p.id_venta === pagoActual.id_venta; });
        var sumPctFuturo = todosPagosPct.reduce(function(acc, p){
          var fr = p.pct_pago !== '' && p.pct_pago != null
            ? numVal(p.pct_pago)
            : (comOficinaPct > 0 ? numVal(p.valor_cobrado) / comOficinaPct : 0);
          return acc + (p.id_pago === idPago ? fraccionNueva : fr);
        }, 0);
        if (sumPctFuturo > 1.001) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'La suma de % de los hitos superaría el 100% (' + (sumPctFuturo * 100).toFixed(1) + '%)' });
        }
        asegurarColumnaPctPago();
        datosUpdate.pct_pago = fraccionNueva;
        datosUpdate.valor_cobrado = Math.round(fraccionNueva * comOficinaPct);
      }
      if (body.observacion !== undefined) datosUpdate.observacion = body.observacion;

      // Hito con la comisión ya pagada: solo cambia la observación o el día dentro del mes.
      if (comisionPagada_(pagoActual)) {
        var amNuevoAP = body.fecha_pago !== undefined ? anioMesDe_(body.fecha_pago) : null;
        var cambiaMesAP = body.fecha_pago !== undefined &&
          (!amNuevoAP || (amNuevoAP.anio + '|' + amNuevoAP.mes) !== periodoPago_(pagoActual));
        var cambiaValorAP = datosUpdate.valor_cobrado !== undefined &&
          Math.abs(numVal(datosUpdate.valor_cobrado) - numVal(pagoActual.valor_cobrado)) > 1;
        if (cambiaMesAP || cambiaValorAP) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'El hito de ' + nombreHitoPago_(pagoActual) +
            ' ya tiene la comisión pagada: no se puede cambiar su mes ni su valor (solo la observación o el día dentro del mismo mes).' });
        }
      }

      actualizarFila(HOJAS.pagos, 'id_pago', idPago, datosUpdate);
      invalidarCacheHojas([HOJAS.pagos]);
      lock.releaseLock();
      return jsonResponse({ ok:true, mensaje:'Pago actualizado' });
    }

    // --- CANCELAR VENTA (gestor o asesor que participa en la venta) ---
    if (action === 'cancelar_venta') {
      var idVentaCancel = body.id_venta;
      var idAsesorCV = body.id_asesor;
      if (!idVentaCancel) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Falta id_venta' }); }
      if (!idAsesorCV) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Falta id_asesor' }); }
      var asesorCV = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === idAsesorCV; });
      if (!puedeGestionarNegocio_(asesorCV, idVentaCancel)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Solo gerencia o un asesor que participa en la venta puede cancelarla' });
      }

      // Verificar que la venta exista y no esté ya cancelada
      var ventaC = leerHoja(HOJAS.ventas).find(function(v){ return v.id_venta === idVentaCancel; });
      if (!ventaC) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Venta "' + idVentaCancel + '" no encontrada' }); }
      if (String(ventaC.estado_venta).toUpperCase() === 'CANCELADA') {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'La venta ya estaba cancelada' });
      }

      actualizarFila(HOJAS.ventas, 'id_venta', idVentaCancel, { estado_venta: 'CANCELADA' });

      // Marcar todas las comisiones relacionadas como ANULADA (auditable, no se borran)
      var comSheet = getSheet(HOJAS.comisiones);
      var comData = comSheet.getDataRange().getValues();
      var comHeaders = comData[0];
      var idxNeg = comHeaders.indexOf('id_negocio');
      var idxEstado = comHeaders.indexOf('estado');
      var anuladas = 0;
      if (idxNeg !== -1 && idxEstado !== -1) {
        for (var r = 1; r < comData.length; r++) {
          if (String(comData[r][idxNeg]) === String(idVentaCancel)) {
            comSheet.getRange(r + 1, idxEstado + 1).setValue('ANULADA');
            anuladas++;
          }
        }
      }

      // Marcar todos los pagos de la venta cancelada como ANULADO
      // (evita pagos huerfanos apuntando a venta CANCELADA)
      asegurarColumnaEstadoPagos();
      var pagSheet = getSheet(HOJAS.pagos);
      var pagData = pagSheet.getDataRange().getValues();
      var pagHeaders = pagData[0];
      var idxPagVenta = pagHeaders.indexOf('id_venta');
      var idxPagEstado = pagHeaders.indexOf('estado');
      var pagosAnulados = 0;
      if (idxPagVenta !== -1 && idxPagEstado !== -1) {
        for (var p = 1; p < pagData.length; p++) {
          if (String(pagData[p][idxPagVenta]) === String(idVentaCancel)) {
            pagSheet.getRange(p + 1, idxPagEstado + 1).setValue('ANULADO');
            pagosAnulados++;
          }
        }
      }

      invalidarCacheHojas([HOJAS.ventas, HOJAS.comisiones, HOJAS.pagos]);
      lock.releaseLock();
      return jsonResponse({
        ok: true,
        mensaje: 'Venta cancelada. ' + anuladas + ' comision(es) anuladas, ' + pagosAnulados + ' pago(s) anulado(s).'
      });
    }

    // --- CANCELAR ARRIENDO (asesor dueño o gerente) ---
    // Anula: el arriendo, sus comisiones, y todos los cobros del contrato.
    if (action === 'cancelar_arriendo') {
      var idArrCancel = body.id_arriendo;
      var idAsesorCA = body.id_asesor;
      if (!idArrCancel) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Falta id_arriendo' }); }
      if (!idAsesorCA) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Falta id_asesor' }); }

      var asesorCA = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === idAsesorCA; });
      if (!asesorCA) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Asesor no encontrado' }); }

      asegurarColumnaEstadoArriendo();
      var arrC = leerHoja(HOJAS.arriendos).find(function(a){ return a.id_arriendo === idArrCancel; });
      if (!arrC) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Arriendo "' + idArrCancel + '" no encontrado' }); }
      if (String(arrC.estado_arriendo || '').toUpperCase() === 'CANCELADO') {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'El arriendo ya estaba cancelado' });
      }

      if (!puedeGestionarNegocio_(asesorCA, idArrCancel)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Solo puede cancelar arriendos en los que figura como asesor' });
      }

      actualizarFila(HOJAS.arriendos, 'id_arriendo', idArrCancel, { estado_arriendo: 'CANCELADO' });

      // Anular todas las comisiones del arriendo
      var comSheetA = getSheet(HOJAS.comisiones);
      var comDataA = comSheetA.getDataRange().getValues();
      var comHeadA = comDataA[0];
      var idxNegA = comHeadA.indexOf('id_negocio');
      var idxEstadoA = comHeadA.indexOf('estado');
      var anuladasA = 0;
      if (idxNegA !== -1 && idxEstadoA !== -1) {
        for (var rA = 1; rA < comDataA.length; rA++) {
          if (String(comDataA[rA][idxNegA]) === String(idArrCancel)) {
            comSheetA.getRange(rA + 1, idxEstadoA + 1).setValue('ANULADA');
            anuladasA++;
          }
        }
      }

      // Anular todos los cobros del arriendo (pendientes y ya cobrados)
      var cobSheet = getSheet(HOJAS.cobros_arriendo);
      var cobAnulados = 0;
      if (cobSheet) {
        var cobData = cobSheet.getDataRange().getValues();
        var cobHead = cobData[0];
        var idxCobArr = cobHead.indexOf('id_arriendo');
        var idxCobEstado = cobHead.indexOf('estado');
        if (idxCobArr !== -1 && idxCobEstado !== -1) {
          for (var cR = 1; cR < cobData.length; cR++) {
            if (String(cobData[cR][idxCobArr]) === String(idArrCancel)) {
              cobSheet.getRange(cR + 1, idxCobEstado + 1).setValue('ANULADO');
              cobAnulados++;
            }
          }
        }
      }

      invalidarCacheHojas([HOJAS.arriendos, HOJAS.comisiones, HOJAS.cobros_arriendo]);
      lock.releaseLock();
      return jsonResponse({
        ok: true,
        mensaje: 'Arriendo cancelado. ' + anuladasA + ' comisión(es) anuladas, ' + cobAnulados + ' cobro(s) anulado(s).'
      });
    }

    // --- EDITAR ARRIENDO (gestor o asesor que participa en el negocio) ---
    // Reescribe en sitio el arriendo, sus partes, comisiones y regenera los cobros proyectados.
    // body: { id_asesor, password, id_arriendo, datos, partes, comisiones_asesores }
    if (action === 'editar_arriendo') {
      var asesorEA = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === body.id_asesor; });
      var idArrE = body.id_arriendo;
      if (!idArrE) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Falta id_arriendo' }); }
      if (!puedeGestionarNegocio_(asesorEA, idArrE)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Solo gerencia o un asesor que participa en el negocio puede editarlo' });
      }
      var arrE = leerHoja(HOJAS.arriendos).find(function(a){ return a.id_arriendo === idArrE; });
      if (!arrE) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Arriendo "' + idArrE + '" no encontrado' }); }
      if (String(arrE.estado_arriendo || '').toUpperCase() === 'CANCELADO') {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'No se puede editar un arriendo cancelado' });
      }
      if (negocioBloqueadoPorCobro_(idArrE, 'arriendo')) {
        lock.releaseLock();
        return jsonResponse({ ok:false, requiere_cancelacion:true,
          error:'Este arriendo ya tiene bonificaciones cobradas de su mes; editarlo desincronizaría cuentas de cobro ya emitidas. Si está mal, cancélalo.' });
      }

      var datosEA = body.datos;
      if (!datosEA['año']) datosEA['año'] = arrE['año'] || new Date().getFullYear();
      if (numVal(datosEA.valor_canon) < 0 || numVal(datosEA.administracion) < 0 || numVal(datosEA.pct_comision_oficina) < 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Canon, administración y porcentaje no pueden ser negativos' });
      }
      if (numVal(datosEA.valor_canon) === 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'El valor del canon debe ser mayor a 0' });
      }
      var inmRefEA = leerHoja(HOJAS.inmuebles);
      var cliRefEA = leerHoja(HOJAS.clientes);
      var inmEA = inmRefEA.find(function(i){ return String(i.id_inmueble) === String(datosEA.id_inmueble); });
      if (!inmEA) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Inmueble "' + datosEA.id_inmueble + '" no existe' });
      }
      if (String(inmEA.estado || '').toLowerCase() === 'inactivo') {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'El inmueble "' + datosEA.id_inmueble + '" está inactivo. Reactívelo antes de editar el negocio.' });
      }
      // Duplicado: mismo inmueble + mes + año, excluyendo este mismo arriendo y los
      // cancelados (mismo criterio que registrar_arriendo).
      var dupEA = leerHoja(HOJAS.arriendos).find(function(a){
        return a.id_arriendo !== idArrE
          && String(a.id_inmueble) === String(datosEA.id_inmueble)
          && String(a.mes) === String(datosEA.mes)
          && String(a['año']) === String(datosEA['año'])
          && String(a.estado_arriendo || '').toUpperCase() !== 'CANCELADO';
      });
      if (dupEA) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Ya existe otro arriendo para ese inmueble en ' + datosEA.mes + '/' + datosEA['año'] + ' (' + dupEA.id_arriendo + ')' });
      }
      var mesesEA = parseInt(datosEA.meses_contrato, 10);
      if (!mesesEA || mesesEA <= 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'meses_contrato es obligatorio y debe ser un entero positivo' });
      }
      datosEA.meses_contrato = mesesEA;

      // Validaciones (sin escribir nada todavía)
      var errComEA = validarComisionesAsesores(body.comisiones_asesores, leerHoja(HOJAS.asesores));
      if (errComEA) { lock.releaseLock(); return jsonResponse({ ok:false, error: errComEA }); }
      var errRefEA = validarReferidos(datosEA);
      if (errRefEA) { lock.releaseLock(); return jsonResponse({ ok:false, error: errRefEA }); }
      var errPartesEA = validarYGuardarPartes(idArrE, 'arriendo', ['arrendador','arrendatario'], body.partes, cliRefEA, false);
      if (errPartesEA) { lock.releaseLock(); return jsonResponse({ ok:false, error: errPartesEA }); }

      // Colegaje (hereda de la fila si el cliente no envió el campo) y bono de captación
      delete datosEA.origen_prefill;
      heredarColegajeSiFalta_(datosEA, arrE);
      var errColEA = normalizarColegaje_(datosEA, 'arriendo');
      if (errColEA) { lock.releaseLock(); return jsonResponse({ ok:false, error: errColEA }); }

      // Calcular TODO antes de tocar la hoja: comisiones nuevas y cobros proyectados con
      // los valores nuevos. Si algún cálculo fallara, el negocio queda intacto.
      datosEA.id_arriendo = idArrE;
      var canonTotalEA = numVal(datosEA.valor_canon) + numVal(datosEA.administracion);
      aplicarColegaje_(datosEA, canonTotalEA * numVal(datosEA.pct_comision_oficina));
      datosEA.bono_captacion_pct = bonoCaptacionDe_(inmEA, datosEA['año'], datosEA.mes);
      var filasComEA = filasComisiones_(idArrE, body.comisiones_asesores);
      var filasCobEA = filasCobrosProyectados_(datosEA);
      asegurarColumnasColegaje_();

      // Borrados y escrituras dentro de conRespaldo_: si algo lanza a mitad, el arriendo
      // vuelve a como estaba (cabecera, partes, comisiones y cobros).
      var borrComEA, borrCobEA, verifComEA;
      conRespaldo_([
        { hoja: HOJAS.arriendos, col: 'id_arriendo', valor: idArrE, enSitio: true },
        { hoja: HOJAS.partes, col: 'id_negocio', valor: idArrE },
        { hoja: HOJAS.comisiones, col: 'id_negocio', valor: idArrE },
        { hoja: HOJAS.cobros_arriendo, col: 'id_arriendo', valor: idArrE }
      ], function(){
      // --- FASE 1: BORRAR (todos juntos, antes de escribir) ---
      borrarFilasPorColumna_(HOJAS.partes, 'id_negocio', idArrE);
      borrComEA = borrarFilasPorColumna_(HOJAS.comisiones, 'id_negocio', idArrE);
      borrCobEA = borrarFilasPorColumna_(HOJAS.cobros_arriendo, 'id_arriendo', idArrE);

      // --- FASE 2: ESCRIBIR ---
      actualizarFila(HOJAS.arriendos, 'id_arriendo', idArrE, datosEA);
      validarYGuardarPartes(idArrE, 'arriendo', ['arrendador','arrendatario'], body.partes, cliRefEA, true);
      verificarFilasDeNegocio_(HOJAS.partes, 'id_negocio', idArrE, body.partes.length);
      verifComEA = insertarFilasDeNegocio_(HOJAS.comisiones, 'id_negocio', idArrE,
        filasComEA, COLUMNAS.comisiones);
      verifComEA.borradas = borrComEA;
      });

      // Cobros proyectados con los valores nuevos (se pierden ediciones manuales de cobros).
      var advCobEA = '';
      var cobrosEA = 0;
      try {
        cobrosEA = escribirCobrosProyectados_(filasCobEA);
        verificarFilasDeNegocio_(HOJAS.cobros_arriendo, 'id_arriendo', idArrE, filasCobEA.length);
      } catch (eCobEA) {
        advCobEA = 'Arriendo actualizado, pero los cobros mensuales NO quedaron bien: ' +
          eCobEA.message + '. Se borraron ' + borrCobEA + ' cobro(s) viejo(s); revisa la hoja CobrosArriendo.';
      }

      invalidarCacheHojas([HOJAS.arriendos, HOJAS.comisiones, HOJAS.partes, HOJAS.cobros_arriendo]);
      Logger.log('[editar_arriendo] ' + idArrE + ' comisiones borradas=' + verifComEA.borradas +
        ' insertadas=' + verifComEA.insertadas + ' partes=' + body.partes.length +
        ' cobros borrados=' + borrCobEA + ' regenerados=' + cobrosEA);
      lock.releaseLock();
      return jsonResponse({ ok:true, id: idArrE, mensaje:'Arriendo actualizado',
        verificacion: { comisiones: verifComEA, partes: body.partes.length,
                        cobros: { borrados: borrCobEA, regenerados: cobrosEA } },
        advertencia: conAvisos_(advCobEA) || undefined });
    }

    // --- EDITAR VENTA (gestor o asesor que participa en el negocio) ---
    // Reescribe en sitio la venta, sus partes, comisiones y plan de pagos.
    // body: { id_asesor, password, id_venta, datos, partes, comisiones_asesores, pagos }
    if (action === 'editar_venta') {
      var asesorEV = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === body.id_asesor; });
      var idVntE = body.id_venta;
      if (!idVntE) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Falta id_venta' }); }
      if (!puedeGestionarNegocio_(asesorEV, idVntE)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Solo gerencia o un asesor que participa en el negocio puede editarlo' });
      }
      var vntE = leerHoja(HOJAS.ventas).find(function(v){ return v.id_venta === idVntE; });
      if (!vntE) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Venta "' + idVntE + '" no encontrada' }); }
      if (String(vntE.estado_venta || '').toUpperCase() === 'CANCELADA') {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'No se puede editar una venta cancelada' });
      }
      // Los meses ya liquidados NO bloquean toda la venta: más abajo (validarEdicionVentaLiquidada_)
      // solo se congelan los hitos de esos meses; los pendientes siguen editables.

      var datosEV = body.datos;
      if (!datosEV['año']) datosEV['año'] = vntE['año'] || new Date().getFullYear();
      if (numVal(datosEV.valor_base_comision) < 0 || numVal(datosEV.pct_comision_oficina) < 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Valor base y porcentaje no pueden ser negativos' });
      }
      if (numVal(datosEV.valor_base_comision) === 0) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'El valor base de la venta debe ser mayor a 0' });
      }
      var inmRefEV = leerHoja(HOJAS.inmuebles);
      var cliRefEV = leerHoja(HOJAS.clientes);
      var inmEV = inmRefEV.find(function(i){ return String(i.id_inmueble) === String(datosEV.id_inmueble); });
      if (!inmEV) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Inmueble "' + datosEV.id_inmueble + '" no existe' });
      }
      if (String(inmEV.estado || '').toLowerCase() === 'inactivo') {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'El inmueble "' + datosEV.id_inmueble + '" está inactivo. Reactívelo antes de editar el negocio.' });
      }

      // Validaciones (sin escribir todavía)
      var errComEV = validarComisionesAsesores(body.comisiones_asesores, leerHoja(HOJAS.asesores));
      if (errComEV) { lock.releaseLock(); return jsonResponse({ ok:false, error: errComEV }); }
      var errRefEV = validarReferidos(datosEV);
      if (errRefEV) { lock.releaseLock(); return jsonResponse({ ok:false, error: errRefEV }); }
      var errPartesEV = validarYGuardarPartes(idVntE, 'venta', ['vendedor','comprador'], body.partes, cliRefEV, false);
      if (errPartesEV) { lock.releaseLock(); return jsonResponse({ ok:false, error: errPartesEV }); }

      var valorBaseEV = numVal(datosEV.valor_base_comision);
      // Colegaje (hereda de la fila si el cliente no envió el campo). La comisión de
      // oficina NETA se calcula una sola vez y alimenta el plan de pagos y la fila.
      delete datosEV.origen_prefill;
      heredarColegajeSiFalta_(datosEV, vntE);
      var errColEV = normalizarColegaje_(datosEV, 'venta');
      if (errColEV) { lock.releaseLock(); return jsonResponse({ ok:false, error: errColEV }); }
      var comOfEV = aplicarColegaje_(datosEV, valorBaseEV * numVal(datosEV.pct_comision_oficina));
      // Pre-validar y construir el plan de pagos ANTES de escribir nada.
      // (construirPagosVenta_ maneja secundario por montos y primario por % de comisión.)
      var resPagosEV = null;
      if (body.pagos && body.pagos.length > 0) {
        resPagosEV = construirPagosVenta_(body.pagos, {
          valor_base_comision: valorBaseEV,
          comision_oficina: comOfEV
        });
        if (resPagosEV.error) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error: resPagosEV.error });
        }
      }

      // Aplicar cambios
      // Calcular y leer TODO antes de tocar la hoja (mismas fases que editar_arriendo).
      datosEV.id_venta = idVntE;
      datosEV.comision_por_punta = datosEV.comision_oficina / 2;
      var filasComEV = filasComisiones_(idVntE, body.comisiones_asesores);
      // Los pagos actuales se leen ANTES de borrarlos: de ahí salen las marcas de
      // "comisión del hito ya pagada" que se conservan emparejando por posición.
      var pagosPrevEV = leerHoja(HOJAS.pagos).filter(function(p){
        return String(p.id_venta || '').trim() === String(idVntE).trim();
      });
      var filasPagEV = (resPagosEV && resPagosEV.filas) ? resPagosEV.filas : [];
      var errLiqEV = validarEdicionVentaLiquidada_(idVntE, vntE, pagosPrevEV, filasPagEV, comOfEV, filasComEV);
      if (errLiqEV) { lock.releaseLock(); return jsonResponse({ ok:false, error: errLiqEV }); }
      // Hitos con la comisión ya pagada: se emparejan por id_pago (o por posición si el
      // cliente es viejo) y no pueden quitarse ni cambiar de mes/valor.
      var empEV = emparejarPagosPrev_(pagosPrevEV, filasPagEV);
      var errPagEV = validarHitosPagados_(pagosPrevEV, filasPagEV, empEV);
      if (errPagEV) { lock.releaseLock(); return jsonResponse({ ok:false, error: errPagEV }); }
      asegurarColumnasColegaje_();
      if (resPagosEV && resPagosEV.filas.length > 0) { asegurarColumnaPctPago(); asegurarColumnasPagado_(); }

      // Todo lo que borra/escribe va dentro de conRespaldo_: si algo lanza a mitad, la venta
      // vuelve a como estaba (antes, un fallo en Pagos dejaba la venta SIN partes ni comisiones).
      var borrComEV, borrPagEV, verifComEV, verifPagEV;
      conRespaldo_([
        { hoja: HOJAS.ventas, col: 'id_venta', valor: idVntE, enSitio: true },
        { hoja: HOJAS.partes, col: 'id_negocio', valor: idVntE },
        { hoja: HOJAS.comisiones, col: 'id_negocio', valor: idVntE },
        { hoja: HOJAS.pagos, col: 'id_venta', valor: idVntE }
      ], function(){
      // --- FASE 1: BORRAR ---
      borrarFilasPorColumna_(HOJAS.partes, 'id_negocio', idVntE);
      borrComEV = borrarFilasPorColumna_(HOJAS.comisiones, 'id_negocio', idVntE);
      borrPagEV = borrarFilasPorColumna_(HOJAS.pagos, 'id_venta', idVntE);

      // --- FASE 2: ESCRIBIR ---
      actualizarFila(HOJAS.ventas, 'id_venta', idVntE, datosEV);
      validarYGuardarPartes(idVntE, 'venta', ['vendedor','comprador'], body.partes, cliRefEV, true);
      verificarFilasDeNegocio_(HOJAS.partes, 'id_negocio', idVntE, body.partes.length);
      verifComEV = insertarFilasDeNegocio_(HOJAS.comisiones, 'id_negocio', idVntE,
        filasComEV, COLUMNAS.comisiones);
      verifComEV.borradas = borrComEV;

      // Plan de pagos con los valores nuevos (filas ya validadas arriba). Un hito emparejado
      // conserva su id_pago (y su estado y marcas); los nuevos reciben siguienteId, que mira
      // la hoja ya escrita (las filas viejas ya se borraron, así que no hay colisión).
      verifPagEV = insertarFilasDeNegocio_(HOJAS.pagos, 'id_venta', idVntE,
        filasPagEV, COLUMNAS.pagos,
        function(fila, i){
          var prev = empEV.prevDe[i];
          fila.id_pago = prev && prev.id_pago ? prev.id_pago : siguienteId(HOJAS.pagos, 'PAG');
          fila.id_venta = idVntE;
          fila.estado = prev ? (prev.estado || '') : '';
          delete fila.id_pago_prev;
          if (prev && comisionPagada_(prev)) {
            fila.comision_pagada = 'SI';
            fila.fecha_comision_pagada = prev.fecha_comision_pagada || '';
            fila.comision_pagada_por = prev.comision_pagada_por || '';
          }
        });
      verifPagEV.borradas = borrPagEV;
      });
      var advPagEV = '';
      var marcadosPrevEV = pagosPrevEV.filter(comisionPagada_);
      if (marcadosPrevEV.length > 0 && pagosPrevEV.length !== verifPagEV.insertadas) {
        advPagEV = empEV.modo === 'id'
          ? 'Cambió el número de cuotas (' + pagosPrevEV.length + ' → ' + verifPagEV.insertadas +
            '); la marca de comisión pagada se conservó en ' +
            marcadosPrevEV.map(function(p){ return p.id_pago; }).join(', ') + '.'
          : 'Cambió el número de cuotas y esta venta tenía ' + marcadosPrevEV.length +
            ' hito(s) con la comisión marcada como pagada. Revisa en Gestión cuáles quedaron marcados.';
      }
      recalcularPagadoVenta_(idVntE, body.id_asesor);

      invalidarCacheHojas([HOJAS.ventas, HOJAS.pagos, HOJAS.comisiones, HOJAS.partes]);
      Logger.log('[editar_venta] ' + idVntE + ' comisiones borradas=' + verifComEV.borradas +
        ' insertadas=' + verifComEV.insertadas + ' pagos=' + verifPagEV.insertadas +
        ' partes=' + body.partes.length);
      lock.releaseLock();
      return jsonResponse({ ok:true, id: idVntE, mensaje:'Venta actualizada',
        verificacion: { comisiones: verifComEV, pagos: verifPagEV, partes: body.partes.length },
        advertencia: conAvisos_(advPagEV) || undefined });
    }

    // --- MARCAR NEGOCIO COMO PAGADO (SOLO GERENTE) ---
    // Marca manual de gerencia: "ya le pagué a los asesores las comisiones de este negocio".
    // Es independiente del estado COBRADO/PARCIAL (que mira las cuotas que entran a la oficina).
    // body: { id_asesor, password, id_negocio, tipo: 'arriendo' | 'venta', pagado: true|false }
    if (action === 'marcar_pagado') {
      var asesorMP = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === body.id_asesor; });
      if (!esGerente_(asesorMP)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Solo la gerencia puede marcar un negocio como pagado' });
      }
      var idNegMP = body.id_negocio, tipoMP = body.tipo;
      if (!idNegMP || !tipoMP) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Faltan parámetros (id_negocio, tipo)' }); }
      if (tipoMP !== 'arriendo' && tipoMP !== 'venta') { lock.releaseLock(); return jsonResponse({ ok:false, error:'Tipo inválido (use arriendo o venta)' }); }

      var hojaMP = tipoMP === 'arriendo' ? HOJAS.arriendos : HOJAS.ventas;
      var colIdMP = tipoMP === 'arriendo' ? 'id_arriendo' : 'id_venta';
      var negMP = leerHoja(hojaMP).find(function(x){ return String(x[colIdMP]) === String(idNegMP); });
      if (!negMP) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Negocio "' + idNegMP + '" no encontrado' }); }
      var estadoMP = String(negMP.estado_arriendo || negMP.estado_venta || '').toUpperCase();
      if (estadoMP === 'CANCELADO' || estadoMP === 'CANCELADA') {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Un negocio cancelado no se puede marcar como pagado' });
      }

      var marcarMP = body.pagado !== false;
      asegurarColumnasPagado_();

      // --- ARRIENDO: la comisión se paga UNA vez → marca directa sobre el negocio ---
      if (tipoMP === 'arriendo') {
        actualizarFila(hojaMP, colIdMP, idNegMP, {
          pagado: marcarMP ? 'SI' : '',
          fecha_pagado: marcarMP ? hoyISO_() : '',
          pagado_por: marcarMP ? body.id_asesor : ''
        });
        invalidarCacheHojas([hojaMP]);
        Logger.log('[marcar_pagado] arriendo ' + idNegMP + ' -> ' + (marcarMP ? 'SI' : 'NO') + ' por ' + body.id_asesor);
        lock.releaseLock();
        return jsonResponse({
          ok: true, id: idNegMP, tipo: 'arriendo',
          pagado: marcarMP ? 'SI' : '',
          fecha_pagado: marcarMP ? hoyISO_() : '',
          pagado_por: marcarMP ? body.id_asesor : '',
          mensaje: marcarMP ? 'Arriendo marcado como PAGADO' : 'Marca de pagado retirada'
        });
      }

      // --- VENTA: la comisión se paga POR HITO ---
      // body.id_pago presente → marca ese hito. Ausente → marca/desmarca TODOS los hitos.
      var pagosMP = leerHoja(HOJAS.pagos).filter(function(p){
        return String(p.id_venta || '').trim() === String(idNegMP).trim()
          && String(p.estado || '').toUpperCase() !== 'ANULADO';
      });
      if (!pagosMP.length) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'La venta ' + idNegMP + ' no tiene cuotas/hitos que marcar' });
      }

      var afectadosMP = [];
      if (body.id_pago) {
        var hitoMP = pagosMP.find(function(p){ return String(p.id_pago).trim() === String(body.id_pago).trim(); });
        if (!hitoMP) {
          lock.releaseLock();
          return jsonResponse({ ok:false, error:'El hito "' + body.id_pago + '" no pertenece a ' + idNegMP });
        }
        marcarComisionPago_(hitoMP.id_pago, marcarMP, body.id_asesor);
        afectadosMP.push(String(hitoMP.id_pago));
      } else {
        pagosMP.forEach(function(p){
          marcarComisionPago_(p.id_pago, marcarMP, body.id_asesor);
          afectadosMP.push(String(p.id_pago));
        });
      }

      var resumenMP = recalcularPagadoVenta_(idNegMP, body.id_asesor);
      invalidarCacheHojas([HOJAS.ventas, HOJAS.pagos]);
      Logger.log('[marcar_pagado] venta ' + idNegMP + ' hitos=' + afectadosMP.join(',') +
        ' -> ' + (marcarMP ? 'SI' : 'NO') + ' (' + resumenMP.pagados + '/' + resumenMP.total + ') por ' + body.id_asesor);
      lock.releaseLock();
      return jsonResponse({
        ok: true, id: idNegMP, tipo: 'venta',
        pagado: resumenMP.todos ? 'SI' : '',
        fecha_pagado: resumenMP.todos ? hoyISO_() : '',
        pagado_por: resumenMP.todos ? body.id_asesor : '',
        hitos: { total: resumenMP.total, pagados: resumenMP.pagados },
        pagos_afectados: afectadosMP,
        comision_pagada: marcarMP ? 'SI' : '',
        fecha_comision_pagada: marcarMP ? hoyISO_() : '',
        comision_pagada_por: marcarMP ? body.id_asesor : '',
        mensaje: body.id_pago
          ? (marcarMP ? 'Hito marcado como pagado (' + resumenMP.pagados + '/' + resumenMP.total + ')'
                      : 'Marca del hito retirada (' + resumenMP.pagados + '/' + resumenMP.total + ')')
          : (marcarMP ? 'Todos los hitos marcados como pagados' : 'Marca de pagado retirada de todos los hitos')
      });
    }

    // --- ELIMINAR NEGOCIO (gestor: gerente o directora) ---
    // Borrado REAL: elimina el negocio y todas sus comisiones, partes y pagos/cobros,
    // pero SÓLO si nada se ha cobrado (ninguna bonificación cobrada lo toca). Si ya hubo
    // cobro, devuelve requiere_cancelacion para que el frontend ofrezca cancelar (soft).
    // body: { id_asesor, password, id_negocio, tipo: 'arriendo' | 'venta' }
    if (action === 'eliminar_negocio') {
      var asesorEL = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === body.id_asesor; });
      var idNegEL = body.id_negocio;
      var tipoEL = body.tipo;
      if (!idNegEL || !tipoEL) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Faltan parámetros (id_negocio, tipo)' }); }
      if (!puedeGestionarNegocio_(asesorEL, idNegEL)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Solo gerencia o un asesor que participa en el negocio puede eliminarlo' });
      }
      if (tipoEL !== 'arriendo' && tipoEL !== 'venta') { lock.releaseLock(); return jsonResponse({ ok:false, error:'Tipo inválido (use arriendo o venta)' }); }

      if (negocioBloqueadoPorCobro_(idNegEL, tipoEL)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, requiere_cancelacion:true,
          error:'Este negocio ya tiene bonificaciones cobradas de su mes. No se puede borrar sin desincronizar cuentas de cobro. Usa "Cancelar" para anularlo dejando rastro.' });
      }

      var borrado;
      if (tipoEL === 'arriendo') {
        borrado = borrarFilasPorColumna_(HOJAS.arriendos, 'id_arriendo', idNegEL);
        if (!borrado) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Arriendo "' + idNegEL + '" no encontrado' }); }
        borrarFilasPorColumna_(HOJAS.cobros_arriendo, 'id_arriendo', idNegEL);
      } else {
        borrado = borrarFilasPorColumna_(HOJAS.ventas, 'id_venta', idNegEL);
        if (!borrado) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Venta "' + idNegEL + '" no encontrada' }); }
        borrarFilasPorColumna_(HOJAS.pagos, 'id_venta', idNegEL);
      }
      var comBorradas = borrarFilasPorColumna_(HOJAS.comisiones, 'id_negocio', idNegEL);
      var parBorradas = borrarFilasPorColumna_(HOJAS.partes, 'id_negocio', idNegEL);

      invalidarCacheHojas([HOJAS.arriendos, HOJAS.ventas, HOJAS.pagos, HOJAS.cobros_arriendo, HOJAS.comisiones, HOJAS.partes]);
      lock.releaseLock();
      return jsonResponse({ ok:true, mensaje:'Negocio ' + idNegEL + ' eliminado por completo (' + comBorradas + ' comisión(es), ' + parBorradas + ' parte(s) y sus pagos/cobros).' });
    }

    // --- ELIMINAR ACCIÓN COMERCIAL ---
    // Cada asesor puede borrar SUS propias acciones; gerente/directora cualquiera.
    // body: { id_asesor, password, id_accion }
    if (action === 'eliminar_accion') {
      var idAccionEL = body.id_accion;
      if (!idAccionEL) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Falta parámetro (id_accion)' }); }
      var asesorAccEL = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === body.id_asesor; });
      if (!asesorAccEL) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Asesor no encontrado' }); }
      var filaAccEL = leerHoja(HOJAS.acciones).find(function(x){ return x.id_accion === idAccionEL; });
      if (!filaAccEL) { lock.releaseLock(); return jsonResponse({ ok:false, error:'Acción "' + idAccionEL + '" no encontrada' }); }
      if (!esGestor_(asesorAccEL) && filaAccEL.id_asesor !== body.id_asesor) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Sólo puede borrar sus propias acciones' });
      }
      var accBorradas = borrarFilasPorColumna_(HOJAS.acciones, 'id_accion', idAccionEL);
      if (!accBorradas) { lock.releaseLock(); return jsonResponse({ ok:false, error:'No se pudo eliminar la acción' }); }
      invalidarCacheHojas([HOJAS.acciones]);
      // Si era una captación, la fecha de captación del inmueble vuelve a la anterior (o se vacía)
      if (esTipoCaptacion_(filaAccEL.tipo) && filaAccEL.id_inmueble) recalcularCaptacionInmueble_(filaAccEL.id_inmueble);
      lock.releaseLock();
      return jsonResponse({ ok:true, mensaje:'Acción eliminada' });
    }

    // --- CREAR ASESOR (alta desde CasIA / CRM) ---
    // body: { action, id_asesor, password, nombre, vinculacion?, estado?, email?, rol? }
    // Permiso de gestión (esGestor_): lo pueden hacer tanto el gerente como la dirección
    // comercial. CasIA entra como el gerente (ASE-055), así que pasa. Solo llena las
    // columnas que aporta el CRM; cédula/banco/cuenta/password se completan luego
    // desde esta misma página de asesores. Devuelve el ASE-### que el CRM guarda
    // como id_asesor_gas para enlazar ambas bases.
    if (action === 'crear_asesor') {
      var asesorCA = leerHoja(HOJAS.asesores).find(function(a){ return a.id_asesor === body.id_asesor; });
      if (!esGestor_(asesorCA)) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Sólo gerencia o dirección comercial pueden crear asesores' });
      }

      var nombreCA = String(body.nombre || '').trim();
      if (!nombreCA) {
        lock.releaseLock();
        return jsonResponse({ ok:false, error:'Falta el nombre del asesor' });
      }

      // Evitar duplicados por nombre normalizado (misma regla que clientes).
      var nmAseNorm = normalizarNombre_(nombreCA);
      var dupAse = leerHoja(HOJAS.asesores).find(function(a){
        return normalizarNombre_(a.nombre) === nmAseNorm;
      });
      if (dupAse) {
        lock.releaseLock();
        return jsonResponse({
          ok:false,
          error:'Ya existe un asesor con ese nombre (' + dupAse.id_asesor + ' — ' + (dupAse.nombre || '') + ').',
          duplicado: dupAse
        });
      }

      var nuevoIdCA = siguienteId(HOJAS.asesores, 'ASE');
      // password_asesor: clave (6 dígitos) del nuevo asesor para esta página.
      // Es la MISMA que usa en el CRM. Va aparte de body.password, que son las
      // credenciales del gerente que validó la sesión arriba.
      agregarFila(HOJAS.asesores, COLUMNAS.asesores, {
        id_asesor: nuevoIdCA,
        nombre: nombreCA,
        vinculacion: String(body.vinculacion || 'Freelance'),
        estado: String(body.estado || 'Activo'),
        cedula: String(body.cedula || ''),
        ciudad_cc: String(body.ciudad_cc || ''),
        direccion: String(body.direccion || ''),
        banco: String(body.banco || ''),
        tipo_cuenta: String(body.tipo_cuenta || ''),
        numero_cuenta: String(body.numero_cuenta || ''),
        email: String(body.email || ''),
        password: String(body.password_asesor || ''),
        rol: String(body.rol || '')
      });
      invalidarCacheHojas([HOJAS.asesores]);
      lock.releaseLock();
      return jsonResponse({ ok:true, id_asesor: nuevoIdCA, mensaje:'Asesor creado' });
    }

    lock.releaseLock();
    return jsonResponse({ ok: false, error: 'Acción POST no reconocida: ' + action });

  } catch (err) {
    lock.releaseLock();
    return jsonResponse({ ok: false, error: err.message });
  }
}

// ===== NÚMERO A LETRAS (español, enteros positivos hasta miles de millones) =====
function numeroALetras(num) {
  num = Math.floor(Math.abs(Number(num) || 0));
  if (num === 0) return 'Cero';
  var UNI = ['','uno','dos','tres','cuatro','cinco','seis','siete','ocho','nueve','diez',
             'once','doce','trece','catorce','quince','dieciséis','diecisiete','dieciocho','diecinueve',
             'veinte','veintiuno','veintidós','veintitrés','veinticuatro','veinticinco','veintiséis','veintisiete','veintiocho','veintinueve'];
  var DEC = ['','','','treinta','cuarenta','cincuenta','sesenta','setenta','ochenta','noventa'];
  var CEN = ['','ciento','doscientos','trescientos','cuatrocientos','quinientos','seiscientos','setecientos','ochocientos','novecientos'];

  function menor1000(n) {
    if (n === 0) return '';
    if (n === 100) return 'cien';
    var c = Math.floor(n/100), r = n%100;
    var s = '';
    if (c) s += CEN[c];
    if (r) {
      if (s) s += ' ';
      if (r < 30) s += UNI[r];
      else {
        var d = Math.floor(r/10), u = r%10;
        s += DEC[d] + (u ? ' y ' + UNI[u] : '');
      }
    }
    return s;
  }

  var partes = [];
  var millones = Math.floor(num / 1000000);
  var miles    = Math.floor((num % 1000000) / 1000);
  var resto    = num % 1000;

  if (millones) {
    partes.push(millones === 1 ? 'un millón' : menor1000(millones) + ' millones');
  }
  if (miles) {
    partes.push(miles === 1 ? 'mil' : menor1000(miles) + ' mil');
  }
  if (resto) {
    partes.push(menor1000(resto));
  }
  var txt = partes.join(' ').trim();
  // Capitalizar primera letra
  return txt.charAt(0).toUpperCase() + txt.slice(1);
}

// ===== INICIALIZAR HOJAS =====
// Ejecuta esta función UNA VEZ para crear las hojas con encabezados
function inicializarHojas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HOJAS).forEach(key => {
    const nombre = HOJAS[key];
    let sheet = ss.getSheetByName(nombre);
    if (!sheet) {
      sheet = ss.insertSheet(nombre);
    }
    // Poner encabezados si la hoja está vacía
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(COLUMNAS[key]);
      // Formato encabezados
      const rango = sheet.getRange(1, 1, 1, COLUMNAS[key].length);
      rango.setFontWeight('bold');
      rango.setBackground('#1a3a5c');
      rango.setFontColor('#ffffff');
    }
  });
  SpreadsheetApp.getUi().alert('Hojas inicializadas correctamente');
}
