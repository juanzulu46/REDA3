// Pruebas del servidor (apps_script.js) sobre una hoja simulada. Ejecutar: npm test
'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { nuevoServidor, GERENTE, DIRECTORA, ASESOR } = require('./datos');

const eliminar = (srv, id, extra) => srv.api(Object.assign({ action: 'eliminar_negocio', tipo: 'venta', id_negocio: id }, DIRECTORA, extra || {}));
const cuentaNegocio = (srv, id) => ({
  ventas: srv.ids('Ventas', 'id_venta').filter(x => x === id).length,
  pagos: srv.ids('Pagos', 'id_venta').filter(x => x === id).length,
  comisiones: srv.ids('Comisiones', 'id_negocio').filter(x => x === id).length,
  partes: srv.ids('Partes', 'id_negocio').filter(x => x === id).length
});

// ---------- ELIMINAR ----------

test('eliminar: una fórmula debajo del negocio bloquea, dice la celda y no borra nada', () => {
  const srv = nuevoServidor();
  const antes = srv.foto();
  const r = eliminar(srv, 'VNT-085');
  assert.equal(r.ok, false);
  assert.equal(r.formulas, true);
  assert.match(r.error, /Ventas/);
  assert.match(r.error, /I7 \(=I2\/2\)/, 'el mensaje debe nombrar la celda y la fórmula');
  assert.match(r.error, /aplicarLimpiezaHojas/);
  assert.equal(srv.foto(), antes, 'no debe cambiar ninguna hoja');
});

test('eliminar: una fórmula en OTRA hoja del negocio también se detecta antes de borrar nada', () => {
  const srv = nuevoServidor({ conFormula: false });
  srv.hoja('Partes').ponerFormula('G20', '=SUM(F2:F13)', 12);
  const antes = srv.foto();
  const r = eliminar(srv, 'VNT-085', { confirmar_pagados: true });
  assert.equal(r.ok, false);
  assert.match(r.error, /Partes/);
  assert.match(r.error, /G20/);
  assert.equal(srv.foto(), antes, 'Ventas, Pagos y Comisiones no se debieron tocar');
});

test('eliminar: venta con cuotas ya pagadas pide confirmación aparte', () => {
  const srv = nuevoServidor({ conFormula: false });
  const antes = srv.foto();
  const r = eliminar(srv, 'VNT-085');
  assert.equal(r.ok, false);
  assert.equal(r.requiere_confirmar_pagados, true);
  assert.deepEqual(r.hitos, { total: 3, pagados: 2 });
  assert.equal(srv.foto(), antes);
});

test('eliminar: confirmada, borra el negocio de las cuatro hojas y deja intactos los demás', () => {
  const srv = nuevoServidor({ conFormula: false });
  const r = eliminar(srv, 'VNT-085', { confirmar_pagados: true });
  assert.equal(r.ok, true, r.error);
  assert.deepEqual(cuentaNegocio(srv, 'VNT-085'), { ventas: 0, pagos: 0, comisiones: 0, partes: 0 });
  assert.deepEqual(srv.ids('Ventas', 'id_venta'), ['VNT-051', 'VNT-093', 'VNT-094', 'VNT-095']);
  assert.deepEqual(cuentaNegocio(srv, 'VNT-095'), { ventas: 1, pagos: 1, comisiones: 2, partes: 2 });
  assert.equal(srv.ids('Pagos', 'id_pago').length, 4);
});

test('eliminar: si falla a mitad, el negocio se restaura completo', () => {
  const srv = nuevoServidor({ conFormula: false });
  srv.hoja('Comisiones').fallarAlEscribir = 1;   // Ventas y Pagos se borran; Comisiones falla
  const r = eliminar(srv, 'VNT-085', { confirmar_pagados: true });
  assert.equal(r.ok, false);
  assert.match(r.error, /restauró tal como estaba/);
  assert.deepEqual(cuentaNegocio(srv, 'VNT-085'), { ventas: 1, pagos: 3, comisiones: 2, partes: 2 });
  const v = srv.hoja('Ventas').objetos().find(x => x.id_venta === 'VNT-085');
  assert.equal(v.comision_oficina, 6718784);
  assert.equal(v.id_inmueble, 'INM-206');
  const p = srv.hoja('Pagos').objetos().filter(x => x.id_venta === 'VNT-085');
  assert.deepEqual(p.map(x => x.id_pago).sort(), ['PAG-134', 'PAG-135', 'PAG-136']);
  assert.equal(p.filter(x => x.comision_pagada === 'SI').length, 2, 'las marcas de pagado se conservan');
});

test('eliminar: negocio con bonificación ya cobrada sigue exigiendo cancelar', () => {
  const srv = nuevoServidor({ conFormula: false });
  const r = eliminar(srv, 'VNT-095');
  assert.equal(r.ok, false);
  assert.equal(r.requiere_cancelacion, true);
  assert.deepEqual(cuentaNegocio(srv, 'VNT-095'), { ventas: 1, pagos: 1, comisiones: 2, partes: 2 });
});

test('eliminar: negocio inexistente', () => {
  const srv = nuevoServidor({ conFormula: false });
  const r = eliminar(srv, 'VNT-999');
  assert.equal(r.ok, false);
  assert.match(r.error, /no encontrada/);
});

test('eliminar arriendo: borra arriendo, cobros, comisiones y partes', () => {
  const srv = nuevoServidor();   // la fórmula está en Ventas: no afecta a un arriendo
  const r = srv.api(Object.assign({ action: 'eliminar_negocio', tipo: 'arriendo', id_negocio: 'ARR-001' }, DIRECTORA));
  assert.equal(r.ok, true, r.error);
  assert.equal(srv.ids('Arriendos', 'id_arriendo').length, 0);
  assert.equal(srv.ids('CobrosArriendo', 'id_arriendo').length, 0);
  assert.equal(srv.ids('Comisiones', 'id_negocio').filter(x => x === 'ARR-001').length, 0);
  assert.equal(srv.ids('Comisiones', 'id_negocio').length, 10);
});

// ---------- SALUD Y LIMPIEZA ----------

test('salud: detecta la fórmula, las filas en blanco y los duplicados; solo gestores', () => {
  const srv = nuevoServidor();
  const antes = srv.foto();
  const r = srv.api(Object.assign({ action: 'salud_sistema' }, DIRECTORA));
  assert.equal(r.ok, true, r.error);
  const tipos = r.hallazgos.map(h => h.tipo);
  assert.ok(tipos.includes('formulas'));
  assert.ok(tipos.includes('filas_vacias'));
  assert.ok(tipos.includes('venta_duplicada'));
  assert.ok(tipos.includes('inmueble_duplicado'));
  assert.match(r.hallazgos.find(h => h.tipo === 'formulas').texto, /I7 \(=I2\/2\)/);
  assert.match(r.hallazgos.find(h => h.tipo === 'venta_duplicada').texto, /VNT-085 y VNT-095/);
  assert.match(r.hallazgos.find(h => h.tipo === 'inmueble_duplicado').texto, /INM-206.*INM-456/);
  assert.ok(r.criticos >= 1);
  assert.equal(srv.foto(), antes, 'la revisión es de solo lectura');
  const r2 = srv.api(Object.assign({ action: 'salud_sistema' }, ASESOR));
  assert.equal(r2.ok, false);
});

test('salud: detecta huérfanos, negocios a medias y participaciones que no suman', () => {
  const srv = nuevoServidor({ conFormula: false });
  srv.hoja('Pagos').appendRow(['PAG-999', 'VNT-777', '2026-01-01', 2026, 1, 100, '', '', 1, '', '', '']);
  srv.hoja('Comisiones').appendRow(['ASE-003', 'VNT-094', 10, 'Cerrador', 0.5, 'ACTIVA']);
  const filaPartes = srv.hoja('Partes');
  filaPartes.v = filaPartes.v.filter(f => f[1] !== 'VNT-093'); filaPartes.f = filaPartes.v.map(f => f.map(() => ''));
  const H = srv.llamar('saludSistema_');
  const texto = tipo => (H.find(h => h.tipo === tipo) || {}).texto || '';
  assert.match(texto('huerfanos'), /VNT-777/);
  assert.match(texto('incompletos'), /VNT-093 \(sin partes\)/);
  assert.match(texto('participacion'), /VNT-094 Cerrador = 150%/);
  assert.match(texto('asesor_repetido'), /VNT-094 Cerrador ASE-003/);
});

test('limpieza: el informe no toca nada; aplicar quita la fórmula suelta y las filas en blanco', () => {
  const srv = nuevoServidor();
  const antes = srv.foto();
  const informe = srv.llamar('verLimpiezaHojas');
  assert.match(informe, /Ventas!I7: fórmula suelta =I2\/2/);
  assert.match(informe, /3 fila\(s\) en blanco/);
  assert.equal(srv.foto(), antes);

  const res = srv.llamar('aplicarLimpiezaHojas');
  assert.match(res, /verificado/);
  const hV = srv.hoja('Ventas');
  assert.deepEqual(hV.v.slice(1, 6).map(f => f[0]), ['VNT-051', 'VNT-085', 'VNT-093', 'VNT-094', 'VNT-095']);
  assert.equal(hV.getLastRow(), 6);
  assert.ok(hV.f.every(f => f.every(x => x === '')), 'no quedan fórmulas');
  assert.equal(hV.objetos().find(x => x.id_venta === 'VNT-095').comision_oficina, 3359393, 'las filas subieron completas');
  const H = srv.llamar('saludSistema_');
  assert.ok(!H.some(h => h.tipo === 'formulas' || h.tipo === 'filas_vacias'));
  // Después de limpiar, eliminar ya no choca con la fórmula.
  assert.equal(eliminar(srv, 'VNT-085').requiere_confirmar_pagados, true);
});

test('limpieza: una fórmula en una fila de datos queda como valor', () => {
  const srv = nuevoServidor({ conFormula: false });
  srv.hoja('Ventas').ponerFormula('I3', '=H3/2', 3359392);
  srv.llamar('aplicarLimpiezaHojas');
  const hV = srv.hoja('Ventas');
  assert.equal(hV.f[2][8], '');
  assert.equal(hV.v[2][8], 3359392);
});

test('limpieza: con filtro activo no toca la hoja y lo avisa', () => {
  const srv = nuevoServidor();
  srv.hoja('Ventas').filtro = true;
  const antes = srv.foto();
  const res = srv.llamar('aplicarLimpiezaHojas');
  assert.match(res, /Con filtro activo NO se tocó: Ventas/);
  assert.equal(srv.foto(), antes);
});

// ---------- DUPLICADOS ----------

test('nombres de inmueble parecidos', () => {
  const srv = nuevoServidor();
  const p = (a, b) => srv.llamar('inmueblesParecidos_', a, b);
  assert.equal(p('Cormorán apto 606 T1 - etapa 1', 'Cormoran 606 T1'), true);
  assert.equal(p('Cormorán Apto T2-1005', 'cormoran torre 2 apartamento 1005'), true);
  assert.equal(p('Cormorán Apto T2-1005', 'Cormorán Apto T2- 1607'), false);
  assert.equal(p('Cormorán apto 606 T1', 'Cormorán apto 606 T2'), false);
  assert.equal(p('Casa Pinares 12', 'Casa Pinares 21'), false);
  assert.equal(p('Finca La Esperanza', 'Finca Esperanza'), true);
  assert.equal(p('Finca La Esperanza', 'Finca La Esperanza Alta'), false);
  assert.equal(p('', 'Cormoran'), false);
});

test('registrar venta: mismo comprador sobre un inmueble parecido → posible duplicado', () => {
  const srv = nuevoServidor({ conFormula: false });
  // Se quita VNT-095 para reproducir el momento en que se iba a crear.
  ['Ventas:id_venta', 'Pagos:id_venta', 'Comisiones:id_negocio', 'Partes:id_negocio'].forEach(s => {
    const [hoja, col] = s.split(':'); const h = srv.hoja(hoja); const i = h.v[0].indexOf(col);
    h.v = h.v.filter(f => f[i] !== 'VNT-095'); h.f = h.v.map(f => f.map(() => ''));
  });
  const antes = srv.foto();
  const r = srv.api(Object.assign({ action: 'registrar_venta',
    datos: { 'año': 2026, mes: 11, mercado: 'Primario', id_inmueble: 'INM-456', valor_base_comision: 167969650, pct_comision_oficina: 0.02 },
    partes: [{ rol: 'vendedor', id_cliente: 'CLI-474', participacion_pct: 1 }, { rol: 'comprador', id_cliente: 'CLI-366', participacion_pct: 1 }],
    comisiones_asesores: [], pagos: [] }, DIRECTORA));
  assert.equal(r.ok, false);
  assert.equal(r.posible_duplicado, true);
  assert.equal(r.motivo_duplicado, 'comprador_inmueble');
  assert.match(r.error, /VNT-085/);
  assert.match(r.error, /1 cuota\(s\) pendiente\(s\)/);
  assert.match(r.error, /Editar/);
  assert.equal(srv.foto(), antes, 'no se registró nada');
});

test('verificar_duplicado: explica el motivo y respeta la venta que se está editando', () => {
  const srv = nuevoServidor({ conFormula: false });
  const ver = extra => srv.api(Object.assign({ action: 'verificar_duplicado', tipo: 'ventas' }, DIRECTORA, extra));
  let r = ver({ id_inmueble: 'INM-206', mes: 9 });
  assert.equal(r.duplicado, true); assert.equal(r.motivo, 'inmueble_mes');
  r = ver({ id_inmueble: 'INM-206', mes: 9, excluir: 'VNT-085', id_comprador: 'CLI-366' });
  assert.equal(r.duplicado, true, 'al editar VNT-085 sí se ve su repetida VNT-095');
  assert.equal(r.motivo, 'comprador_inmueble'); assert.match(r.mensaje, /VNT-095/);
  r = ver({ id_inmueble: 'INM-160', mes: 6, excluir: 'VNT-051', id_comprador: 'CLI-400' });
  assert.equal(r.duplicado, false, 'al editar, la propia venta no cuenta ni se avisa por cuotas de otras ventas');
  r = ver({ id_inmueble: 'INM-100', mes: 12, id_comprador: 'CLI-366' });
  assert.equal(r.duplicado, true); assert.equal(r.motivo, 'comprador_cuotas');
  assert.match(r.mensaje, /VNT-085/);
  r = ver({ id_inmueble: 'INM-100', mes: 12, id_comprador: 'CLI-297' });
  assert.equal(r.duplicado, false, 'un vendedor repetido no es duplicado');
});

test('registrar inmueble: nombre parecido pide confirmación; confirmado se crea', () => {
  const srv = nuevoServidor({ conFormula: false });
  const cuerpo = Object.assign({ action: 'registrar_inmueble', datos: { nombre: 'Cormorán 1607 T2', ciudad: 'Pereira', zona: 'ZON-006', tipo: 'Apartamento', residencial_comercial: 'Residencial' } }, DIRECTORA);
  let r = srv.api(cuerpo);
  assert.equal(r.ok, false);
  assert.equal(r.posible_duplicado, true);
  assert.match(r.error, /INM-159/);
  assert.equal(srv.ids('Inmuebles', 'id_inmueble').length, 6);
  r = srv.api(Object.assign({}, cuerpo, { confirmar_duplicado: true }));
  assert.equal(r.ok, true, r.error);
  assert.equal(r.id, 'INM-457');
  r = srv.api(Object.assign({}, cuerpo, { datos: Object.assign({}, cuerpo.datos, { nombre: 'Mirador del Lago casa 4' }) }));
  assert.equal(r.ok, true, 'un inmueble realmente nuevo no pide nada');
});

// ---------- FUSIÓN VNT-095 → VNT-085 ----------

test('fusión: el informe no modifica nada y describe los cambios', () => {
  const srv = nuevoServidor({ conFormula: false });
  const antes = srv.foto();
  const inf = srv.llamar('verFusionVNT085');
  assert.match(inf, /origen_captacion ORI-003 → ORI-001/);
  assert.match(inf, /1007817\.6 → 1175787\.2/);
  assert.match(inf, /tarifa 17\.5%/);
  assert.match(inf, /Inmueble INM-456 .*se borra/);
  assert.match(inf, /se le deben \$83[.,]985/);
  assert.match(inf, /Nada se modificó/);
  assert.equal(srv.foto(), antes);
});

test('fusión: con la fórmula del caso real (encima de VNT-095) se aplica y no la daña', () => {
  const srv = nuevoServidor();
  const res = srv.llamar('aplicarFusionVNT085');
  assert.match(res, /APLICADO y verificado/);
  assert.equal(srv.hoja('Ventas').f[6][8], '=I2/2', 'la fórmula de I7 sigue en su sitio');
  assert.deepEqual(srv.ids('Ventas', 'id_venta').filter(Boolean), ['VNT-051', 'VNT-085', 'VNT-093', 'VNT-094']);
});

test('fusión: una fórmula DEBAJO de VNT-095 la frena; tras limpiar, queda VNT-085 completa', () => {
  const srv = nuevoServidor({ conFormula: false });
  srv.hoja('Ventas').ponerFormula('I8', '=I2/2', 1409375);
  const antes = srv.foto();
  let res = srv.llamar('aplicarFusionVNT085');
  assert.match(res, /I8 \(=I2\/2\)/);
  assert.match(res, /Nada se modificó/);
  assert.equal(srv.foto(), antes);

  srv.llamar('aplicarLimpiezaHojas');
  const bonAntes = JSON.stringify(srv.hoja('BonificacionesMes').v);
  res = srv.llamar('aplicarFusionVNT085');
  assert.match(res, /APLICADO y verificado/);

  assert.deepEqual(cuentaNegocio(srv, 'VNT-095'), { ventas: 0, pagos: 0, comisiones: 0, partes: 0 });
  assert.deepEqual(cuentaNegocio(srv, 'VNT-085'), { ventas: 1, pagos: 3, comisiones: 2, partes: 2 });
  assert.deepEqual(srv.ids('Ventas', 'id_venta'), ['VNT-051', 'VNT-085', 'VNT-093', 'VNT-094']);
  const v = srv.hoja('Ventas').objetos().find(x => x.id_venta === 'VNT-085');
  assert.equal(v.origen_captacion, 'ORI-001');
  assert.equal(v.pagado, 'SI');
  assert.equal(v.fecha_pagado, '2026-11-27');
  assert.equal(v.pagado_por, 'ASE-055');
  assert.equal(v['año'], 2026); assert.equal(v.mes, 9); assert.equal(v.comision_oficina, 6718784);
  const c3 = srv.hoja('Pagos').objetos().find(x => x.id_pago === 'PAG-136');
  assert.deepEqual([c3.id_venta, c3.fecha_pago, c3['año_pago'], c3.mes_pago, c3.valor_cobrado, c3.observacion, c3.comision_pagada, c3.fecha_comision_pagada, c3.comision_pagada_por],
    ['VNT-085', '2026-11-11', 2026, 11, 3359392, 'Escrituracion', 'SI', '2026-11-27', 'ASE-055']);
  const c1 = srv.hoja('Pagos').objetos().find(x => x.id_pago === 'PAG-134');
  assert.deepEqual([c1.mes_pago, c1['año_pago'], c1.comision_pagada, c1.fecha_comision_pagada], [2, 2023, 'SI', '2026-08-29'], 'las cuotas ya pagadas no cambian');
  const com = srv.hoja('Comisiones').objetos().filter(x => x.id_negocio === 'VNT-085');
  assert.equal(com.find(x => x.punta === 'Captador').valor_comision, 1175787.2);
  assert.equal(com.find(x => x.punta === 'Captador').id_asesor, 'ASE-017');
  assert.equal(com.find(x => x.punta === 'Cerrador').valor_comision, 2183604.8);
  assert.ok(!srv.ids('Inmuebles', 'id_inmueble').includes('INM-456'));
  assert.ok(srv.ids('Inmuebles', 'id_inmueble').includes('INM-206'));
  assert.equal(JSON.stringify(srv.hoja('BonificacionesMes').v), bonAntes, 'BonificacionesMes no se toca');
  assert.equal(srv.ids('Comisiones', 'id_negocio').length, 10);
  assert.equal(srv.ids('Pagos', 'id_pago').length, 6);

  // Segunda ejecución: no cambia nada.
  const despues = srv.foto();
  assert.match(srv.llamar('aplicarFusionVNT085'), /ya estaba aplicada/);
  assert.equal(srv.foto(), despues);
  // Y la revisión de salud ya no ve el duplicado.
  assert.ok(!srv.llamar('saludSistema_').some(h => h.tipo === 'venta_duplicada' || h.tipo === 'inmueble_duplicado' || h.nivel === 'critico'));
});

test('fusión: si los datos no son los esperados, no toca nada', () => {
  const srv = nuevoServidor({ conFormula: false });
  const hP = srv.hoja('Partes');
  hP.v.find(f => f[0] === 'PRT-969')[4] = 'CLI-400';   // otro comprador
  const antes = srv.foto();
  const res = srv.llamar('aplicarFusionVNT085');
  assert.match(res, /no se toca nada/);
  assert.match(res, /compradores no son los mismos/);
  assert.equal(srv.foto(), antes);
});

test('fusión: si el inmueble repetido lo usa otro negocio, no se borra', () => {
  const srv = nuevoServidor({ conFormula: false });
  srv.hoja('Acciones').appendRow(['ACC-001', 'ASE-017', '2026-11-01', 11, 'Captación', 'x', 'INM-456']);
  const res = srv.llamar('aplicarFusionVNT085');
  assert.match(res, /NO se borra \(lo usan ACC-001\)/);
  assert.match(res, /APLICADO y verificado/);
  assert.ok(srv.ids('Inmuebles', 'id_inmueble').includes('INM-456'));
});

test('fusión: si falla a mitad, todo vuelve a como estaba', () => {
  const srv = nuevoServidor({ conFormula: false });
  const antesV = JSON.stringify(srv.hoja('Ventas').objetos().find(x => x.id_venta === 'VNT-085'));
  srv.hoja('Partes').fallarAlEscribir = 1;
  assert.throws(() => srv.llamar('aplicarFusionVNT085'), /restauró tal como estaba/);
  assert.deepEqual(cuentaNegocio(srv, 'VNT-095'), { ventas: 1, pagos: 1, comisiones: 2, partes: 2 });
  assert.deepEqual(cuentaNegocio(srv, 'VNT-085'), { ventas: 1, pagos: 3, comisiones: 2, partes: 2 });
  assert.equal(JSON.stringify(srv.hoja('Ventas').objetos().find(x => x.id_venta === 'VNT-085')), antesV);
  const c3 = srv.hoja('Pagos').objetos().find(x => x.id_pago === 'PAG-136');
  assert.equal(c3.mes_pago, 9); assert.equal(c3.comision_pagada, '');
  assert.equal(srv.hoja('Comisiones').objetos().find(x => x.id_negocio === 'VNT-085' && x.punta === 'Captador').valor_comision, 1007817.6);
});
