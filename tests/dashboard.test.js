// Pruebas del cálculo de puntas del dashboard (funciones tomadas tal cual de asesor.html).
'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const html = fs.readFileSync(path.join(__dirname, '..', 'asesor.html'), 'utf8');

// Extrae el texto de `function nombre(...) {...}` contando llaves.
function extraer(nombre) {
  const ini = html.indexOf('function ' + nombre + '(');
  assert.ok(ini !== -1, 'no se encontró ' + nombre + ' en asesor.html');
  let i = html.indexOf('{', ini), nivel = 0;
  for (; i < html.length; i++) {
    if (html[i] === '{') nivel++;
    else if (html[i] === '}') { nivel--; if (nivel === 0) break; }
  }
  return html.slice(ini, i + 1);
}

function cargar(idsArr, idsVta, recibido) {
  const ctx = vm.createContext({
    _dashIdsSeparados: () => ({ arr: new Set(idsArr), vta: new Set(idsVta) }),
    _dashRecibidoPorVenta: () => recibido || {},
    mesesContratoDe: a => Number(a.meses_contrato) || 12
  });
  ['_dashPartPunta', '_dashFmtPuntas', '_dashCalcPyGAsesor'].forEach(n => vm.runInContext(extraer(n), ctx));
  return ctx;
}

const DATA = {
  arriendos: [{ id_arriendo: 'ARR-1', comision_oficina: 100000, meses_contrato: 12, id_inmueble: 'I1', mes: 3 }],
  ventas: [
    { id_venta: 'VNT-1', comision_oficina: 6000000, id_inmueble: 'I2', mes: 3 },
    { id_venta: 'VNT-2', comision_oficina: 4000000, id_inmueble: 'I3', mes: 4 },   // colegaje: solo una punta
    { id_venta: 'VNT-9', comision_oficina: 1000000, id_inmueble: 'I4', mes: 5 }    // fuera del período
  ],
  inmuebles: [],
  comisiones: [
    { id_asesor: 'A', id_negocio: 'ARR-1', punta: 'Captador', participacion: 1, valor_comision: 10 },
    { id_asesor: 'A', id_negocio: 'ARR-1', punta: 'Cerrador', participacion: 1, valor_comision: 10 },   // las dos puntas del mismo negocio
    { id_asesor: 'A', id_negocio: 'VNT-1', punta: 'Captador', participacion: 0.5, valor_comision: 10 },
    { id_asesor: 'B', id_negocio: 'VNT-1', punta: 'Captador', participacion: 0.5, valor_comision: 10 },
    { id_asesor: 'B', id_negocio: 'VNT-1', punta: 'Cerrador', participacion: '', valor_comision: 10 },  // vacía = punta completa
    { id_asesor: 'B', id_negocio: 'VNT-2', punta: 'Cerrador', participacion: 1, valor_comision: 10 },
    { id_asesor: 'A', id_negocio: 'VNT-9', punta: 'Captador', participacion: 1, valor_comision: 10 }
  ]
};

test('puntas por asesor: se cuentan por participación y solo en el período', () => {
  const ctx = cargar(['ARR-1'], ['VNT-1', 'VNT-2']);
  const a = ctx._dashCalcPyGAsesor(DATA, 'A', 2026, []);
  const b = ctx._dashCalcPyGAsesor(DATA, 'B', 2026, []);
  assert.deepEqual({ cap: a.puntas.cap, cie: a.puntas.cie }, { cap: 1.5, cie: 1 });
  assert.deepEqual({ cap: b.puntas.cap, cie: b.puntas.cie }, { cap: 0.5, cie: 2 });
  // Negocios: A tiene 2 (un arriendo con las dos puntas cuenta 1 negocio) y B tiene 2.
  assert.equal(a.total.n, 2);
  assert.equal(b.total.n, 2);
  // Total empresa: 2 negocios propios completos (4 puntas) + 1 colegaje (1 punta) = 5.
  assert.equal(a.puntas.cap + a.puntas.cie + b.puntas.cap + b.puntas.cie, 5);
});

test('puntas: un asesor sin negocios en el período queda en cero', () => {
  const ctx = cargar([], []);
  const a = ctx._dashCalcPyGAsesor(DATA, 'A', 2026, []);
  assert.deepEqual({ cap: a.puntas.cap, cie: a.puntas.cie, n: a.total.n }, { cap: 0, cie: 0, n: 0 });
});

test('formato de puntas', () => {
  const ctx = cargar([], []);
  assert.equal(ctx._dashFmtPuntas(3), '3');
  assert.equal(ctx._dashFmtPuntas(1.5), '1,5');
  assert.equal(ctx._dashFmtPuntas(0.3333333), '0,33');
  assert.equal(ctx._dashFmtPuntas(2.0000001), '2');
  assert.equal(ctx._dashFmtPuntas(''), '0');
});

test('todas las vistas del dashboard usan la misma regla de participación', () => {
  assert.equal((html.match(/Number\(c\.participacion\)\s*\|\|\s*0/g) || []).length, 1, 'solo _dashPartPunta lee la participación directamente');
  for (const n of ['_dashCalcRanking', '_dashCalcAsesoresScatter', '_dashCalcPyGAsesor']) {
    assert.match(extraer(n), /_dashPartPunta\(c\)/, n + ' debe usar _dashPartPunta');
  }
});

test('el script de asesor.html no tiene errores de sintaxis', () => {
  const bloques = [...html.matchAll(/<script(?![^>]*\bsrc=)[^>]*>([\s\S]*?)<\/script>/g)].map(m => m[1]);
  assert.ok(bloques.length > 0);
  bloques.forEach((b, i) => { assert.doesNotThrow(() => new vm.Script(b, { filename: 'asesor.html#script' + i })); });
});
