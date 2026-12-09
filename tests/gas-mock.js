// Simulador en memoria de los servicios de Google Apps Script que usa apps_script.js.
// Permite ejecutar el servidor real (doPost / api / funciones ver… y aplicar…) con Node,
// sin tocar la hoja de producción. Solo implementa lo que el código usa.
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

function letraCol(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
const vacio = v => v === '' || v === null || v === undefined;

class Hoja {
  constructor(libro, nombre, filas) {
    this.libro = libro; this.nombre = nombre;
    this.v = (filas || []).map(f => f.slice());   // valores
    this.f = this.v.map(f => f.map(() => ''));     // fórmulas ('' = sin fórmula)
    this.filtro = null;
    this.fallarAlEscribir = false;                 // para simular un fallo a mitad de un borrado
  }
  getName() { return this.nombre; }
  _asegurar(fila, col) {
    while (this.v.length < fila) { this.v.push([]); this.f.push([]); }
    const ancho = Math.max(col, ...this.v.map(r => r.length), 0);
    for (let r = 0; r < this.v.length; r++) {
      while (this.v[r].length < ancho) { this.v[r].push(''); this.f[r].push(''); }
    }
  }
  getLastRow() {
    for (let r = this.v.length - 1; r >= 0; r--) {
      if (this.v[r].some((x, c) => !vacio(x) || this.f[r][c] !== '')) return r + 1;
    }
    return 0;
  }
  getLastColumn() {
    let max = 0;
    for (let r = 0; r < this.v.length; r++) for (let c = this.v[r].length - 1; c >= max; c--) {
      if (!vacio(this.v[r][c]) || this.f[r][c] !== '') { max = c + 1; break; }
    }
    return max;
  }
  getDataRange() { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
  getRange(fila, col, nf, nc) { return new Rango(this, fila, col, nf || 1, nc || 1); }
  appendRow(fila) {
    const r = this.getLastRow() + 1;
    this._asegurar(r, fila.length);
    fila.forEach((x, c) => { this.v[r - 1][c] = x === undefined ? '' : x; this.f[r - 1][c] = ''; });
  }
  deleteRows(desde, n) { this.v.splice(desde - 1, n); this.f.splice(desde - 1, n); }
  getFilter() {
    if (!this.filtro) return null;
    const hoja = this;
    return { remove() { hoja.filtro = null; }, getRange() { return hoja.getDataRange(); }, getColumnFilterCriteria() { return null; } };
  }
  // --- utilidades para las pruebas ---
  ponerFormula(a1, formula, valor) {
    const m = /^([A-Z]+)(\d+)$/.exec(a1);
    let col = 0; for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64);
    const fila = Number(m[2]);
    this._asegurar(fila, col);
    this.f[fila - 1][col - 1] = formula; this.v[fila - 1][col - 1] = valor === undefined ? 0 : valor;
  }
  objetos() {
    const h = this.v[0] || [];
    return this.v.slice(1).filter(f => f.some(x => !vacio(x))).map(f => { const o = {}; h.forEach((k, i) => { o[k] = f[i]; }); return o; });
  }
}

class Rango {
  constructor(hoja, fila, col, nf, nc) { this.h = hoja; this.fila = fila; this.col = col; this.nf = nf; this.nc = nc; }
  getValues() {
    const out = [];
    for (let r = 0; r < this.nf; r++) {
      const f = [];
      for (let c = 0; c < this.nc; c++) { const x = (this.h.v[this.fila - 1 + r] || [])[this.col - 1 + c]; f.push(x === undefined ? '' : x); }
      out.push(f);
    }
    return out;
  }
  getFormulas() {
    const out = [];
    for (let r = 0; r < this.nf; r++) {
      const f = [];
      for (let c = 0; c < this.nc; c++) f.push((this.h.f[this.fila - 1 + r] || [])[this.col - 1 + c] || '');
      out.push(f);
    }
    return out;
  }
  getValue() { return this.getValues()[0][0]; }
  setValues(vals) {
    // fallarAlEscribir = n → las próximas n escrituras de esta hoja fallan (true = siempre).
    if (this.h.fallarAlEscribir) {
      if (typeof this.h.fallarAlEscribir === 'number') this.h.fallarAlEscribir--;
      throw new Error('Fallo simulado al escribir en ' + this.h.nombre);
    }
    if (vals.length !== this.nf || vals.some(f => f.length !== this.nc)) throw new Error('setValues: dimensiones no coinciden');
    this.h._asegurar(this.fila + this.nf - 1, this.col + this.nc - 1);
    for (let r = 0; r < this.nf; r++) for (let c = 0; c < this.nc; c++) {
      this.h.v[this.fila - 1 + r][this.col - 1 + c] = vals[r][c];
      this.h.f[this.fila - 1 + r][this.col - 1 + c] = '';   // setValues aplasta las fórmulas, como en Sheets
    }
    return this;
  }
  setValue(x) { return this.setValues(Array.from({ length: this.nf }, () => Array.from({ length: this.nc }, () => x))); }
  clearContent() {
    this.h._asegurar(this.fila + this.nf - 1, this.col + this.nc - 1);
    for (let r = 0; r < this.nf; r++) for (let c = 0; c < this.nc; c++) {
      this.h.v[this.fila - 1 + r][this.col - 1 + c] = ''; this.h.f[this.fila - 1 + r][this.col - 1 + c] = '';
    }
    return this;
  }
  setFontWeight() { return this; }
  getColumn() { return this.col; }
  getLastColumn() { return this.col + this.nc - 1; }
  getLastRow() { return this.fila + this.nf - 1; }
  getA1Notation() { return letraCol(this.col) + this.fila + ':' + letraCol(this.col + this.nc - 1) + (this.fila + this.nf - 1); }
}

class Libro {
  constructor() { this.hojas = {}; }
  agregar(nombre, encabezados, filasObj) {
    const filas = [encabezados.slice()];
    (filasObj || []).forEach(o => filas.push(encabezados.map(h => (o[h] === undefined ? '' : o[h]))));
    this.hojas[nombre] = new Hoja(this, nombre, filas);
    return this.hojas[nombre];
  }
  getSheetByName(n) { return this.hojas[n] || null; }
  getSheets() { return Object.values(this.hojas); }
}

function pad(n) { return String(n).padStart(2, '0'); }

// Carga apps_script.js en un contexto aislado con los servicios simulados.
function cargarServidor(libro) {
  const logs = [];
  const cache = {};
  const sandbox = {
    console,
    SpreadsheetApp: { getActiveSpreadsheet: () => libro, flush() {} },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {}, tryLock: () => true }) },
    CacheService: { getScriptCache: () => ({
      get: k => (k in cache ? cache[k] : null), put: (k, v) => { cache[k] = v; },
      remove: k => { delete cache[k]; }, removeAll: ks => ks.forEach(k => { delete cache[k]; }) }) },
    Utilities: { formatDate(d, tz, fmt) {
      const base = d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
      return /HH/.test(fmt) ? base + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds()) : base;
    } },
    Session: { getScriptTimeZone: () => 'America/Bogota' },
    Logger: { log: m => logs.push(String(m)) },
    ContentService: {
      MimeType: { JSON: 'json' },
      createTextOutput: s => ({ _s: s, setMimeType() { return this; }, getContent() { return this._s; } })
    }
  };
  const ctx = vm.createContext(sandbox);
  const codigo = fs.readFileSync(path.join(__dirname, '..', 'apps_script.js'), 'utf8');
  vm.runInContext(codigo, ctx, { filename: 'apps_script.js' });
  return {
    ctx, logs, libro,
    // Se copian los resultados al contexto de Node para poder compararlos con deepEqual.
    api: body => JSON.parse(JSON.stringify(ctx.api(body))),
    llamar: (nombre, ...args) => { const r = ctx[nombre](...args); return r === undefined ? r : JSON.parse(JSON.stringify(r)); },
    evaluar: expr => vm.runInContext(expr, ctx),
    limpiarCache: () => { Object.keys(cache).forEach(k => delete cache[k]); }
  };
}

module.exports = { Libro, Hoja, cargarServidor };
