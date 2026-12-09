// Datos de prueba: una copia reducida del caso real del 8-dic-2026 (Cormorán apto 606 T1).
// VNT-085 es el negocio real (3 cuotas, 2 pagadas); VNT-095 es su cuota 3 registrada como
// venta nueva sobre un inmueble creado otra vez; en Ventas hay tres filas en blanco con una
// fórmula suelta en la columna I, debajo de VNT-085 y encima de VNT-094.
'use strict';
const { Libro, cargarServidor } = require('./gas-mock');

const COL = {
  Asesores: ['id_asesor', 'nombre', 'vinculacion', 'estado', 'cedula', 'ciudad_cc', 'direccion', 'banco', 'tipo_cuenta', 'numero_cuenta', 'email', 'password', 'rol'],
  Inmuebles: ['id_inmueble', 'codigo_plataforma', 'nombre', 'ciudad', 'zona', 'tipo', 'residencial_comercial', 'estado', 'fecha_captacion', 'id_asesor_captador', 'id_accion_captacion'],
  Clientes: ['id_cliente', 'nombre', 'telefono', 'email', 'tipo_persona', 'tipo_documento', 'numero_documento', 'activo'],
  Arriendos: ['id_arriendo', 'año', 'mes', 'mercado', 'id_inmueble', 'valor_canon', 'administracion', 'pct_comision_oficina', 'comision_oficina',
    'oficina_captacion', 'origen_captacion', 'oficina_cierre', 'origen_cierre', 'referido_captador', 'numero_captador_r', 'valor_ref_captador',
    'referido_cerrador', 'numero_cerrador_r', 'valor_ref_cerrador', 'meses_contrato', 'estado_arriendo', 'pagado', 'fecha_pagado', 'pagado_por',
    'bono_captacion_pct', 'modalidad', 'tipo_colega', 'nombre_colega', 'pct_colega', 'comision_bruta'],
  // Mismo orden que la hoja real (pagado al final).
  Ventas: ['id_venta', 'año', 'mes', 'mercado', 'id_inmueble', 'valor_base_comision', 'pct_comision_oficina', 'comision_oficina', 'comision_por_punta',
    'oficina_captacion', 'origen_captacion', 'oficina_cierre', 'origen_cierre', 'referido_captador', 'numero_captador_r', 'valor_ref_captador',
    'referido_cerrador', 'numero_cerrador_r', 'valor_ref_cerrador', 'estado_venta', 'modalidad', 'tipo_colega', 'nombre_colega', 'pct_colega',
    'comision_bruta', 'pagado', 'fecha_pagado', 'pagado_por'],
  Pagos: ['id_pago', 'id_venta', 'fecha_pago', 'año_pago', 'mes_pago', 'valor_cobrado', 'observacion', 'estado', 'pct_pago', 'comision_pagada', 'fecha_comision_pagada', 'comision_pagada_por'],
  Comisiones: ['id_asesor', 'id_negocio', 'valor_comision', 'punta', 'participacion', 'estado'],
  Partes: ['id_parte', 'id_negocio', 'tipo_negocio', 'rol', 'id_cliente', 'participacion_pct'],
  Oficina: ['id_oficina', 'nombre'],
  Origen: ['id_origen', 'nombre', 'circulo'],
  Zona: ['id_zona', 'comuna', 'ciudad'],
  Acciones: ['id_accion', 'id_asesor', 'fecha', 'mes', 'tipo', 'descripcion', 'id_inmueble'],
  TipoAccion: ['id_tipo', 'nombre', 'activo', 'puntaje'],
  Bonificaciones: ['categoria', 'minimo', 'fijo', 'pct'],
  Parametros: ['clave', 'valor'],
  CobrosArriendo: ['id_cobro', 'id_arriendo', 'año_cobro', 'mes_cobro', 'fecha_pago', 'valor_cobrado', 'estado', 'observacion'],
  BonificacionesMes: ['id_bonmes', 'id_asesor', 'año', 'mes', 'fecha', 'categoria', 'comision_generada', 'acciones_mes', 'fijo', 'pct_variable', 'variable', 'total', 'continuidad', 'calculado_en', 'cobrada_en'],
  Ppto: ['año', 'mes', 'concepto', 'valor']
};

const GERENTE = { id_asesor: 'ASE-055', password: 'clave-gerente' };
const DIRECTORA = { id_asesor: 'ASE-010', password: 'clave-directora' };
const ASESOR = { id_asesor: 'ASE-017', password: 'clave-asesor' };

function venta(id, anio, mes, inm, base, pct, orgCap, extra) {
  const com = Math.round(base * pct * 100) / 100;
  return Object.assign({ id_venta: id, 'año': anio, mes, mercado: 'Primario', id_inmueble: inm, valor_base_comision: base,
    pct_comision_oficina: pct, comision_oficina: com, comision_por_punta: com / 2, oficina_captacion: 'OFI-001', origen_captacion: orgCap,
    oficina_cierre: 'OFI-001', origen_cierre: 'ORI-001', valor_ref_captador: 0, valor_ref_cerrador: 0, estado_venta: 'ACTIVA', comision_bruta: com }, extra || {});
}

// conFormula: deja en Ventas las tres filas en blanco con la fórmula suelta (caso real).
function crearLibro(opciones) {
  const o = Object.assign({ conFormula: true }, opciones || {});
  const L = new Libro();
  L.agregar('Asesores', COL.Asesores, [
    { id_asesor: 'ASE-003', nombre: 'Andrea Londoño', vinculacion: 'Freelance', estado: 'Activo', password: 'x3', rol: 'asesor' },
    { id_asesor: 'ASE-010', nombre: 'Elisa Arango', vinculacion: 'Empleado', estado: 'Activo', password: DIRECTORA.password, rol: 'directora' },
    { id_asesor: 'ASE-017', nombre: 'Julio Rubio', vinculacion: 'Freelance', estado: 'Activo', password: ASESOR.password, rol: 'asesor' },
    { id_asesor: 'ASE-055', nombre: 'Germán Zuluaga', vinculacion: 'Empleado', estado: 'Activo', password: GERENTE.password, rol: 'gerente' }
  ]);
  L.agregar('Inmuebles', COL.Inmuebles, [
    { id_inmueble: 'INM-100', nombre: 'Casa Pinares 12', ciudad: 'Pereira', zona: 'ZON-001', tipo: 'Casa', residencial_comercial: 'Residencial', estado: 'Disponible' },
    { id_inmueble: 'INM-159', nombre: 'Cormorán Apto T2- 1607', ciudad: 'Pereira', zona: 'ZON-006', tipo: 'Apartamento', residencial_comercial: 'Residencial', estado: 'Disponible' },
    { id_inmueble: 'INM-160', nombre: 'Cormorán Apto T2-1005', ciudad: 'Pereira', zona: 'ZON-006', tipo: 'Apartamento', residencial_comercial: 'Residencial', estado: 'Disponible' },
    { id_inmueble: 'INM-206', nombre: 'Cormorán apto 606 T1 - etapa 1', ciudad: 'Pereira', zona: 'ZON-006', tipo: 'Apartamento', residencial_comercial: 'Residencial', estado: 'Disponible' },
    { id_inmueble: 'INM-442', nombre: 'Reserva del Bosque apto 301', ciudad: 'Pereira', zona: 'ZON-002', tipo: 'Apartamento', residencial_comercial: 'Residencial', estado: 'Disponible' },
    { id_inmueble: 'INM-456', nombre: 'Cormoran 606 T1', ciudad: 'Pereira', zona: 'ZON-006', tipo: 'Apartamento', residencial_comercial: 'Residencial', estado: 'Disponible' }
  ]);
  L.agregar('Clientes', COL.Clientes, [
    { id_cliente: 'CLI-297', nombre: 'Proyectos Urbanos', activo: 'SI' },
    { id_cliente: 'CLI-366', nombre: 'Angela Maria Restrepo Londoño', activo: 'SI' },
    { id_cliente: 'CLI-400', nombre: 'Otro Comprador', activo: 'SI' },
    { id_cliente: 'CLI-474', nombre: 'Proyectos Urbanos SAS', activo: 'SI' }
  ]);
  L.agregar('Arriendos', COL.Arriendos, [
    { id_arriendo: 'ARR-001', 'año': 2026, mes: 10, mercado: 'Secundario', id_inmueble: 'INM-100', valor_canon: 2000000, pct_comision_oficina: 0.08,
      comision_oficina: 160000, meses_contrato: 12, estado_arriendo: 'ACTIVO' }
  ]);
  L.agregar('CobrosArriendo', COL.CobrosArriendo, [
    { id_cobro: 'COB-001', id_arriendo: 'ARR-001', 'año_cobro': 2026, mes_cobro: 10, fecha_pago: '2026-10-01', valor_cobrado: 160000, estado: 'COBRADO' }
  ]);

  const hV = L.agregar('Ventas', COL.Ventas, [
    venta('VNT-051', 2026, 6, 'INM-160', 225500000, 0.025, 'ORI-002'),
    venta('VNT-085', 2026, 9, 'INM-206', 335939200, 0.02, 'ORI-003'),
    venta('VNT-093', 2026, 10, 'INM-159', 217850000, 0.02, 'ORI-002')
  ]);
  if (o.conFormula) {
    // Filas 5 a 7 en blanco; la 7 tiene "=I2/2" en la columna I (comision_por_punta).
    hV.ponerFormula('I7', '=I2/2', 1409375);
  }
  [venta('VNT-094', 2026, 11, 'INM-442', 419137400, 0.025, 'ORI-001'),
   venta('VNT-095', 2026, 11, 'INM-456', 167969650, 0.02, 'ORI-001', { comision_oficina: 3359393, comision_por_punta: 1679696.5, comision_bruta: 3359393, pagado: 'SI', fecha_pagado: '2026-11-27', pagado_por: 'ASE-055' })
  ].forEach(v => hV.appendRow(COL.Ventas.map(h => (v[h] === undefined ? '' : v[h]))));

  L.agregar('Pagos', COL.Pagos, [
    { id_pago: 'PAG-090', id_venta: 'VNT-051', fecha_pago: '2026-06-10', 'año_pago': 2026, mes_pago: 6, valor_cobrado: 5637500, observacion: 'Unico', pct_pago: 1 },
    { id_pago: 'PAG-134', id_venta: 'VNT-085', fecha_pago: '2023-02-01', 'año_pago': 2023, mes_pago: 2, valor_cobrado: 1343757, observacion: 'Vinculacion', pct_pago: 0.2, comision_pagada: 'SI', fecha_comision_pagada: '2026-08-29', comision_pagada_por: 'ASE-055' },
    { id_pago: 'PAG-135', id_venta: 'VNT-085', fecha_pago: '2025-05-01', 'año_pago': 2025, mes_pago: 5, valor_cobrado: 2015635, observacion: 'Punto Equilibrio', pct_pago: 0.3, comision_pagada: 'SI', fecha_comision_pagada: '2026-08-29', comision_pagada_por: 'ASE-055' },
    { id_pago: 'PAG-136', id_venta: 'VNT-085', fecha_pago: '2026-09-15', 'año_pago': 2026, mes_pago: 9, valor_cobrado: 3359392, observacion: 'Escrituracion', pct_pago: 0.5 },
    { id_pago: 'PAG-180', id_venta: 'VNT-093', fecha_pago: '2026-10-05', 'año_pago': 2026, mes_pago: 10, valor_cobrado: 4357000, observacion: 'Unico', pct_pago: 1 },
    { id_pago: 'PAG-188', id_venta: 'VNT-094', fecha_pago: '2026-11-03', 'año_pago': 2026, mes_pago: 11, valor_cobrado: 10478435, observacion: 'Unico', pct_pago: 1 },
    { id_pago: 'PAG-189', id_venta: 'VNT-095', fecha_pago: '2026-11-11', 'año_pago': 2026, mes_pago: 11, valor_cobrado: 3359393, observacion: 'Esrituracion', pct_pago: 1, comision_pagada: 'SI', fecha_comision_pagada: '2026-11-27', comision_pagada_por: 'ASE-055' }
  ]);
  L.agregar('Comisiones', COL.Comisiones, [
    { id_asesor: 'ASE-003', id_negocio: 'ARR-001', valor_comision: 300000, punta: 'Captador', participacion: 1, estado: 'ACTIVA' },
    { id_asesor: 'ASE-003', id_negocio: 'ARR-001', valor_comision: 300000, punta: 'Cerrador', participacion: 1, estado: 'ACTIVA' },
    { id_asesor: 'ASE-003', id_negocio: 'VNT-051', valor_comision: 845625, punta: 'Captador', participacion: 1, estado: 'ACTIVA' },
    { id_asesor: 'ASE-003', id_negocio: 'VNT-051', valor_comision: 845625, punta: 'Cerrador', participacion: 1, estado: 'ACTIVA' },
    { id_asesor: 'ASE-017', id_negocio: 'VNT-085', valor_comision: 1007817.6, punta: 'Captador', participacion: 1, estado: 'ACTIVA' },
    { id_asesor: 'ASE-003', id_negocio: 'VNT-085', valor_comision: 2183604.8, punta: 'Cerrador', participacion: 1, estado: 'ACTIVA' },
    { id_asesor: 'ASE-003', id_negocio: 'VNT-093', valor_comision: 653550, punta: 'Captador', participacion: 1, estado: 'ACTIVA' },
    { id_asesor: 'ASE-003', id_negocio: 'VNT-093', valor_comision: 653550, punta: 'Cerrador', participacion: 1, estado: 'ACTIVA' },
    { id_asesor: 'ASE-003', id_negocio: 'VNT-094', valor_comision: 1833726, punta: 'Captador', participacion: 1, estado: 'ACTIVA' },
    { id_asesor: 'ASE-003', id_negocio: 'VNT-094', valor_comision: 1833726, punta: 'Cerrador', participacion: 1, estado: 'ACTIVA' },
    { id_asesor: 'ASE-017', id_negocio: 'VNT-095', valor_comision: 587893.77, punta: 'Captador', participacion: 1, estado: 'ACTIVA' },
    { id_asesor: 'ASE-003', id_negocio: 'VNT-095', valor_comision: 1091802.73, punta: 'Cerrador', participacion: 1, estado: 'ACTIVA' }
  ]);
  L.agregar('Partes', COL.Partes, [
    { id_parte: 'PRT-001', id_negocio: 'ARR-001', tipo_negocio: 'arriendo', rol: 'arrendador', id_cliente: 'CLI-297', participacion_pct: 1 },
    { id_parte: 'PRT-002', id_negocio: 'ARR-001', tipo_negocio: 'arriendo', rol: 'arrendatario', id_cliente: 'CLI-400', participacion_pct: 1 },
    { id_parte: 'PRT-500', id_negocio: 'VNT-051', tipo_negocio: 'venta', rol: 'vendedor', id_cliente: 'CLI-297', participacion_pct: 1 },
    { id_parte: 'PRT-501', id_negocio: 'VNT-051', tipo_negocio: 'venta', rol: 'comprador', id_cliente: 'CLI-400', participacion_pct: 1 },
    { id_parte: 'PRT-731', id_negocio: 'VNT-085', tipo_negocio: 'venta', rol: 'vendedor', id_cliente: 'CLI-297', participacion_pct: 1 },
    { id_parte: 'PRT-732', id_negocio: 'VNT-085', tipo_negocio: 'venta', rol: 'comprador', id_cliente: 'CLI-366', participacion_pct: 1 },
    { id_parte: 'PRT-900', id_negocio: 'VNT-093', tipo_negocio: 'venta', rol: 'vendedor', id_cliente: 'CLI-297', participacion_pct: 1 },
    { id_parte: 'PRT-901', id_negocio: 'VNT-093', tipo_negocio: 'venta', rol: 'comprador', id_cliente: 'CLI-400', participacion_pct: 1 },
    { id_parte: 'PRT-960', id_negocio: 'VNT-094', tipo_negocio: 'venta', rol: 'vendedor', id_cliente: 'CLI-297', participacion_pct: 1 },
    { id_parte: 'PRT-961', id_negocio: 'VNT-094', tipo_negocio: 'venta', rol: 'comprador', id_cliente: 'CLI-400', participacion_pct: 1 },
    { id_parte: 'PRT-968', id_negocio: 'VNT-095', tipo_negocio: 'venta', rol: 'vendedor', id_cliente: 'CLI-474', participacion_pct: 1 },
    { id_parte: 'PRT-969', id_negocio: 'VNT-095', tipo_negocio: 'venta', rol: 'comprador', id_cliente: 'CLI-366', participacion_pct: 1 }
  ]);
  L.agregar('Oficina', COL.Oficina, [{ id_oficina: 'OFI-001', nombre: 'Principal' }]);
  L.agregar('Origen', COL.Origen, [
    { id_origen: 'ORI-001', nombre: 'Circulo de Influencia', circulo: 'con' },
    { id_origen: 'ORI-002', nombre: 'Cliente Oficina', circulo: 'sin' },
    { id_origen: 'ORI-003', nombre: 'Constructora', circulo: 'sin' }
  ]);
  L.agregar('Zona', COL.Zona, [{ id_zona: 'ZON-006', comuna: 'Cerritos', ciudad: 'Pereira' }]);
  L.agregar('Acciones', COL.Acciones, []);
  L.agregar('TipoAccion', COL.TipoAccion, []);
  L.agregar('Bonificaciones', COL.Bonificaciones, []);
  L.agregar('Parametros', COL.Parametros, []);
  L.agregar('Ppto', COL.Ppto, []);
  L.agregar('BonificacionesMes', COL.BonificacionesMes, [
    { id_bonmes: 'BNM-228', id_asesor: 'ASE-017', 'año': 2026, mes: 11, fecha: '2026-11-30', categoria: 'PIEDRA (1/2)', comision_generada: 1679696.5,
      acciones_mes: 5, fijo: 78250, pct_variable: 0.04, variable: 67187.86, total: 145438, continuidad: 'INICIAL', calculado_en: '2026-12-02', cobrada_en: '2026-12-02' }
  ]);
  return L;
}

function nuevoServidor(opciones) {
  const libro = crearLibro(opciones);
  const srv = cargarServidor(libro);
  srv.hoja = n => libro.getSheetByName(n);
  // ids de una columna, en el orden de la hoja (sin filas en blanco)
  srv.ids = (hoja, col) => srv.hoja(hoja).objetos().map(o => o[col]);
  srv.foto = () => JSON.stringify(Object.values(libro.hojas).map(h => [h.nombre, h.v, h.f]));
  return srv;
}

module.exports = { nuevoServidor, crearLibro, GERENTE, DIRECTORA, ASESOR, COL };
