# Conversación 2026-12-21 — Se quita el aviso "Revisión de los datos" de Gestión

## Qué se reportó

Juan: arriba de Gestión aparece una caja roja "⚠ Revisión de los datos: 6 problema(s) por resolver y 2 aviso(s)".
Preguntó qué significa, si es grave, y pidió quitarla.

## Qué era

No era un error de la página. Es el aviso de salud agregado el 8-dic-2026: al abrir Gestión, la página llamaba a
`salud_sistema` y pintaba lo que encontrara en la hoja. Los hallazgos eran los mismos que se revisaron fila por
fila el 8-dic (`CONVERSACION_2026-12-08.md`, "Después del deploy") y que Juan decidió dejar como estaban:

- Residuos de borrados viejos: comisiones de VNT-052, VNT-060 y VNT-065; 12 cobros de ARR-212.
- VNT-059 (pago, partes y comisiones sin fila en Ventas), VNT-033 (cuotas suman el doble de la comisión),
  VNT-043 (sin asesores ni partes).
- VNT-046 (ASE-003 dos veces como Cerrador), VNT-022 y ARR-066 sin partes.
- Inmuebles de nombre parecido (hay repetidos reales y falsos positivos).

Ninguno afecta pagos ni liquidaciones hoy. El aviso salía siempre porque esos datos siguen sin arreglar.

## Cambios

`asesor.html`
- Se quitó el contenedor `#saludSistema`, la llamada desde `cargarGestion()` y la función `cargarSaludSistema()`.
- Subió también el cambio que estaba sin commit de la sesión anterior: Resultado por Asesor usa una casilla
  ("Ver") en vez del ojo para mostrar/ocultar los valores.

`README.md`
- Ya no menciona el aviso de Gestión.

`apps_script.js` no se tocó: `saludSistema_()`, `verSaludSistema()` y la acción `salud_sistema` siguen ahí. La
revisión se corre desde el editor de GAS.

## Verificación

- `npm test`: 28 de 28.
- Sin referencias a `saludSistema` en `asesor.html`.
- No se probó en el navegador: falta el deploy.

## Git

Commit `a0d6c09` subido a `origin/master` (github.com/juanzulu46/REDA3), junto con los dos commits que estaban
pendientes de subir (`dd6ca92`, `4521e97`).

## Migración del proyecto

Juan va a migrar el proyecto. Lo que NO está en GitHub (lo excluye `.gitignore`) y hay que copiar a mano:

- `documentos/` (Cuenta Cobro.docx, Informe de Gestion RED A3 2025.pdf, Informe_Gestion_Comercial_RED_A3_2025 v3.docx)
- `dashboard/DASHBOARD_REDA3.pbix`
- `node_modules/` no hace falta: `npm install`.

Tampoco viaja por GitHub lo que vive en Google: la hoja `data_set_final` y el proyecto de Apps Script con sus
implementaciones.

## Pendiente

1. Deploy: pegar `asesor.html` en el proyecto de producción (el de 28-ago), publicar nueva versión, Ctrl+F5 y
   confirmar que la caja ya no aparece en Gestión. Hasta entonces el aviso sigue saliendo.
2. Siguen sin resolver los datos: decisiones de Elisa / gerencia sobre VNT-059, VNT-033 y VNT-043, y la limpieza
   de los residuos. Quitar el aviso no los arregló.
3. Pendientes anteriores del 8-dic que sigan abiertos (`aplicarLimpiezaHojas()`, fusión VNT-085, giro a Julio Rubio).
