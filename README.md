# Portal de Asesores — RED A3

Portal donde los asesores registran arriendos, ventas y acciones, y que calcula comisiones y bonificaciones.
La base de datos es la hoja de Google **`data_set_final`**. El servidor es Google Apps Script.

## Qué hay en la carpeta

| Archivo / carpeta | Qué es |
|---|---|
| `apps_script.js` | Servidor. Se pega en `Código.gs` del proyecto **App Asesores** de producción. |
| `asesor.html` | La página. Se pega en el archivo `asesor` del mismo proyecto. |
| `server.js`, `package.json` | Servidor local de pruebas (`npm start`, puerto 8080). Sirve `asesor.html` desde esta carpeta, así que los dos tienen que estar juntos en la raíz. |
| `tests/` | Pruebas automáticas (`npm test`). Ejecutan el servidor real contra una hoja simulada; no tocan producción. |
| `docs/sesiones/` | Registro de cada sesión de trabajo (`CONVERSACION_*`, `NOTAS_SESION_*`): decisiones, cambios y verificaciones. |
| `dashboard/` | Tablero de Power BI (`.pbix`, conectado a un conjunto de datos en la nube) y medidas DAX. |
| `documentos/` | Plantilla de cuenta de cobro e informes de gestión 2025. |

## Antes de desplegar: pruebas

`npm test` debe terminar sin fallos. Si se cambia cómo se borra, edita o registra un negocio, se agrega el caso a
`tests/servidor.test.js` (los datos de ejemplo están en `tests/datos.js`).

## Las hojas de datos son solo del sistema

En Ventas, Arriendos, Pagos, CobrosArriendo, Comisiones y Partes no se escriben fórmulas, no se dejan filtros puestos
y no se borran filas a mano. Una sola fórmula suelta impide eliminar los negocios que estén más arriba.
`verSaludSistema()` (o el aviso que aparece arriba de Gestión) dice si hay algo que arreglar;
`verLimpiezaHojas()` / `aplicarLimpiezaHojas()` quitan fórmulas sueltas y filas en blanco.

## Desplegar un cambio

1. Pegar `apps_script.js` y/o `asesor.html` en el proyecto **App Asesores** que se modificó por última vez el 28-ago y está
   vinculado a `data_set_final`. Ojo: hay otro proyecto con el mismo nombre que apunta a una hoja vieja. Ese no se toca.
2. Ir a **Implementar → Administrar implementaciones → ✏️ → Nueva versión**, sobre la implementación que usan los asesores,
   que es la que aparece en *Ejecuciones*.
3. Si se agregaron columnas, ejecutar `prepararColumnasNuevas`. Después, recargar el portal con Ctrl+F5.

Para correcciones de datos se usan las funciones que se ejecutan a mano desde el editor (`ver…` / `aplicar…`).
No hace falta publicar una versión nueva para eso. Siempre se corre primero la `ver…`, que no modifica nada.

## Respaldo

Repositorio en GitHub: `juanzulu46/REDA3`. Después de cada cambio se hace commit y push.
Los `.xlsx`, `.pbix`, `.docx` y `.pdf` no se suben al repositorio.
