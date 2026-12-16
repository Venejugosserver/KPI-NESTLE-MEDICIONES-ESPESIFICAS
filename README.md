# Dashboard interactivo y dinámico Nestlé

Tablero mensual de Venejugos con negociaciones especiales, KPI en kilos, KPI de activaciones y carga desde Excel.

## Abrir el tablero

Extrae el ZIP y abre `index.html`. Mantén las carpetas `assets` y `vendor` junto a la página. El sitio funciona sin instalar dependencias y está listo para alojarse como sitio estático.

## Usar el tablero

- Cambia de mes con el calendario. En diciembre de 2026 se excluyen automáticamente los feriados del 24, 25 y 31. En cada cuadro, selecciona una categoría del gráfico para ver su acumulado, meta y proyección. Cambia la escala para ver valores absolutos o porcentajes de la meta.
- En **Carga de Excel**, adjunta el Reporte General o pega las celdas que contienen categoría, venta en kilos y clientes activados. El tablero procesa el archivo en el navegador y actualiza los tres indicadores del mes.
- En **KPI de activaciones**, la meta general es el total de clientes del maestro Nestlé. El Reporte General permite contar cada código de cliente y dirección una sola vez si está activo en cualquier categoría Nestlé del mes. El porcentaje general divide ese conteo entre el maestro.
- La primera apertura muestra diciembre de 2026 con las cuotas confirmadas, el ajuste del 2 % y las bases de clientes. Las ventas y los clientes activados se incorporan al cargar el Reporte General. El botón **Ver ejemplo** abre una vista de demostración. Las ediciones y los resultados ingresados se guardan en el navegador donde se usan.

## Cargar datos JSON

El ZIP incluye `dataset.json`, una plantilla de diciembre de 2026 con las cuotas y bases confirmadas como referencia. Completa los campos `negociacionesKg`, `kpiKg` o `clientesActivados` correspondientes. Los valores `null` conservan el acumulado guardado para esa fila.

En **Carga de Excel**, selecciona el mes y adjunta el archivo en **Archivo de datos (.json)**. También puedes usar el `dataset.json` del Reporte General o un resumen como este:

```json
{
  "mes": "2026-12",
  "filas": [
    { "categoria": "Caldos", "ventaKg": 425, "clientesActivados": 32 },
    { "categoria": "Sopas", "negociacionesKg": 100, "kpiKg": 125 }
  ]
}
```

Un resumen puede incluir el campo `clientesActivadosUnicos` en el nivel principal si ya se calculó desde el detalle de ventas. Si solo se ingresan conteos por categoría, el total de activados queda pendiente hasta cargar el detalle o el total único verificado.

El resumen también puede ser una lista directa o estar dentro de `data`, `datos`, `rows`, `registros`, `records` o `categorias`. Para importar una matriz, incluye los encabezados en su primera fila o en un campo `encabezados` o `headers`. Los registros actualizan los acumulados de ese mes y conservan sus cuotas y bases.

## Conexión con GitHub

En **Carga de Excel**, ingresa un repositorio, la rama y un token personal con acceso de lectura al contenido. Si dejas la rama vacía, se verifica la rama predeterminada. El repositorio y la rama se guardan en el navegador cuando la verificación es exitosa. Puedes marcar **Recordar el token en esta pestaña** antes de publicar para reutilizarlo hasta cerrar la pestaña. **Olvidar token** lo borra de esa sesión.

Para publicar, carga primero las ventas o activaciones del mes. Ingresa un token de GitHub con permiso **Contents: Read and write**, selecciona **Publicar datos en GitHub** y confirma el repositorio, la rama y el mes. La publicación crea o reemplaza `dataset.json` en la raíz y guarda solo las cifras por categoría, las cuotas y las bases. La web carga los nuevos acumulados de ese archivo al abrirse y conserva las ediciones locales mientras la publicación siga siendo la misma. El **Historial de publicaciones** guarda en el navegador la fecha, el mes, el repositorio y la rama, con un enlace al JSON de cada publicación en GitHub.

## Identidad gráfica

El sitio incluye el logo de Venejugos. Usa Helvetica Now para títulos y Helvetica Thai para párrafos cuando el dispositivo dispone de esas fuentes. En los demás dispositivos usa Helvetica Neue, Arial o la fuente sin remates del navegador. Los archivos de las tipografías propietarias se instalan por separado.
