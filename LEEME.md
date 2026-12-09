# Revisor ChatCenter para Excel en la web

## Resultado verificado en noviembre

El recuento de las fórmulas del libro reproduce **11,355 mensual y 11,352 diario**. La diferencia está en BACKUP, que muestra 868 en `I31` y 865 en `I65` de `CONSOLIDADO 2026`. Las filas 3518, 3519 y 3520 tienen el nombre GERMAN, tienen estatus y guardan el 11/10/2026 en la columna A. El mensual las cuenta y el diario las excluye por fecha.

`I3518` conserva el 10/11/2026 como parte de una fecha y hora. `I3519` e `I3520` solo conservan una hora. Confirma estas dos fechas con una versión anterior del libro antes de corregirlas. El libro original se conserva tal cual.

## Prueba en esta computadora

Con Node.js instalado, abre PowerShell en esta carpeta y ejecuta `npm install` y después `npm start`. El paquete de Microsoft puede pedir que confíes en su certificado de desarrollo de localhost. Abre https://localhost:3000 en el mismo navegador de Excel para verificar que carga sin un error de certificado. Deja la terminal abierta y sigue los pasos 3 a 5 de abajo con el manifest.xml generado. Para usarlo desde otros equipos, usa el alojamiento HTTPS descrito a continuación.

## Instalación con alojamiento HTTPS

1. Aloja **index.html, motor.js, panel.js, icon16.png, icon32.png e icon80.png** en la misma carpeta de un servidor HTTPS que tu navegador y Excel puedan abrir. La dirección del panel debe permitir que Excel lo cargue como iframe. Publica únicamente esos seis archivos del complemento.
2. En la carpeta del paquete, ejecuta `node preparar.mjs https://tu-dominio/ruta-del-revisor` con la URL real de esa carpeta. Esto genera `manifest.xml`.
3. Abre una copia del libro en Excel para la web. En **Inicio → Complementos → Más opciones**, elige **Cargar mi complemento** y selecciona `manifest.xml`. En cuentas de trabajo, la carga depende de las opciones habilitadas por el administrador de Microsoft 365.
4. Abre **ChatCenter → Abrir revisor**. Selecciona el consolidado y la hoja mensual. Pulsa **Encontrar diferencias**. Cada resultado abre la celda indicada.
5. Para guardar fechas y vigilar con el panel cerrado, pulsa **Activar vigilancia y recuperación** y espera a que indique vigilancia activa. Excel mantendrá el complemento en ejecución mientras el libro esté abierto y podrá iniciarlo al reabrir ese libro. La vigilancia aplica al par de hojas elegido. Puedes desactivarla desde el mismo botón.

[Instrucciones de carga de Microsoft](https://learn.microsoft.com/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)

## Cambios de mes y de año

El selector reconoce nombres como `DICIEMBRE 2026`, `ENERO 2027` y `CONSOLIDADO 2027`. Usa los rótulos de tu tabla y toma los criterios, rangos, nombres y fechas de las fórmulas COUNTIFS que Excel entrega a Office.js. Los totales por persona se muestran y se cotejan con los registros reconstruidos.

El bloque diario del archivo actual corresponde a un solo mes. Al seleccionar otro mes, cambia sus referencias y los argumentos de fecha en Excel como normalmente haces. Si una fórmula todavía apunta a noviembre o contiene otro año, el revisor señala la celda y muestra la conciliación como parcial. También señala estructuras de fórmula que el analizador no puede interpretar.

## Recuperación de fechas y errores

La fórmula de fecha del libro se refiere a su propia celda y depende del cálculo iterativo. El complemento guarda una fecha válida que haya visto previamente, asociada al libro, hoja y registro en este navegador. Si esa misma fila después muestra un valor de 1900 y se identifica con los mismos datos, vuelve a escribir la fecha respaldada como valor fijo. Se conserva el formato de la celda. Registrar un respaldo requiere activar la vigilancia antes de perder la fecha. Si falta respaldo, si la fila se desplazó o si cambiaron los datos que la identifican, el resultado queda para revisión manual.

Si ves una fecha de octubre en una hoja de noviembre, verifica el registro y el historial del libro. Para #REF!, fecha en texto, nombre excluido o estatus vacío, el panel muestra la dirección y el motivo disponible. La aplicación no envía los datos del libro al servidor. Las fechas y huellas de las filas se guardan en el almacenamiento local del navegador. Cambiar de navegador o borrar sus datos afecta el respaldo. Si el libro o la hoja impiden escribir en una celda, el panel muestra el error de recuperación.

El motor de conciliación se probó con los datos y fórmulas del libro de noviembre. La instalación y el funcionamiento con el panel cerrado requieren una prueba en la cuenta de Excel para la web donde se usará el complemento.


