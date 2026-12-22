# Manual para gerentes

## Alcance del gerente

Tu cuenta está limitada a la sucursal asignada. Puedes consultar y editar horarios de empleados de esa sucursal, revisar sus reportes y atender solicitudes pendientes. No puedes cambiar a otra sucursal desde el reporte.

Todas estas secciones están en el panel unificado [Administración](./admin.html). El acceso a **Empleados** y **Evidencias** está restringido a administradores; si seleccionas una sección sin permiso, el panel muestra un aviso. Como gerente solo verás datos de tu sucursal.

## Administrar horarios

1. Abre `admin.html` e inicia sesión con tu usuario y contraseña.
2. Selecciona **Horarios y turnos** en la barra lateral y pulsa **Actualizar horarios**.
3. Busca al empleado de tu sucursal y pulsa **Editar horario**.
4. Captura entrada y salida en cada día laborable; deja ambos campos vacíos en los días de descanso y elige **Vigente desde**.
5. Pulsa **Guardar horario** y confirma el mensaje de éxito.

El panel también muestra el reporte por sucursal y puesto. **Descargar horarios / formato CSV** genera un archivo compatible con Excel y Google Sheets, que puedes modificar y volver a importar. También puedes importar `.xlsx`, `.csv`, `.tsv` o una URL/ID de Google Sheets; comparte la hoja con la cuenta propietaria de la aplicación. La fecha de vigencia del panel se usa como valor predeterminado si el archivo no incluye una por empleado. La importación valida todos los empleados, turnos y permisos antes de escribir.

El horario nuevo aplica desde la fecha indicada; los anteriores se conservan en el historial. Confirma la fecha antes de guardar, especialmente si el cambio debe iniciar en una fecha pasada. La tolerancia para la entrada es de 10 minutos: por ejemplo, con horario de 08:00, una entrada a las 08:10 no genera retardo y una a las 08:15 genera 5 minutos.

Los gerentes solo pueden consultar empleados activos de su sucursal. Si el horario no aparece o el empleado pertenece a otra sucursal, solicita apoyo a un administrador.

## Consultar el seguimiento

En el panel, **Seguimiento** muestra solicitudes agrupadas por sucursal y estado. Pulsa **Actualizar seguimiento** para volver a cargar la lista. Esta pantalla es de solo lectura; para responder una solicitud selecciona **Revisiones** en la barra lateral.

Las solicitudes pendientes permanecen visibles. Las revisiones completadas aparecen en este seguimiento solo durante el día en que se atendieron; el historial no se borra y permanece en las hojas `Revisiones` y `Auditoria`.

## Generar un reporte PDF

1. En el panel unificado, selecciona **Asistencia** en la barra lateral.
2. Verifica que aparezca tu sucursal. La selección está bloqueada para el gerente.
3. Elige un periodo: semana actual o anterior (jueves a miércoles), quincena actual o anterior, o captura fechas en **Del** y **Al**.
4. Para fechas personalizadas, usa un rango de hasta 31 días.
5. Pulsa **Generar PDF** y espera. Después elige **Abrir PDF** o **Descargar**.

El reporte muestra marcas, asistencia, horas trabajadas, tiempo extra registrado y autorizado, retardos e incidencias. La fila **Incidencias (ver hoja)** muestra un conteo compacto; el detalle está en el anexo.

El cálculo de retardo usa el turno semanal vigente para el día de la fecha; los días de descanso no suman como falta. Una justificación pendiente no elimina el retardo; una aprobada se muestra como justificada y no suma al total de retardos.

## Revisar solicitudes y autorizaciones

1. En el panel unificado, selecciona **Revisiones** en la barra lateral.
2. Pulsa **Actualizar pendientes** y abre la solicitud que corresponda.
3. Revisa empleado, sucursal, fecha, marca y motivo antes de decidir.
4. Usa la acción correspondiente:
   - **Justificación del empleado:** aprobar o rechazar.
   - **Tiempo extra:** si aparece el campo de minutos, captura los minutos que autorizas sin superar el máximo mostrado, o rechaza la solicitud.
   - **Tiempo extra registrado:** aprobar o rechazar el tiempo extra registrado.
   - **Solicitud de ajuste de asistencia:** aprobar o rechazar. Al decidir, vuelve a escribir tu contraseña y completa la verificación facial solicitada.
   - **Incidencia o secuencia:** marca como revisada o recházala, según corresponda.
5. Comprueba el mensaje de confirmación. Si la solicitud ya fue atendida, actualiza la lista.

Los ajustes de asistencia deben ser resueltos por otra persona autorizada: el sistema impide que la misma cuenta o el ID de empleado vinculado resuelva su propio ajuste. Para aprobar o rechazar ajustes, tu cuenta debe estar vinculada a un ID de empleado activo con descriptor facial en `admin!I`. Si falta esa vinculación, contacta al administrador.

## Consultar evidencias de limpieza

En `evidencia-limpieza.html`, pulsa **Reportes PDF** e inicia sesión con tu cuenta de gerente:

1. Verifica que aparezca tu sucursal; la selección de sucursal está limitada a la asignada a tu cuenta.
2. Captura las fechas **Del** y **Al**.
3. Pulsa **Buscar** para revisar las evidencias o **Ver PDF e imprimir** para generar el reporte.
4. En el resultado puedes consultar empleado, fecha, hora, áreas limpiadas, comentarios y abrir cada fotografía.
5. Usa **Abrir PDF** o **Descargar** después de generar el archivo.

El sistema no permite consultar evidencias de otras sucursales. Las fotografías se abren desde las carpetas de Drive configuradas por el administrador y los datos se conservan en `EvidenciasLimpieza`. No debes descargar, compartir ni publicar las imágenes fuera de los canales autorizados.

## Buscar detalles para imprimir

Si tienes acceso al libro de Google Sheets:

1. Abre la pestaña **Detalle incidencias**.
2. Selecciona **Desde**, **Hasta** y **Sucursal**.
3. Marca la casilla **Buscar** o usa **Asistencia > Buscar detalles de incidencias**.
4. Imprime la tabla filtrada con las opciones de impresión de Google Sheets.

La pestaña conserva los detalles anteriores; la búsqueda no elimina el historial.

## Buenas prácticas

- Verifica sucursal, periodo y motivo antes de aprobar o rechazar.
- No resuelvas solicitudes fuera de tu sucursal ni compartas tu contraseña.
- La pantalla de **Seguimiento** no sustituye la resolución en **Revisiones**.
- No borres ni alteres manualmente las hojas de historial para corregir una marca; usa el flujo de ajuste.
