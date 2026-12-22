# Control de Asistencia v11

## Manuales de operación

- [Manual para empleados](./MANUAL_EMPLEADO.md)
- [Manual para gerentes](./MANUAL_GERENTE.md)
- [Manual para administradores](./MANUAL_ADMINISTRADOR.md)

## Apps Script

1. Copia `Code.gs`, `Horarios.gs`, `Reporte.gs` y `Archivo.gs` al proyecto Apps Script.
2. Las funciones de inicialización y respaldo están en `Code.gs`: `configuracionInicial()` (solo instalación nueva), `instalarRespaldoDiario()` (crea el disparador diario) y `respaldoDiario()` (ejecución manual de prueba). **No ejecutes `configuracionInicial()` en una hoja ya configurada solo para activar la operación sin turnos.**
3. Para que aparezcan en el editor de Apps Script, copia y guarda allí la versión actual de `Code.gs`. Si no aparecen en la lista de funciones de tu proyecto, ese proyecto todavía no tiene esta versión del archivo. Ejecuta `instalarRespaldoDiario()` una vez y autoriza los permisos; después ejecuta `respaldoDiario()` manualmente una vez y verifica Drive y `Monitoreo`.
4. `instalarArchivoMensual()` está en `Archivo.gs` y configura el archivado mensual de registros. Ejecútala una vez si vas a usar ese archivado.
5. El importador de roles está en `Horarios.gs`, pero no se necesita para operar sin turnos. Si instalaste antes el escaneo automático, ejecuta `desinstalarImportadorHorarios()` una vez para detenerlo; esto conserva los archivos y datos importados.
6. Para que gerentes y administradores confirmen ajustes con contraseña y rostro, copia y guarda la versión nueva de `Code.gs`, ejecuta `prepararVinculoCuentasAdmin()` una vez y llena `admin!I` (`EMPLEADO_ID`) con el ID correspondiente de `BD!A` para cada cuenta. Las cuentas nuevas también deben quedar vinculadas a un empleado activo con descriptor facial. No ejecutes `configuracionInicial()` en una hoja existente.
7. Publica una nueva versión de la aplicación web cada vez que cambies el código.

El respaldo diario se guarda en la carpeta `Respaldos_Control_Asistencia` junto al archivo principal. Se crea una copia diaria del archivo principal y una copia mensual de cada archivo histórico; las copias con más de 365 días se envían a la papelera.

## Aplicación web

1. En `core.js`, configura `CFG.API` con la URL `/exec` de la implementación.
2. Publica todo el contenido de esta carpeta en GitHub Pages, incluidas `face-api.js` y `models/`.
3. Activa cada dispositivo con internet y espera a que se descarguen los recursos antes de probar sin conexión.
4. No necesitas cargar turnos para la operación nueva. El empleado registra entrada, comida, salida normal y, si corresponde, entrada y salida de tiempo extra.
5. Después de que la cámara identifica al empleado, este puede solicitar en `index.html` agregar una checada omitida o corregir una marca existente. Gerentes y administradores revisan y aprueban o rechazan la solicitud desde `reporte.html`, confirmando de nuevo la contraseña y el rostro vinculado a su cuenta. El sistema bloquea que la cuenta vinculada al mismo ID del empleado resuelva el ajuste. El movimiento de cabeza se comprueba en el navegador; es un control adicional, no una prueba antifraude infalible. En `admin.html`, ambos roles pueden consultar el seguimiento por sucursal en modo de solo lectura; gerentes quedan limitados a su sucursal.
6. En `evidencia-limpieza.html`, el empleado puede reconocer su rostro y registrar una o varias áreas limpiadas. Puede usar el área **Otra area** si escribe el nombre que falta. Se requieren al menos 3 fotografías. Puede elegir archivos o pulsar **Tomar fotos** para usar la cámara trasera del mismo dispositivo; las fotos se pueden eliminar antes del envío. Un administrador configura en `admin.html` el ID de la carpeta de Drive de cada sucursal; las fotos se guardan allí, dentro de una subcarpeta por fecha, y el detalle queda en `EvidenciasLimpieza`. Gerentes y administradores pueden consultar y generar el reporte PDF por fecha, sucursal y empleado desde la pestaña **Reportes PDF**.

## Operación sin turnos

Las marcas normales se guardan en `Registros`. Después de la salida normal, el empleado puede marcar `Entrada Tiempo Extra` y `Salida Tiempo Extra`; la salida crea una solicitud pendiente en `Revisiones`. RH/Admin la aprueba o rechaza desde `reporte.html`. El reporte distingue el tiempo extra registrado del autorizado.

Cada empleado puede tener un turno semanal distinto por día, con días de descanso y horas de entrada/salida. Gerentes solo pueden consultar y editar su sucursal; administradores pueden gestionar todas. `Administrar horarios` en `admin.html` permite consultar el reporte por sucursal y puesto, editar el turno semanal con fecha de vigencia, descargarlo como CSV compatible con Excel/Google Sheets e importar el mismo formato desde CSV/TSV, Excel `.xlsx` o una hoja de Google Sheets. Si una fecha de vigencia se deja vacía en el archivo, se usa la fecha indicada en el panel. Las filas se validan antes de guardar y se conserva el historial en `TurnosEmpleados`.

Los horarios antiguos en `HorariosEmpleados` se mantienen para preservar datos; los turnos semanales nuevos prevalecen para las fechas desde su vigencia. El reporte de asistencia usa el turno del día, omite los días de descanso del conteo de faltas y aplica 10 minutos de tolerancia: con entrada a las 08:00, una marca a las 08:10 no genera retardo y a las 08:15 genera 5 minutos. Los retardos con una justificación aprobada se muestran como justificados y no suman al total; una justificación pendiente no los exime. Si no hay turno vigente, el reporte muestra “Sin horario” y no calcula retardo.

La fila `Incidencias (ver hoja)` muestra solo el número de detalles por día. Pasa el cursor sobre el número para ver las filas correspondientes en `Detalle incidencias`. La pestaña conserva los detalles y se incluye como anexo al generar el PDF. Para consultar e imprimir un subconjunto, elige `Desde`, `Hasta` y `Sucursal` en la parte superior de `Detalle incidencias`, y marca la casilla `Buscar` (H2); también puedes ejecutar `Asistencia > Buscar detalles de incidencias`. La tabla queda filtrada por esos criterios. Cada búsqueda actualiza los detalles coincidentes sin duplicarlos y conserva los demás registros; las filas anteriores con el formato antiguo se migran al nuevo formato automáticamente.

El empleado también puede enviar una justificación asociada a una fecha y, opcionalmente, a una marca. RH/Admin puede aprobarla o rechazarla; el estado y el motivo aparecen en el reporte.

Los recordatorios automáticos por WhatsApp no están activados: Google Sheets no envía mensajes de WhatsApp por sí solo y la API oficial requiere alta de WhatsApp Business, credenciales y puede generar cargos. No se recopila el celular personal ni se envían mensajes sin una opción oficial confirmada y consentimiento específico. Una notificación web de la aplicación sería una alternativa distinta y requeriría que cada empleado la habilite en su dispositivo.

Para pedir un ajuste, el empleado abre `Solicitar ajuste de asistencia` después del reconocimiento facial, elige agregar una checada omitida o corregir una existente, captura la fecha/hora correcta y explica el motivo. Para reemplazar una marca, busca sus checadas de la fecha original y selecciona cuál desea corregir; no necesita conocer el ID interno de la operación. La solicitud no cambia los registros hasta que un gerente o administrador la apruebe. Las solicitudes y sus decisiones se conservan en `Revisiones` y `Auditoria`.

Las pestañas antiguas `Turnos` y `Horario semanal` y los archivos del importador mensual anterior no se usan para calcular retardos. No ejecutes `prepararHorarioSemanal()` ni `instalarImportadorHorarios()` para la operación actual. Las hojas `HorariosEmpleados` (horarios diarios existentes) y `TurnosEmpleados` (nuevo historial semanal) son datos activos; no las elimines.

`Revisiones` y `Auditoria` no son pestañas viejas: son necesarias para el flujo actual. En el seguimiento de `admin.html`, las solicitudes pendientes permanecen visibles y las aprobadas, rechazadas o revisadas solo se muestran durante el día en que se atendieron. El historial completo se conserva en las hojas. La aplicación puede recrearlas si faltan, pero una pestaña recreada empieza vacía; no las elimines si necesitas conservar solicitudes, decisiones o el historial de auditoría.

## Horarios anteriores

La configuración semanal y el importador mensual pertenecían al flujo anterior basado en turnos. No ejecutes `prepararHorarioSemanal()` ni `instalarImportadorHorarios()` para la operación actual. Las hojas de horario existentes se pueden quitar; `Revisiones` y `Auditoria` deben mantenerse.

Los ajustes aprobados conservan la solicitud y el registro original en `Revisiones`/`Auditoria`; al reemplazar una marca, la original se excluye de los reportes sin borrar la fila fuente. No se calcula pago de nómina.
