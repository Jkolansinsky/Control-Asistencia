# Control de Asistencia v11

## Apps Script

1. Copia `Code.gs`, `Horarios.gs`, `Reporte.gs` y `Archivo.gs` al proyecto Apps Script.
2. En una instalación nueva, ejecuta `configuracionInicial()` una vez. Además de preparar las hojas existentes, crea `Turnos`, `Horario semanal`, `Revisiones` y `Auditoria`. Si la aplicación ya estaba configurada, ejecuta `prepararHorarioSemanal()` una vez para agregar la pestaña sin repetir la inicialización.
3. Ejecuta `instalarArchivoMensual()` y `instalarRespaldoDiario()` una vez desde el editor y autoriza los permisos solicitados.
4. La importación de roles mensuales es opcional: solo si todavía necesitas conservar ese flujo, crea la carpeta `Horarios Impresto` y ejecuta `instalarImportadorHorarios()`.
5. Ejecuta `respaldoDiario()` manualmente una vez y verifica la carpeta de Drive y la hoja `Monitoreo`.
6. Publica una nueva versión de la aplicación web cada vez que cambies el código.

El respaldo diario se guarda en la carpeta `Respaldos_Control_Asistencia` junto al archivo principal. Se crea una copia diaria del archivo principal y una copia mensual de cada archivo histórico; las copias con más de 365 días se envían a la papelera.

## Aplicación web

1. En `core.js`, configura `CFG.API` con la URL `/exec` de la implementación.
2. Publica todo el contenido de esta carpeta en GitHub Pages, incluidas `face-api.js` y `models/`.
3. Activa cada dispositivo con internet y espera a que se descarguen los recursos antes de probar sin conexión.
4. No necesitas cargar turnos para la operación nueva. El empleado registra entrada, comida, salida normal y, si corresponde, entrada y salida de tiempo extra.
5. Desde `reporte.html`, administradores y gerentes pueden revisar tiempo extra registrado, justificaciones, incidencias, marcas offline y solicitudes de corrección. Gerentes quedan limitados a su sucursal.

## Operación sin turnos

Las marcas normales se guardan en `Registros`. Después de la salida normal, el empleado puede marcar `Entrada Tiempo Extra` y `Salida Tiempo Extra`; la salida crea una solicitud pendiente en `Revisiones`. RH/Admin la aprueba o rechaza desde `reporte.html`. El reporte distingue el tiempo extra registrado del autorizado.

La entrada se compara con el límite anterior de media hora (`:00` o `:30`), con 10 minutos de tolerancia. Se reportan solo los minutos que exceden la tolerancia: por ejemplo, 06:20 usa como base 06:00 y resulta en 10 minutos de retardo; 12:35 usa 12:30 y queda dentro de tolerancia. Es una regla automática, no compara con un horario individual.

El empleado también puede enviar una justificación asociada a una fecha y, opcionalmente, a una marca. RH/Admin puede aprobarla o rechazarla; el estado y el motivo aparecen en el reporte.

Las pestañas y datos de horarios semanales/mensuales se conservan para no borrar información previa, pero ya no se usan para calcular retardos ni el nuevo tiempo extra. No hace falta configurar o importar horarios para esta operación.

## Horarios semanales guardados (opcional/compatibilidad)

Esta configuración solo es necesaria si quieres conservar el flujo anterior basado en turnos. La operación sin turnos descrita arriba no consulta esta pestaña. En una instalación ya existente, ejecuta `prepararHorarioSemanal()` para crear o actualizar `Horario semanal` y agregar una fila por empleado.

En cada fila, activa `ACTIVAR HORARIO`, marca los días de las semanas A y B, y captura entrada y salida. `INICIO_SEMANA_A` debe ser el lunes en que comienza la semana A; la siguiente semana será B y luego se alternan. Así puedes marcar, por ejemplo, domingo solo en A para que descanse un domingo sí y otro no. Si alguien nunca trabaja los viernes, deja `VIERNES_A` y `VIERNES_B` sin marcar. La entrada, salida y minutos de comida se comparten entre los días seleccionados de ambas semanas; la comida es opcional, pero si se indica debe ser de al menos 30 minutos. La tolerancia vacía equivale a 15 minutos. Si la comida cuenta como jornada, marca `COMIDA_CUENTA`. Los errores de configuración aparecen como una nota en la celda del ID. Los horarios de `HorariosMensuales` tienen prioridad durante su mes activo; al desactivar `ACTIVAR HORARIO`, se conserva como alternativa el horario anterior de `Turnos`.

## Importación de horarios mensuales (opcional/compatibilidad)

Este importador solo se necesita para conservar el flujo anterior basado en roles. Convierte cada PDF a Excel `.xlsx` o Google Sheets conservando los colores y sube los cuatro archivos del mismo mes a `Horarios Impresto`. Nombra los archivos incluyendo el periodo `AAAA-MM` y el tipo:

- `HORARIO_L-J_2026-11`
- `HORARIO_VIERNES_2026-11`
- `HORARIO_DOMINGO_EQUIPO1_2026-11`
- `HORARIO_DOMINGO_EQUIPO2_2026-11`

El importador revisa la carpeta cada hora y activa el mes solo cuando encuentra y valida los cuatro archivos. Los cuadros rojos del rol de domingo se interpretan como domingos asignados; las filas marcadas `(SABADO)` se aplican al sábado anterior. Los horarios y puestos importados quedan en `HorariosMensuales` y prevalecen sobre el horario semanal durante ese mes. Se conservan las versiones importadas y solo se usa la que aparece activa; si un archivo nuevo falla la validación, el horario activo anterior sigue vigente. Si un nombre no coincide con `BD`, la importación no reemplaza los horarios vigentes: agrega el nombre y su ID en `AliasHorarios`; el siguiente escaneo vuelve a intentarlo. El estado y los errores se muestran en Administración.

Las hojas fuente no especifican horarios de comida; la importación registra entrada, salida y puesto, sin inventar descansos.

Las correcciones aprobadas conservan la solicitud y el registro original en `Revisiones`/`Auditoria`; las anulaciones se excluyen de los reportes sin borrar la fila fuente. El tiempo extra nuevo se calcula entre sus dos marcas y solo aparece como autorizado después de aprobación de RH/Admin. No se calcula pago de nómina.

Las advertencias de jornada son referencias para revisión de RH, no una validación legal. Por ejemplo, un horario de 06:00 a 15:00 con 30 minutos de comida representa 8.5 horas efectivas y genera una advertencia; confirma los horarios, descansos y si la comida cuenta como jornada con RH antes de usarlos.
