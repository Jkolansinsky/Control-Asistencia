# Control de Asistencia v11

## Apps Script

1. Copia `Code.gs`, `Horarios.gs`, `Reporte.gs` y `Archivo.gs` al proyecto Apps Script.
2. Las funciones de inicialización y respaldo están en `Code.gs`: `configuracionInicial()` (solo instalación nueva), `instalarRespaldoDiario()` (crea el disparador diario) y `respaldoDiario()` (ejecución manual de prueba). **No ejecutes `configuracionInicial()` en una hoja ya configurada solo para activar la operación sin turnos.**
3. Para que aparezcan en el editor de Apps Script, copia y guarda allí la versión actual de `Code.gs`. Si no aparecen en la lista de funciones de tu proyecto, ese proyecto todavía no tiene esta versión del archivo. Ejecuta `instalarRespaldoDiario()` una vez y autoriza los permisos; después ejecuta `respaldoDiario()` manualmente una vez y verifica Drive y `Monitoreo`.
4. `instalarArchivoMensual()` está en `Archivo.gs` y configura el archivado mensual de registros. Ejecútala una vez si vas a usar ese archivado.
5. El importador de roles está en `Horarios.gs`, pero no se necesita para operar sin turnos. Si instalaste antes el escaneo automático, ejecuta `desinstalarImportadorHorarios()` una vez para detenerlo; esto conserva los archivos y datos importados.
6. Publica una nueva versión de la aplicación web cada vez que cambies el código.

El respaldo diario se guarda en la carpeta `Respaldos_Control_Asistencia` junto al archivo principal. Se crea una copia diaria del archivo principal y una copia mensual de cada archivo histórico; las copias con más de 365 días se envían a la papelera.

## Aplicación web

1. En `core.js`, configura `CFG.API` con la URL `/exec` de la implementación.
2. Publica todo el contenido de esta carpeta en GitHub Pages, incluidas `face-api.js` y `models/`.
3. Activa cada dispositivo con internet y espera a que se descarguen los recursos antes de probar sin conexión.
4. No necesitas cargar turnos para la operación nueva. El empleado registra entrada, comida, salida normal y, si corresponde, entrada y salida de tiempo extra.
5. Desde `reporte.html`, administradores y gerentes pueden revisar tiempo extra registrado, justificaciones, incidencias, marcas offline y solicitudes de corrección. En `admin.html`, ambos roles pueden consultar el seguimiento de revisiones por sucursal en modo de solo lectura; gerentes quedan limitados a su sucursal.

## Operación sin turnos

Las marcas normales se guardan en `Registros`. Después de la salida normal, el empleado puede marcar `Entrada Tiempo Extra` y `Salida Tiempo Extra`; la salida crea una solicitud pendiente en `Revisiones`. RH/Admin la aprueba o rechaza desde `reporte.html`. El reporte distingue el tiempo extra registrado del autorizado.

La entrada se compara con el límite anterior de media hora (`:00` o `:30`), con 10 minutos de tolerancia. Se reportan solo los minutos que exceden la tolerancia: por ejemplo, 06:20 usa como base 06:00 y resulta en 10 minutos de retardo; 12:35 usa 12:30 y queda dentro de tolerancia. Es una regla automática, no compara con un horario individual.

El empleado también puede enviar una justificación asociada a una fecha y, opcionalmente, a una marca. RH/Admin puede aprobarla o rechazarla; el estado y el motivo aparecen en el reporte.

Las pestañas `Turnos` y `Horario semanal` ya no se necesitan en la operación actual; puedes eliminarlas y la aplicación ya no las recrea al guardar empleados o ejecutar la configuración inicial. Los datos/archivos de horarios mensuales tampoco se usan para estos cálculos. No hace falta configurar o importar horarios.

`Revisiones` y `Auditoria` no son pestañas viejas: son necesarias para el flujo actual. La aplicación puede recrearlas si faltan, pero una pestaña recreada empieza vacía; no las elimines si necesitas conservar solicitudes, decisiones o el historial de auditoría.

## Horarios anteriores

La configuración semanal y el importador mensual pertenecían al flujo anterior basado en turnos. No ejecutes `prepararHorarioSemanal()` ni `instalarImportadorHorarios()` para la operación actual. Las hojas de horario existentes se pueden quitar; `Revisiones` y `Auditoria` deben mantenerse.

Las correcciones aprobadas conservan la solicitud y el registro original en `Revisiones`/`Auditoria`; las anulaciones se excluyen de los reportes sin borrar la fila fuente. No se calcula pago de nómina.
