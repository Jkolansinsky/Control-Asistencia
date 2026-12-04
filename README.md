# Control de Asistencia v11

## Apps Script

1. Copia `Code.gs`, `Reporte.gs` y `Archivo.gs` al proyecto Apps Script.
2. Ejecuta `configuracionInicial()` una vez. Además de preparar las hojas existentes, crea `Turnos`, `Revisiones` y `Auditoria`.
3. Ejecuta `instalarArchivoMensual()` y `instalarRespaldoDiario()` una vez desde el editor y autoriza los permisos solicitados.
4. Ejecuta `respaldoDiario()` manualmente una vez y verifica la carpeta de Drive y la hoja `Monitoreo`.
5. Publica una nueva versión de la aplicación web cada vez que cambies el código.

El respaldo diario se guarda en la carpeta `Respaldos_Control_Asistencia` junto al archivo principal. Se crea una copia diaria del archivo principal y una copia mensual de cada archivo histórico; las copias con más de 365 días se envían a la papelera.

## Aplicación web

1. En `core.js`, configura `CFG.API` con la URL `/exec` de la implementación.
2. Publica todo el contenido de esta carpeta en GitHub Pages, incluidas `face-api.js` y `models/`.
3. Activa cada dispositivo con internet y espera a que se descarguen los recursos antes de probar sin conexión.
4. Desde `admin.html`, configura el horario semanal de cada empleado. La tolerancia se expresa en minutos; las horas de comida son opcionales, pero se requieren las dos para calcular tiempo trabajado.
5. Desde `reporte.html`, administradores y gerentes pueden revisar marcas offline, incidencias, autorizaciones de tiempo extra y solicitudes de corrección. Gerentes quedan limitados a su sucursal.

Las correcciones aprobadas conservan la solicitud y el registro original en `Revisiones`/`Auditoria`; las anulaciones se excluyen de los reportes sin borrar la fila fuente. Si se corrige una salida, se calcula un nuevo candidato de tiempo extra cuando corresponde; la autorización asociada a la marca sustituida deja de contarse. Las horas extra se calculan desde la salida programada y solo aparecen como autorizadas después de aprobación. No se calcula pago de nómina.

Las advertencias de jornada son referencias para revisión de RH, no una validación legal. Por ejemplo, un horario de 06:00 a 15:00 con 30 minutos de comida representa 8.5 horas efectivas y genera una advertencia; confirma los horarios, descansos y si la comida cuenta como jornada con RH antes de usarlos.
