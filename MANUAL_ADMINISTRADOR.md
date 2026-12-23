# Manual para administradores

## Funciones y alcance

La cuenta de administrador puede consultar reportes de todas las sucursales, elegir el modo del reporte, administrar horarios de todas las sucursales y, desde un dispositivo con licencia de administración activa, dar de alta o editar empleados.

Todas estas secciones están en el panel unificado [Administración](./admin.html). La barra lateral mantiene a la vista las funciones y el sistema muestra un aviso cuando el usuario no tiene permiso. La edición de empleados requiere además una licencia de administración activa en el dispositivo.

## Alta y edición de empleados

Para editar empleados, usa un dispositivo con licencia de administración activa. Si la pantalla indica que solo tienes acceso de lectura, solicita al responsable técnico que habilite el dispositivo.

1. Inicia sesión en `admin.html`.
2. En **Alta o edición de empleado**, captura el ID de 3 a 12 letras o números. Usa el ID existente para editar un perfil.
3. Completa nombre, sucursal, puesto y estado (**Alta** o **Baja**).
4. Para un empleado nuevo, captura también entrada, salida y **Vigente desde**. La hora de entrada y salida deben ser distintas.
5. Captura el rostro con **Capturar rostro (3 tomas)**, siguiendo las instrucciones y con buena iluminación. También puedes cargar una foto: se usa para obtener el descriptor y el formulario indica que el archivo de imagen no se guarda.
6. Antes de guardar un descriptor facial, confirma que el empleado firmó el consentimiento expreso por escrito y marca la casilla correspondiente.
7. Pulsa **Guardar empleado** y verifica el mensaje de éxito.

Si aparece una advertencia de parecido facial con otra persona, verifica la identidad antes de continuar. Al cambiar un descriptor facial también debe existir consentimiento. Dar de baja a un empleado elimina su descriptor facial; si se reincorpora, será necesario capturarlo de nuevo.

La creación de cuentas de administrador o gerente no se realiza desde este formulario. Solicita al responsable técnico que cree o cambie cuentas y roles; no edites manualmente los campos de hash o salt de la pestaña `admin`.

## Vincular las cuentas para aprobar ajustes

Cada cuenta de administrador o gerente que deba resolver ajustes de asistencia necesita estar vinculada a su propio empleado activo y a un rostro registrado:

1. En Apps Script, el responsable autorizado ejecuta **una sola vez** `prepararVinculoCuentasAdmin()`.
2. En la pestaña `admin`, completa la columna `I` (`EMPLEADO_ID`) con el ID correspondiente de `BD!A` para cada cuenta.
3. Confirma que el empleado vinculado esté activo y tenga descriptor facial.

La vinculación permite confirmar ajustes con contraseña y reconocimiento facial. Al aprobar o rechazar un ajuste, el aprobador vuelve a escribir su contraseña y completa el reto de cámara. No puede resolver una solicitud propia ni una solicitud del empleado vinculado a su cuenta. Si no se completa esta configuración, el resto de la revisión puede seguir disponible, pero no se podrán resolver ajustes de asistencia.

No ejecutes `configuracionInicial()` en una hoja que ya esté en uso: es una función de instalación inicial.

## Administrar horarios

1. En el panel, selecciona **Horarios y turnos**. Elige el mes de las plantillas y pulsa **Actualizar horarios** para consultar los turnos activos.
2. Para una programación mensual nueva, sigue los cuatro pasos de carga: lunes-jueves, viernes, domingo equipo 1 y domingo equipo 2. Los nombres sugeridos son `HORARIO_LUNES A JUEVES - MES.xlsx`, `HORARIO_-VIERNES - MES.xlsx`, `HORARIO_DOMINGO-EQUIPO1_ MES.xlsx` y `HORARIO_DOMINGO-EQUIPO2_ MES.xlsx`. El sistema verifica que el nombre incluya el tipo y el mes seleccionados. Las pestañas internas de los libros pueden conservar sus nombres actuales; no requieren uno especial.
3. Al completar los cuatro pasos, pulsa **Importar las cuatro plantillas**. El año se toma del mes seleccionado en el panel.
4. Las barras de colores determinan las horas y puestos. Las fechas dominicales marcadas en cada archivo asignan los equipos; los nombres que incluyen `(SABADO)` se aplican al sábado anterior. Si un nombre del archivo no coincide con `BD`, agrega su equivalencia e ID a `AliasHorarios` y vuelve a importar.
5. **Descargar horarios activos CSV** exporta los registros activos. **Descargar plantilla CSV vacía** descarga los encabezados para importar datos estructurados: `PERIODO`, `FECHA`, `ID`, `SUCURSAL`, `ENTRADA`, `SALIDA_COMIDA`, `ENTRADA_COMIDA`, `SALIDA`, `TOLERANCIA_MIN`, `COMIDA_CUENTA`, `PUESTO`, `SEGMENTOS_JSON` y `ARCHIVO`. No llenes `FIRMA`; es interna. También puedes importar un Excel o Google Sheets con una pestaña llamada exactamente `Horarios Empleados`.

La importación valida fechas, IDs, sucursales, horas y duplicados antes de publicar una nueva versión en `Horarios Empleados`. Las versiones anteriores se conservan; los administradores pueden reemplazar los turnos incluidos y los gerentes solo los de su sucursal. Comparte las hojas y archivos de Google Drive con la cuenta que ejecuta Apps Script. La checada y el reporte priorizan el turno mensual de esta pestaña; si el mes no está activo, se conserva el horario de respaldo anterior.

## Configurar carpetas de Drive para evidencias de limpieza

Cada sucursal puede guardar sus fotografías en una carpeta de Drive distinta. Inicia sesión en `admin.html` con una cuenta de administrador y usa **Carpetas de Drive para evidencias de limpieza**:

1. En Google Drive, abre la carpeta de destino de la sucursal. Copia el ID que aparece en la dirección después de `/folders/`.
2. Comparte esa carpeta con la cuenta de Google que ejecuta el proyecto de Apps Script y dale permiso de editor.
3. Pega el ID en la sucursal correspondiente y pulsa **Guardar carpeta**. El sistema valida el acceso y muestra el nombre de la carpeta.
4. Repite el proceso para cada sucursal.

Las evidencias nuevas se guardan en la carpeta configurada, dentro de una subcarpeta con la fecha. Si no se ha configurado una carpeta o Apps Script no puede acceder a ella, el envío de fotos mostrará un error y no las guardará en otra sucursal. La configuración se conserva en la hoja `ConfigLimpieza`; no hace falta editar el código para cambiarla.

## Consultar evidencias de limpieza

En `evidencia-limpieza.html`, pulsa **Reportes PDF** e inicia sesión con tu cuenta de administrador:

1. Selecciona una sucursal o **TODAS**.
2. Captura las fechas **Del** y **Al**.
3. Pulsa **Buscar** para consultar el detalle o **Ver PDF e imprimir** para generar el reporte.
4. Revisa empleado, sucursal, fecha, hora, áreas, comentarios y los enlaces a las fotografías.
5. Usa **Abrir PDF** o **Descargar** después de generar el archivo.

El reporte PDF incluye las evidencias encontradas en el periodo y los enlaces a las fotos, sin modificar el registro original. Los datos quedan guardados en `EvidenciasLimpieza`, mientras que las fotografías se conservan en las carpetas de Drive configuradas. Conserva tanto el libro como las carpetas con acceso restringido.

## Reportes para todas las sucursales

1. En el panel unificado, selecciona **Asistencia** en la barra lateral.
2. Elige la sucursal o **TODAS**.
3. Elige semana, quincena o fechas personalizadas. Los periodos personalizados aceptan hasta 31 días.
4. En **Mostrar**, elige:
   - **Personal asignado a la sucursal:** empleados asignados a la sucursal seleccionada.
   - **Registros hechos en la sucursal:** empleados que registraron marcas en esa sucursal.
5. Pulsa **Generar PDF** y luego abre o descarga el archivo.

El informe incluye marcas, horas trabajadas, tiempo extra registrado y autorizado, retardos e incidencias. Las incidencias completas se conservan como anexo. El retardo se calcula con el horario vigente por empleado; una justificación pendiente no lo exime y una aprobada aparece como justificada.

## Resolver revisiones

En el panel unificado, selecciona **Revisiones** y pulsa **Actualizar pendientes**. Revisa los datos antes de resolver:

- Las justificaciones se aprueban o rechazan.
- El tiempo extra puede requerir indicar los minutos autorizados; el sistema limita el valor al máximo mostrado. Verifica la autorización interna antes de aprobar.
- El tiempo extra registrado se aprueba o rechaza.
- Los ajustes de asistencia requieren contraseña y verificación facial. La cuenta que solicitó el ajuste o el empleado al que corresponde no pueden resolverlo.
- Las incidencias y secuencias se pueden marcar como revisadas o rechazar.

En el panel unificado, **Seguimiento** es únicamente de lectura. Las revisiones concluidas se muestran ahí solo durante el día de atención; sus datos permanecen en `Revisiones` y `Auditoria`.

## Buscar detalles por fechas y sucursal

En el libro de Google Sheets, abre **Detalle incidencias**, elige fechas en **Desde** y **Hasta** y una sucursal, y marca **Buscar**. También puedes usar el menú **Asistencia > Buscar detalles de incidencias**. La tabla queda filtrada para consulta e impresión. La búsqueda actualiza los registros coincidentes sin duplicarlos y conserva los demás detalles.

## Hojas que deben conservarse

- `BD`: empleados y datos de reconocimiento.
- `Registros`: marcas recibidas; los registros históricos pueden estar en archivos `Registros AAAA`.
- `Horarios Empleados`: turnos mensuales activos usados por la checada.
- `HorariosMensuales`: puede quedar como archivo histórico tras la migración.
- `HorariosEmpleados`: horarios e historial de vigencias.
- `TurnosEmpleados`: turnos semanales e historial de vigencias.
- `Revisiones`: solicitudes, justificaciones y decisiones.
- `Auditoria`: historial de acciones administrativas.
- `Detalle incidencias`: archivo consultable de detalles del reporte.
- `EvidenciasLimpieza`: detalle de las evidencias, áreas, comentarios y enlaces a fotografías.
- `ConfigLimpieza`: carpetas de Drive asignadas a cada sucursal.

No elimines ni reemplaces estas hojas para corregir una incidencia. Usa los formularios y flujos de la aplicación para mantener el historial. Protege el acceso al libro, a las cuentas y a los descriptores faciales conforme al aviso de privacidad.

## Referencias operativas

Consulta el [README del proyecto](./README.md) para instrucciones de instalación, respaldos, publicación y configuración técnica.
