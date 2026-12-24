# Módulo beta · Registro del corte de Intervenciones MTC

Módulo **en prueba**, paralelo al Hub. No figura en el menú, no modifica ninguna página activa y no reemplaza todavía el proceso vigente (matrices Excel y consolidador). Se integrará al Hub cuando se haya probado.

- Página: `beta/registro-intervenciones.html` → <https://omei-mtc.github.io/HubHerramientas/beta/registro-intervenciones.html>
- Backend: `backend/IntervencionesMTC_backend.gs` (Apps Script del Sheet «Base de Intervenciones MTC»)
- Modo demo: `beta/demo/` (simulador de Sheets, datos de ejemplo y arranque)

## Qué hace

Un solo **universo** de intervenciones (pestaña Universo) es la fuente de datos. La columna **Tipo** (Proyecto, Servicio, Política / Normativa, Supervisión, Acción) define el alcance de cada módulo: Intervenciones MTC = Proyecto o Servicio vigentes; Hoja de Ruta = Hoja de Ruta SI; Cartera Priorizada = Cartera Priorizada SI.

El corte sigue los pasos de la directiva v2, pero dentro del Hub:

| Paso | Quién | En el módulo |
|---|---|---|
| 1. Solicitud | Dirección OMEI o administrador | Abre el corte (fecha de corte y plazo) |
| 2. Reporte | Punto focal de la unidad | Ve solo sus intervenciones con el corte anterior precargado; actualiza el estado situacional y los datos del corte; puede cambiar código/CUI (varios con ＋) o crédito suplementario con motivo; registra altas; solicita bajas y correcciones; envía. También puede descargar y cargar la matriz en Excel |
| 3. Revisión | Especialista OMEI | Valida, o **corrige y valida** con sustento (sin devolver a la unidad); devolver es la excepción. Aprueba altas (COD INTERNO sugerido), bajas y correcciones. Puede validar en lote |
| 4. Financiera | Administrador | Descarga la lista de CUI vigentes y carga el archivo de la consulta masiva MEF (pestaña `base`) con vista previa |
| 5–8. Publicación | Administrador o Dirección | Solo con el 100 % validado, sin solicitudes pendientes y con financiera: respalda Actual como «dd-mm», escribe Actual (criterio único del monto), CUI vigentes y KPIs |

Reglas que aplica el sistema (en la página y otra vez en el servidor): desplegables encadenados (Tipo → tipos de código y bloques; la fase, solo entre las de la modalidad de la intervención, Anexo 04; Crédito SI → monto del crédito; Hoja de Ruta SI → Cartera Priorizada, Relevancia sectorial e Incluida en), CUI de 7 dígitos, monto obligatorio sin CUI, aviso de nombres parecidos y de CUI compartidos. Los valores de las listas vienen de las pestañas `Cat_*`: para agregar una opción se agrega una fila, sin tocar el código.

**Modalidad de ejecución: dato fijo del universo.** Se pide al dar de alta la intervención y no se actualiza en cada reporte (la fase sí). Cambia con una solicitud de corrección aprobada o desde Editar universo. Cada reporte guarda una copia para el histórico. Si al cambiarla la fase del corte abierto ya no corresponde, el reporte vuelve a la unidad para que elija la nueva. Si el script trae columnas nuevas: pegar, «Nueva versión» y ejecutar `prepararBase()` enseguida.

**Mientras el módulo esté en prueba mandan los Sheets en uso:** la información fija es la de `IntervencionesMTC` y el último reporte, el de «Carpeta Departamental» › `Actual`. `actualizarDesdeVigentes()` (menú Intervenciones) los trae: ejecutarla después de cambiar el universo o de publicar un corte. No toca lo que las unidades escribieron en el corte abierto. Un dato fijo aprobado solo en el beta vuelve al valor de `IntervencionesMTC`.

Asignaciones: Carpeta Departamental por unidad reportante; Hoja de Ruta y Cartera Priorizada por intervención. Lo que no tiene especialista lo ven todos los especialistas. Cada cambio guarda el historial.

## Probar sin instalar nada (modo demo)

Mientras `BACKEND_URL` esté vacío en la página, esta funciona en **modo demo**: el mismo backend corre en el navegador sobre un simulador de Sheets, con ~30 intervenciones del universo (montos, fases y estados situacionales ficticios). Los datos quedan solo en ese navegador. Usuarios: `admin`, `direccion`, `esp.omei`, `esp.ogame` y `pf.<sigla>` (p. ej. `pf.pvn`); contraseña `demo`. «Reiniciar demo» vuelve al inicio.

## Instalar con datos reales (Google)

**Base piloto ya creada (02-dic-2026).** El Sheet «Base de Intervenciones MTC (piloto)», en la carpeta del Hub de la cuenta OGAME, ya tiene todas las pestañas con la carga inicial importada y normalizada con este mismo backend: Universo (942 · 897 vigentes), Último reporte (883, corte 12/11/2026), Financiera (510 CUI), Asignaciones de la Hoja de Ruta (138), catálogos, Actual, CUI vigentes y KPIs. El Actual calculado cuadra con la Carpeta Departamental: 883 intervenciones, S/ 414,893.9 MM (MEF 214,570.8 en 510 CUI + reportado 200,323.1). Las pestañas `Carga_*` guardan los datos de origen tal como vinieron (incluidas las columnas que aún no se usan, como Fotos y Comisión de Infraestructura).

Reglas aplicadas en la carga: Hoja de Ruta y Cartera Priorizada desde el Maestro_interv (fuente oficial); Tipo de Código coherente con el código (sin códigos válidos → PENDIENTE); Política / Normativa y Supervisión sin código, infraestructura, órgano ni crédito; departamentos en mayúsculas con tilde o NACIONAL; infraestructura y órgano ejecutor en mayúsculas; nombres en mayúsculas sin espacios dobles; fases con la escritura del Anexo 04; una sola fecha de corte; sin CUI y sin monto → 0; Financiamiento sin dato → NO.

Pasos que faltan (en la cuenta OGAME):

1. Abrir el Sheet → **Extensiones → Apps Script**, pegar `backend/IntervencionesMTC_backend.gs` completo, guardar y recargar el Sheet. **No** ejecutar «Importar carga inicial» (ya está hecha; si se ejecuta, se vuelve a calcular desde las pestañas `Carga_*`).
2. **Accesos**: el módulo ya no usa una pestaña Accesos propia (si la base piloto la tiene, se puede borrar). Lee los usuarios y permisos del Sheet **«Accesos del Hub OGAME»** (pestañas Usuarios y Permisos, comunes a todo el Hub). En el Apps Script: **Configuración del proyecto → Propiedades del script → `ACCESOS_ID`** = el ID de ese Sheet (la parte de la dirección entre `/d/` y `/edit`). En Usuarios se escribe la contraseña y Activo = SI; sin contraseña no se ingresa. Lo que cada usuario puede hacer en este módulo sale de la columna «Intervenciones MTC» de Permisos (Consulta, Registrar, Solicitar, Validar N1, Validar N2, Asignar, Gestionar corte, Cargar financiera, Editar universo, Administrar; cada función es independiente y «Administrar» incluye todas, sin contar como validador regular; solo «Ver como» y el reinicio de datos de prueba son exclusivos del administrador) y sobre qué intervenciones actúa, de «Alcance de edición» (Ninguno, Todas, Propia —unidad u órgano—, Asignadas, o siglas) y «Edita sin asignación». Un usuario que solo consulta (alcance «Ninguno») ve todo el corte en modo lectura. El alcance rige todas las funciones: se registra, solicita y valida solo dentro de él; en un alta, si el alcance abarca varias unidades, se elige la unidad. Quien tiene Registrar o Solicitar junto con otras funciones ve la pestaña «Reporte de intervenciones». Desde el 16-dic-2026; el script acepta también los nombres anteriores («Ve datos de», «Ve intervenciones sin asignación», «Ver», «Abrir corte», «Publicar»).
3. **Implementar → Nueva implementación → Aplicación web** (Ejecutar como: yo · Quién tiene acceso: cualquier usuario). Copiar la URL `/exec` en `BACKEND_URL` de `beta/registro-intervenciones.html`. Con `?demo` al final de la dirección la página sigue funcionando en modo demo.
4. Revisar `Cat_Unidades` (nombre completo de cada sigla) y asignar especialistas a la Carpeta Departamental en la pestaña Asignaciones de la página.

Para rehacer la base desde cero (otra carga): pegar las fuentes en `Carga_*` y ejecutar **Intervenciones → 2. Importar carga inicial**:
   - `Carga_Universo` ← pestaña **IntervencionesMTC** de la Hoja de Ruta.
   - `Carga_Actual` ← pestaña **Actual** de la Carpeta Departamental (desde la fila de encabezados).
   - `Carga_Maestro` ← pestaña **Maestro_interv** de la Hoja de Ruta.
   - `Carga_Financiera` ← tabla **Financiera** del consolidador.
   - `Carga_Credito` ← **LISTADO CREDITO SUPLEMENTARIO** (COD INTERNO, CUI, Monto asignado).

**Seguridad.** No publicar el Sheet completo en la web ni compartirlo como editor fuera del equipo: la pestaña Accesos tiene las contraseñas, que se verifican solo en el Apps Script. Si se quiere comparar el resultado con el panel del Hub, publicar **solo la pestaña Actual** (Archivo → Compartir → Publicar en la web → elegir «Actual»).

## Pruebas

El backend se probó de punta a punta sobre el simulador (login, reglas, reportes, devolución, corrección con sustento, altas con COD sugerido, bajas, correcciones, asignaciones, financiera, publicación y precarga del corte siguiente) y la página con Playwright en los tres perfiles.
