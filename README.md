# Hub de Herramientas · OGAME

Portal web de la Oficina General de Articulación, Monitoreo y Evaluación de Impacto (OGAME) del MTC. Reúne en un solo lugar las herramientas de seguimiento de las intervenciones del sector.

Se publica con GitHub Pages en: <https://omei-mtc.github.io/HubHerramientas/>

## Cómo funciona

Las páginas son archivos HTML que no guardan datos: los leen de hojas de cálculo de Google publicadas en la web. Cuando una página necesita guardar información (por ejemplo, un registro de avance), la envía a un Apps Script, que la escribe en la hoja correspondiente. Los datos y los scripts viven en la cuenta de Google de OGAME; este repositorio solo guarda las páginas y una copia de referencia de los scripts.

## Estructura

```
├── index.html                 Portada del Hub (menú de herramientas, indicadores y publicaciones)
├── hoja-de-ruta.html          Panel de seguimiento de hitos de la Hoja de Ruta
├── intervenciones-mtc.html    Panel integral de intervenciones del MTC
├── departamentales.html       Carpetas departamentales (Ayuda Memoria y listados)
├── puentes.html               Puentes MTC (inventario nacional y estado situacional de los puentes malos o críticos)
├── emergencias.html           Emergencias viales por lluvias (Red Vial Nacional; aún no enlazada en la portada)
├── assets/
│   ├── img/                   Logo y foto de portada
│   └── iconos/                Íconos de los indicadores de la portada
├── beta/                      Módulos en prueba, paralelos al Hub (ver beta/README.md)
├── backend/                   Copia de referencia de los Apps Script
└── archivo/                   Páginas retiradas e imágenes sin uso (no borrar sin revisar)
```

Las páginas activas están en la raíz a propósito: su dirección web es la que usan las oficinas y la hoja de configuración del Hub. **No moverlas ni renombrarlas**, porque se romperían esos enlaces.

## De dónde lee cada página

| Página | Fuente de datos | Escribe en |
| --- | --- | --- |
| `index.html` | Google Sheet "Configuración_Hub_OMEI", en la cuenta de reportería del Hub (pestañas Herramientas, KPIS y Publicaciones) | — |
| `hoja-de-ruta.html` | Google Sheet "Hoja de Ruta - Intervenciones + Normativa" | Apps Script de la Hoja de Ruta |
| `intervenciones-mtc.html` | Google Sheet "Carpeta_Departamental" (pestaña Actual) y la Hoja de Ruta | — |
| `departamentales.html` | Google Sheets "Carpeta_Departamental" y "Datos_departamentales" | — |
| `puentes.html` | Google Sheet "Puentes – Consolidado" (pestañas Inventario y Control) | Apps Script de Puentes (estado situacional, fase beta) |
| `emergencias.html` | Aplicación web del Apps Script del Sheet "Emergencias viales – Consolidado" (Drive OGAME › Bases OMEI › Modulo Emergencias), que copia a diario a las 16:30 la hoja de la Oficina de Defensa Nacional | — (solo lectura) |
| `beta/registro-intervenciones.html` | Apps Script del Sheet "Base de Intervenciones MTC" (en prueba; sin URL configurada funciona en modo demo) | Apps Script de Intervenciones MTC (registro del corte) |
| `beta/hoja-de-ruta.html` | Apps Script del Sheet "Base de la Hoja de Ruta (piloto)" (en prueba) | Apps Script de la base de la Hoja de Ruta (registro, validación, solicitudes, cortes y asignaciones) |

Las direcciones de cada hoja están al inicio del código de cada página, en un bloque de configuración.

## Apps Script (carpeta `backend/`)

Los archivos de esta carpeta son **copias de referencia**. El código que realmente se ejecuta está en los proyectos de Apps Script de la cuenta de OGAME. Cuando se modifique un script, conviene actualizar también su copia aquí.

- `HojaDeRuta_backend.gs`: recibe los registros y validaciones de la Hoja de Ruta. Al publicar cada corte calcula «Veces reprogramado» de cada hito (desde el Histórico de Hitos) y anota en la pestaña «Correos de alertas» los correos que preparan los especialistas (el Hub no los envía).
  - Antes de cada acción que escribe, **quita los filtros** de las pestañas Prev, Estado Actual, Histórico y Cortes (no los restaura): las filas ocultas por un filtro no se escriben y no dan error. Para filtrar sin afectar a nadie, usar **Datos → Vistas de filtro**. Al publicar un corte comprueba lo grabado; si algo no quedó, no lo marca como publicado.
  - Al publicar cada corte (mensual o quincenal) actualiza la sección **"Hoja de Ruta Estratégica"** de la pestaña KPIS de "Configuración_Hub_OMEI" (Corte y Valor; no toca Periodicidad, Unidad, Icono ni Celda). Para actualizarla sin publicar: ejecutar `actualizarIndicadoresPortada` desde el editor.
  - Después de cambiarlo hay que publicar una nueva versión: **Implementar → Gestionar implementaciones → lápiz → Nueva versión**. No usar "Nueva implementación", porque cambia la dirección y la página deja de conectarse.
- `IntervencionesMTC_backend.gs` (en prueba): está dentro del Sheet "Base de Intervenciones MTC". Recibe el registro del corte de Intervenciones MTC desde `beta/registro-intervenciones.html` (reportes de las unidades, validación OMEI, altas y bajas, financiera y publicación de la pestaña Actual). Verifica las contraseñas en el servidor: la pestaña Accesos no se publica. Instalación en `beta/README.md`.
- `HojaDeRutaBase_backend.gs` (en prueba): está dentro del Sheet "Base de la Hoja de Ruta (piloto)". Atiende a `beta/hoja-de-ruta.html`; del Sheet que usa la página publicada solo toca la pestaña IntervencionesMTC (el universo vigente): busca ahí si una intervención ya existe, agrega una línea al aprobar una intervención nueva, de cualquier tipo, y corrige la fila existente al aprobar un cambio de información fija (área de influencia, código, modalidad, discursos). Cuando entre en funcionamiento el beta de Intervenciones, ese universo pasará a ser el suyo. Instalación al inicio del archivo.
- `Puentes_Consolidado.gs`: está dentro del Sheet "Puentes – Consolidado". Tiene dos funciones:
  - **Cargar el inventario unificado** (versión 2, dic-2026): lee el Excel más reciente de la subcarpeta "Inventario unificado" de la carpeta de Drive "Puentes – Fuentes" (un solo archivo con PVN, DGPPT y PVD) desde el menú **Puentes → Actualizar inventario desde Drive**. Normaliza departamentos, condición, tipo, situación y longitud, marca observaciones por puente (sin departamento, sin tipo, sin longitud, posible duplicado) y escribe la pestaña "Inventario". Al recargar, conserva el estado situacional de los puentes que siguen, agrega los nuevos sin estado y copia los que salen a la pestaña "Eliminados en la última carga". Si coincide menos de la mitad de los puentes, no modifica nada. La primera carga empieza sin estados situacionales.
  - **Recibir el estado situacional desde el Hub** (fase beta, registro abierto): está implementado como aplicación web. Después de cambiar el código hay que publicar una nueva versión, igual que el de la Hoja de Ruta.

## Indicadores de la portada

La columna I «Actualización» de la pestaña KPIS indica en cada indicador si es **Manual** o **Automática**. La portada lee solo las columnas A a H por posición: la columna I es informativa y nuevas columnas solo se pueden agregar al final. Si un script crea un indicador nuevo, su fila queda con «Actualización» vacía: completarla a mano.

La mayoría de las secciones se digitan a mano. Estas las escribe su Apps Script, así que no conviene editarlas:

| Sección de KPIS | La escribe | Cuándo |
| --- | --- | --- |
| Hoja de Ruta Estratégica | `HojaDeRuta_backend.gs` | Al publicar cada corte (Corte = último corte publicado, mensual o quincenal) |
| Puentes MTC | `Puentes_Consolidado.gs` | Al cargar el inventario y al publicar cada corte |
| Emergencias Viales por Lluvias | `Emergencias_backend.gs` | En cada carga diaria |

## Íconos de la portada

La pestaña KPIS de la hoja de configuración indica el ícono de cada indicador solo con el nombre del archivo (por ejemplo, `hito.png`). La portada lo busca dentro de `assets/iconos/`. Para usar un ícono nuevo, basta con subirlo a esa carpeta y escribir su nombre en la hoja.

## Cómo publicar un cambio

1. Subir el archivo modificado con **Add file → Upload files**, con el mismo nombre y en la misma carpeta.
2. Revisar en **Actions** que la tarea "pages build and deployment" termine con un check verde.
3. Abrir la página con Ctrl+F5 para no ver la versión guardada en caché.

Para mover o reorganizar archivos, usar el editor web de GitHub: presionar la tecla punto (`.`) en la página del repositorio.
