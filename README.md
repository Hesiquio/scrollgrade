# ScrollGrade

**ScrollGrade** es una aplicación web local de revisión y calificación ágil diseñada para docentes. Transforma entregas masivas en `.zip` (Moodle, Classroom, Teams o carpetas de PDFs) en un **feed vertical de scroll continuo** con calificación al pie de cada documento, persistencia en SQLite y exportación directa a Excel.

---

## Novedades en v2.8

- **Soporte Multi-Formato en Entregas ZIP (PDF, Imágenes, Office, Código y Binarios)**:
  - Además de `.pdf`, ahora procesa automáticamente **imágenes** (`.jpg`, `.png`, `.webp`, `.bmp`, `.gif` con autocorrección EXIF de celular), **documentos, presentaciones y hojas de cálculo** (`.docx`, `.doc`, `.odt`, `.rtf`, `.pptx`, `.ppt`, `.odp`, `.xlsx`, `.xls`, `.ods` vía LibreOffice headless por lote + extracción de autor interno), y **archivos de texto/código** (`.py`, `.sql`, `.java`, `.c`, `.cpp`, `.js`, `.html`, `.css`, `.txt`, `.pro`, etc.) para revisarlos directo en el **Feed** y en **Flow Deck**.
  - Muestra badge visual por formato (`📄 PDF`, `🖼️ JPG`, `📝 DOCX`, `📊 PPTX`, `📗 XLSX`, `💻 PY`) resaltando entregas que no sean PDF, conserva el enlace **`⬇️ Original`** para abrir el archivo nativo, y registra también archivos no renderizables (`.pbix`, `.mp4`, `.rar`, `.pkt`) con botón directo de descarga en lugar de marcarlos como *"Sin entrega"*.
- **Reporte de Unidades No Acreditadas / 2da Oportunidad (`🚨 Reprobados / 2da Oport.`)**:
  - Desde **`🏆 Concentrado`**, genera la lista exacta en el formato institucional (`MATRÍCULA | NOMBRE DEL/DE LA ESTUDIANTE | ASIGNATURA | UNIDAD(ES) NO ACREDITADA(S) [U1, U2, ...] | GRUPO | OBSERVACIÓN`).
  - Marca automáticamente **`NO TIENE DERECHO`** (por asistencia `< 80%` global o por unidad, configurable) y al hacer clic en **`📋 Copiar Celdas para Excel`** pega las columnas exactas **ya resaltadas en rojo** en Excel / Google Sheets / LibreOffice (además de opción de copiado para **WhatsApp**).
- **Pestaña Dedicada `📥 Importar Curso` (Libro Completo de Moodle `.ods` / `.xlsx` / `.csv`)**:
  - Ubicada justo al lado de **`🏆 Concentrado`** para subir de un solo golpe todas las unidades, tareas, foros y exámenes de un curso completo exportado desde Moodle.
  - Detecta automáticamente los bloques por tema usando las columnas `Total TEMA 1..N` / `Total Unidad 1..N` como separadores y **descarta totales y columnas de asistencia** para que no se arrastren asistencias ocultas ni se dupliquen con el módulo `📅 Asistencia`.
  - Vista previa interactiva por unidad para editar títulos, tipo (`📄 Tarea` / `📝 Examen`), puntajes máximos e incluir/excluir actividades, con **alta automática de alumnos faltantes**, conversión de `-` a `0`, preconfiguración opcional de puntos libres para asistencia (`100 - suma tareas`) y actualización idempotente sin duplicar tareas al re-importar.

## Novedades en v2.7

- **Exportador Directo CSV para SITSE (`🏛️ Exportar CSV SITSE`)**:
  - Genera el archivo `.csv` oficial compatible con el sistema **SITSE** (TecNM / ITSE) directo desde **`🏆 Concentrado`** — sin pasar por Moodle ni usar un convertidor externo (`CLAVE`, `MATERIA`, `GRUPO`, `Matricula,Nombre,Primera Oport,Unidad 1..N`, UTF-8, coma, enteros redondeados y saltos CRLF de Windows).
  - Prellena automáticamente `CLAVE`, `MATERIA`, `GRUPO` y total de unidades desde el curso actual, incluye **vista previa exacta en vivo** del CSV antes de descargar, opción de **Primera/Segunda Oportunidad (`SI`/`NO`)**, relleno automático con `0` de unidades faltantes y opción **`SD (<80%) = 0`**.
- **Exportador de Asistencia Global para SITSE (`📋 Asistencia SITSE`)**:
  - Desde **`🏆 Concentrado`**, exporta en **`.xlsx`** o **`.csv`** el formato del reporte de asistencia de Moodle compatible con SITSE (`Curso`, `Grupo`, `Nombre de usuario`, `Apellido(s)`, `Nombre`, `Grupos`, `Calificación`, `Porcentaje`), separando automáticamente apellidos compuestos en español y con casilla opcional para **incluir o quitar las columnas de sesiones individuales (`P`/`A`/`E`)**.
- **Reordenamiento de Listas de Grupo** en **`⚙️ Gestionar → 👥 Grupos y Alumnos`**:
  - Botón **`🔤 Reordenar alfabéticamente (1..N)`**, flechas `↑`/`↓` y posición numérica editable por alumno sin afectar calificaciones ni asistencias.
- **Concentrado Final de Materia (`🏆 Concentrado`) — Mejores, Peores, Asistencia Global y Copiado para WhatsApp**:
  - Nueva pestaña a nivel de materia completa que reúne **solo la calificación total de cada unidad** (`Unidad 1, Unidad 2, ...`), el **Porcentaje Global de Asistencia** (por alumno y del grupo, con botón **`📅 Copiar % Asistencia`** listo para capturar en SITSE), el **Promedio General** y el estatus (`✅ Aprobado` o `⚠️ N reprob.`).
  - Panel doble destacado con **🏆 Mejores Estudiantes** y **⚠️ Menor Desempeño / En Riesgo** (`Top 3`, `Top 5`, `Top 10` o `Todos en riesgo < 70`), además de tarjetas KPI del grupo y selección rápida de qué unidades incluir (excluyendo automáticamente unidades vacías).
  - **Botón `💬 Copiar` por estudiante** directamente en la lista y tarjetas para pegar sus resultados por unidad formateados con negritas e íconos en **WhatsApp** (marcando con `✓ Copiado` a quienes ya enviaste durante la sesión), más copiado grupal de **Mejores**, **Peores / En Riesgo**, **Lista Completa (WhatsApp)** y **Tabla (Excel/TSV)**.

## Novedades en v2.6

- **Exportador CSV Directo para Moodle (`📤 Exportar CSV Moodle`)**:
  - Genera archivos `.csv` en **UTF-8 separados por coma** listos para subir en *Moodle → Calificaciones → Importar → Archivo CSV*.
  - Arma automáticamente la columna `Email` (`<matricula>@escarcega.tecnm.mx`, dominio configurable) y `Matricula` para emparejar el 100% de los alumnos en Moodle.
  - Permite exportar **todas las tareas de la unidad** o **una tarea específica**, incluir columnas de **observaciones/comentarios** (retroalimentación) y **escalar opcionalmente a base 100** según cómo esté configurada la actividad en Moodle.

## Novedades en v2.5

- **🎮 Modo Inmersivo "Flow Deck"** (fusión de 3 mecánicas integradas directamente sobre la revisión del PDF):
  - **Mazo Físico 3D**: revisas un expediente a la vez con las capas físicas del resto apiladas detrás hasta vaciar la mesa (`0 expedientes`), filtrando automáticamente pendientes o todo el grupo.
  - **Sellos Táctiles sobre el PDF (*Papers, Please*)**: clic izquierdo estampa `✓` verde de acierto; clic derecho estampa `✕ -X` de error y **deduce automáticamente** del puntaje en vivo (`Ctrl+Z` deshace); al despachar cae un **sello gigante de goma** (`★ EXCELENTE`, `APROBADO`, `REVISAR`, `NO PRESENTÓ`) y guarda directo en SQLite.
  - **Portal Flow (Canvas + Audio Generativo)**: estelas ambientales en los márgenes que reaccionan a la velocidad del scroll, evolución de racha (*Calma Nocturna → Ritmo Neón → Zona Flow → 🔥 Hiperfoco Cósmico*), acordes pentatónicos ascendentes con Web Audio API (silenciable) y celebración con confeti + métricas de velocidad al vaciar el mazo.

## Novedades en v2.4

- **Calificación Rápida por Excepción (`⚡ Máxima a todos`)**:
  - Asigna en 1 clic la nota máxima (o cualquier puntaje base) solo a los estudiantes que sí entregaron — con opción de aplicar únicamente a pendientes o a todos los entregados, y opción de excluir a alumnos **Sin Derecho (`SD`)**.
- **Fecha/Hora Exacta de Subida, Orden de Entrega y Detección de Archivos Idénticos**:
  - Conserva la fecha y hora exacta al segundo de subida de Moodle desde el `.zip`, el autor interno del PDF y su huella `SHA-256`.
  - Muestra badge con posición cronológica (`🕒 #1/19 • 28-sep 23:32`) y permite ordenar el Feed por **Lista oficial**, **Primeros en subir**, **Últimos en subir** o **Archivos idénticos primero**.
  - Detecta automáticamente entregas con el mismo archivo PDF (`🔗 Idéntico`) indicando quién lo subió primero.
- **Pegar Asistencia Directo (`📋 Pegar Asistencia Ctrl+V`)** desde Excel o Google Sheets (`p, f, J, r`) conservando el importador `.xlsx`.
- **Fechas ISO Sugeridas Automáticamente** desde la primera y última sesión de asistencia (editables).

## Novedades en v2.3

- **Motor de Generación Oficial ISO (`⬇️ Generar Lista Oficial (ISO)`)**:
  - Genera hojas de cálculo **`.xlsx`** (y **`.pdf`** listo para imprimir vía LibreOffice) 100% fieles a la plantilla oficial ITSE (`ITSE-SGI-A-AC-PO-003-08 Rev. 1`).
  - **Cero desplazamientos**: conserva intactos encabezados ISO (filas 1–5), logos, pie de página, anchos/altos, fórmula `=SUM(L14:L53)`, formato condicional (`< 70` en rojo), notas ISO y bloque de firma en 1 sola página.
  - Combina dinámicamente encabezados de meses y días en `D12:K13` (hasta 8 sesiones), llena `·`/`/`/`R`/`J`, redondea `TOTAL` sin decimales (`ROUND_HALF_UP`) y guarda las fechas de cada unidad en SQLite.
  - Incluye opción para asignar `0` en la columna `TOTAL` a alumnos **Sin Derecho (`SD < 80%`)**.
- **Indicador `SD` (Sin Derecho)** visible en la barra lateral y encabezado del Feed al calificar tareas cuando el alumno tiene `< 80%` de asistencia en la unidad.

## Novedades en v2.2

- **Importador de Exámenes y Calificaciones de Moodle (`📥 + Examen Moodle`)**:
  - Lee directamente exportaciones del libro de calificaciones de Moodle en **`.ods` (OpenDocument)**, **`.xlsx`** o **`.csv`** sin dependencias extra.
  - Empareja a los estudiantes con máxima precisión usando **matrícula / prefijo de correo institucional** (ej. `250204031@escarcega.tecnm.mx`) y coincidencia difusa de nombres.
  - **Vista previa antes de guardar**: permite elegir columna (si el archivo trae varias), ajustar título/tipo (`📝 Examen` o `📄 Tarea`), escalar el puntaje con **Regla de 3** si cambia el valor en la unidad y convertir automáticamente los `-` (sin presentar) en `0 (NP)`.
  - Se integra automáticamente como columna en **`📊 Resumen Unidad`** y se suma al **`TOTAL UNIDAD`**.

## Novedades en v2.1

- **Módulo de Asistencia con Puntaje Automático (`📅 Asistencia`)**:
  - **Importación directa desde Excel (`.xlsx`)**: Detecta automáticamente el formato oficial ITSE (fechas/meses y símbolos `·` / `/`) así como listas genéricas.
  - **Pase de lista por excepción**: Al crear una sesión, todos los alumnos inician presentes (`·`); solo haces clic en las excepciones para ciclar entre `·` (Presente), `/` (Falta), `R` (Retardo = 0.5) y `J` (Justificada = 1).
  - **Captura relámpago**: Escribe los números de lista que faltaron (ej. `4, 6, 7`) y marca toda la sesión en un `Enter`.
  - **Cálculo flexible**: Configura el valor de la asistencia por unidad (ej. `0`, `10`, `15`, `20` pts) en modo **Proporcional (Regla de 3)** o **Umbral 80%**, con alerta visual `⚠️ <80%` y suma automática en **`📊 Resumen Unidad`**.

## Novedades en v2.0

- **Doble Barra de Calificación (Inicio y Pie)** y **Recálculo por Regla de 3** al modificar el puntaje máximo de una tarea ya calificada.
- **Mover Tareas entre Unidades** desde el editor conservando entregas y calificaciones.

- **Multi-Tarea con Puntaje Particular**: Crea múltiples tareas dentro de una unidad, cada una con su propio puntaje máximo (ej. 10, 20, 30, 40 o 100 pts). Los chips rápidos y validaciones se adaptan automáticamente al valor de la tarea.
- **Carga de ZIP desde el Navegador**: Sube o arrastra el `.zip` de entregas directamente al crear o editar una tarea (o crea tareas sin PDF para exámenes presenciales / exposiciones).
- **Multi-Unidad, Multi-Materia y Multi-Grupo**:
  - Los **Grupos** y sus listas de alumnos están desacoplados de las **Materias** mediante la tabla `cursos`.
  - Puedes asignar **otra materia al mismo grupo** (ej. `ISMA-3`) reutilizando automáticamente a todos sus estudiantes sin duplicarlos.
  - Importación de listas de alumnos desde **Excel (`.xlsx`)**, **texto pegado (Excel/CSV)** o captura individual.
- **Multi-Docente / Usuarios**: Registra otros docentes con espacio aislado de cursos y calificaciones, cambio rápido de sesión y contraseña opcional (hash PBKDF2-SHA256 + cookies de sesión).
- **Resumen Multi-Tarea y Suma de Unidad**: Tabla responsiva con columnas dinámicas por tarea, suma automática por alumno, copiado de la columna `TOTAL UNIDAD` para Excel y copiado de tabla completa en TSV.

---

## Requisitos del Sistema

- **Python 3.10+**
- **Poppler Utils** (`pdftoppm`):
  - Ubuntu / Debian: `sudo apt install poppler-utils`
  - Arch Linux: `sudo pacman -S poppler`
  - Fedora: `sudo dnf install poppler-utils`
- Dependencias de Python:
  ```bash
  pip install -r requirements.txt
  ```

---

## Estructura del Proyecto

```text
scrollgrade/
├── db.py               # Esquema SQLite v2, migración segura v1->v2 y hashing de contraseñas
├── ingest.py           # Motor de ingesta de listas Excel/texto y renderizado de ZIP/PDF
├── server.py           # Servidor HTTP multihilo y API REST completa
├── static/
│   └── index.html      # Interfaz SPA (Feed continuo, Resumen de Unidad y Panel de Gestión)
├── requirements.txt    # Dependencias de Python
└── README.md           # Documentación
```

---

## Uso Rápido

### 1. Iniciar el servidor local
```bash
python3 server.py
```
Abre tu navegador en `http://localhost:8085`.

### 2. Operación desde la interfaz web
- **Agregar otra tarea con puntaje propio**: Botón **`+ Tarea`** en la barra superior → asigna título, puntaje máximo y arrastra el `.zip` de entregas.
- **Agregar otra unidad temática**: Botón **`+ Unidad`** en la barra superior.
- **Agregar otra materia, otro grupo o asignar otra materia al mismo grupo**: Pestaña **`⚙️ Gestionar`** → *Materias*, *Grupos y Alumnos* y *Mis Cursos*.
- **Agregar o cambiar de docente**: Botón del docente en la esquina superior izquierda o pestaña **`⚙️ Gestionar → Docentes / Usuarios`**.

### 3. Uso opcional por línea de comandos (CLI)
```bash
python3 ingest.py --excel "lista.xlsx" --zip "entregas.zip" \
  --materia "Métodos Numéricos" --grupo "ISMA-3" \
  --unidad 1 --tarea "Problemario 1" --puntos 30
```

---

## Autor

Desarrollado por **Hesiquio Zárate Landa**.
