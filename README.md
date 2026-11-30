# ScrollGrade

**ScrollGrade** es una herramienta local de revisión y calificación de tareas diseñada para docentes. Transforma las entregas comprimidas en `.zip` (como las generadas por Moodle, Classroom o Teams) en un **feed vertical de scroll continuo**, eliminando la fatiga de tener que abrir, visualizar y cerrar decenas de archivos PDF de forma manual.

---

## Características Principales

- **Feed de Revisión Continua**: Renderizado de alta resolución de todas las páginas de los PDFs en un solo flujo vertical.
- **Evaluación al Pie del Documento**: La caja de calificación y el campo de observaciones aparecen exactamente al terminar de leer el documento de cada alumno.
- **Atajos y Chips Rápidos**: Asignación de notas en un solo clic (100, 95, 90, 85, 80, 70, NP) o mediante teclado con avance automático.
- **Mapeo Inteligente de Nombres**: Cruza automáticamente los nombres de las carpetas de Moodle con la lista oficial de estudiantes usando concordancia difusa de tokens.
- **Persistencia en SQLite**: Almacenamiento local de docentes, materias, grupos, unidades, tareas y calificaciones.
- **Suma de Unidad y Copiado Directo**: Vista de resumen con la suma acumulada de calificaciones y botón para copiar la columna lista para pegar en Excel (formato ISO / listas institucionales).

---

## Requisitos del Sistema

- **Python 3.10+**
- **Poppler Utils** (herramienta del sistema `pdftoppm`):
  - Ubuntu/Debian: `sudo apt install poppler-utils`
  - Arch Linux: `sudo pacman -S poppler`
  - Fedora: `sudo dnf install poppler-utils`
- Paquetes de Python:
  ```bash
  pip install -r requirements.txt
  ```

---

## Estructura del Proyecto

```text
scrollgrade/
├── db.py               # Esquema y conexión a SQLite (calificaciones.db)
├── ingest.py           # Ingesta de ZIPs, extracción y renderizado de páginas
├── server.py           # Servidor HTTP local y API REST
├── static/
│   └── index.html      # Interfaz de usuario (Single Page App)
├── requirements.txt    # Dependencias de Python
└── README.md           # Documentación
```

---

## Guía de Uso

### 1. Ingesta de Alumnos y Tareas
Ejecuta el script de ingesta apuntando a tu lista de Excel y al archivo ZIP con las entregas:

```bash
python ingest.py --zip "/ruta/a/entregas.zip" --excel "/ruta/a/lista.xlsx" --materia "Métodos Numéricos" --grupo "ISMA-3" --unidad 1 --tarea "Problemario 1"
```

### 2. Iniciar el Servidor de Calificación
Levanta el servidor local:

```bash
python server.py
```

Abre tu navegador en:
`http://localhost:8085`

### 3. Copiado a Excel
Al terminar de revisar:
1. Pasa a la pestaña **Resumen y Suma de Unidad**.
2. Presiona el botón **Copiar Columna para Excel**.
3. Pega directamente en tu formato de calificaciones.

---

## Autor

Desarrollado por **Hesiquio Zárate Landa**.
