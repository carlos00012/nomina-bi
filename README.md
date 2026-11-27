# Nómina BI

Sistema web de inteligencia de negocio para la nómina estudiantil de **nomina_octavo**.
Combina un panel analítico, gestión operativa y sincronización automática entre **MySQL** y un
**Excel espejo**, de modo que cada cambio queda disponible en la base de datos y en el libro.

![Panel de control](docs/img/dashboard.jpg)

## Características

- **Panel de control** con KPIs, cobertura territorial, distribución por edad y territorio, y
  gráficos interactivos (Chart.js local, sin CDN).
- **Gestión de estudiantes**: alta, edición, ficha detallada, búsqueda, filtros por provincia,
  cantón y estado, paginación y validación de cédula ecuatoriana (dígito verificador).
- **Catálogo de ubicaciones**: provincias y cantones con conteo de estudiantes y protección
  contra borrados que dejarían registros huérfanos.
- **Reportes** territoriales, etarios y de estado, con resumen ejecutivo e impresión optimizada.
- **Sincronización MySQL ↔ Excel**:
  - Cada alta, edición o borrado reescribe el libro completo (`data/nomina_octavo.xlsx`).
  - Importación de un Excel editado con *upsert* por ID o cédula, creación automática de
    provincias/cantones faltantes y copia de seguridad previa.
- **Bitácora y auditoría** de cada operación (tablas `bitacora` y `sincronizacion`).
- **Conexión ODBC** para consultar MySQL en vivo desde Excel, con DSN detectado y snippet de
  Power Query listo para copiar.
- **Tema claro/oscuro**, diseño responsive y exportaciones CSV/Excel.

## Stack

| Capa | Tecnología |
| --- | --- |
| Backend | Python 3.13 · Flask 3.1 · Waitress |
| Base de datos | MySQL 8 (`nomina_octavo`) vía PyMySQL |
| Excel | openpyxl (exportación/importación) |
| Frontend | Jinja2 + CSS propio + JavaScript vanilla + Chart.js 4 |
| Integración | ODBC (MySQL Connector/ODBC) + Power Query |

## Estructura

```text
nomina-bi/
├─ app.py               # rutas Flask, validaciones, consultas y exportaciones
├─ config.py            # configuración desde .env
├─ db.py                # conexión MySQL, helpers y bitácora
├─ excel_sync.py        # exportación/importación del Excel espejo
├─ integrations.py      # detección de ODBC y snippet de Power Query
├─ schema.sql           # modelo base + tablas de apoyo (idempotente)
├─ run.py               # servidor de producción local (waitress)
├─ ejecutar.bat         # arranque en Windows (crea venv e instala dependencias)
├─ scripts/
│  └─ crear_dsn.ps1     # crea el DSN ODBC de MySQL
├─ data/                # Excel espejo, copias y temporales (no versionado)
├─ static/
│  ├─ css/app.css       # sistema de diseño y temas
│  ├─ js/               # app.js, dashboard.js, estudiantes.js, …
│  └─ vendor/           # chart.umd.min.js
├─ templates/           # base, dashboard, estudiantes, ubicaciones, …
└─ tests/               # pruebas de humo (unittest)
```

## Puesta en marcha

### 1. Requisitos

- Python 3.11 o superior.
- MySQL 8 en ejecución.
- Opcional: MySQL Connector/ODBC para consultar la base desde Excel.

### 2. Base de datos

```bash
mysql -u root -p < schema.sql
```

El script crea la base `nomina_octavo` si no existe, respeta las tablas actuales y agrega
`bitacora` y `sincronizacion`. Si ya tienes los datos originales, puedes importarlos con
`nomina_octavo.sql` antes de ejecutar el esquema.

### 3. Configuración

Copia `.env.example` a `.env` y ajusta los valores:

```ini
DB_HOST=127.0.0.1
DB_PORT=3306
DB_USER=root
DB_PASSWORD=tu_clave
DB_NAME=nomina_octavo
SECRET_KEY=una-clave-larga
HOST=127.0.0.1
PORT=5000
```

> `.env` está en `.gitignore`: nunca se sube al repositorio.

### 4. Dependencias y arranque

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python run.py
```

En Windows también puedes hacer doble clic en `ejecutar.bat`.

Abre <http://127.0.0.1:5000>.

Para desarrollo con recarga automática:

```bash
flask --app app run --debug
```

## Sincronización con Excel

El libro `data/nomina_octavo.xlsx` conserva el diseño nativo del archivo de clase:

| Hoja | Contenido |
| --- | --- |
| `Dashboard` | Portada, KPIs, tablas resumen y gráficos (barras y pastel) |
| `estudiante` | Datos personales y ubicación (columnas `id_est`, `apellido_est`, …) |
| `canton` | Catálogo de cantones con conteo de estudiantes |
| `provincia` | Catálogo de provincias con conteo de cantones y estudiantes |
| `Bitácora` | Últimas operaciones registradas por el sistema |

**Flujo de escritura:** la web valida → guarda en MySQL → registra bitácora → regenera el libro.
**Flujo de lectura:** subes un `.xlsx` → se detecta la hoja `estudiante` (o encabezados
amigables) → se valida cada fila → *upsert* por `id_est` o `cedula_est` → se reexporta el libro.
Antes de importar se guarda una copia en `data/backups/`.

Reglas de importación:

- Las cédulas deben tener 10 dígitos y dígito verificador válido.
- Las fechas aceptan celdas de Excel, `YYYY-MM-DD` o `DD/MM/YYYY`.
- Si el cantón no existe se crea junto con su provincia.
- Las filas con errores se omiten y se informan; el resto se aplica.

## Consultar MySQL desde Excel (ODBC)

1. Ejecuta como administrador (DSN de sistema):

   ```powershell
   powershell -ExecutionPolicy Bypass -File scripts\crear_dsn.ps1 -Sistema
   ```

2. En Excel: **Datos › Obtener datos › Desde otras fuentes › Desde ODBC**.
3. Selecciona el DSN `conexion_nomina_octavo`, la base `nomina_octavo` y la tabla `estudiante`.
4. Para refrescar: **Datos › Actualizar todo**.

La página **Sincronización** muestra el estado del DSN y un snippet de Power Query equivalente
para pegarlo en **Editor avanzado**.

## API

| Método | Ruta | Descripción |
| --- | --- | --- |
| `GET` | `/` | Panel de control |
| `GET` | `/estudiantes` | Listado con filtros y paginación |
| `GET` | `/ubicaciones` | Catálogo de provincias y cantones |
| `GET` | `/sincronizacion` | Estado, historial y bitácora |
| `GET` | `/reportes` | Reportes analíticos |
| `GET` | `/api/health` | Estado de MySQL y del Excel |
| `GET` | `/api/estudiantes/<id>` | Ficha de un estudiante |
| `POST` | `/api/estudiantes` | Crear estudiante |
| `POST`/`PUT` | `/api/estudiantes/<id>` | Actualizar estudiante |
| `DELETE` | `/api/estudiantes/<id>` | Eliminar estudiante |
| `POST` | `/api/provincias` | Crear provincia |
| `POST`/`PUT` | `/api/provincias/<id>` | Actualizar provincia |
| `DELETE` | `/api/provincias/<id>` | Eliminar provincia (si no tiene cantones) |
| `GET` | `/api/cantones` | Listar cantones (JSON) |
| `POST` | `/api/cantones` | Crear cantón |
| `POST`/`PUT` | `/api/cantones/<id>` | Actualizar cantón |
| `DELETE` | `/api/cantones/<id>` | Eliminar cantón (si no tiene estudiantes) |
| `POST` | `/api/sincronizar/exportar` | Regenerar el Excel desde MySQL |
| `POST` | `/api/sincronizar/importar` | Importar un Excel (`multipart/form-data`, campo `archivo`) |
| `GET` | `/descargar/excel` | Descargar el Excel espejo |
| `GET` | `/descargar/csv/<tipo>` | CSV de `estudiantes` o `cantones` |

Las respuestas de escritura incluyen `excel.ok`, `excel.archivo` y `excel.fecha` para confirmar
la sincronización.

## Pruebas

```bash
python -m unittest discover -s tests -v
```

Las pruebas cubren páginas, salud, descargas, ciclo CRUD de estudiantes, validación de cédula y
generación del Excel. Si MySQL no responde, se omiten automáticamente.

## Capturas

| Estudiantes | Reportes |
| --- | --- |
| ![Estudiantes](docs/img/estudiantes.jpg) | ![Reportes](docs/img/reportes.jpg) |

| Sincronización |
| --- |
| ![Sincronización](docs/img/sincronizacion.jpg) |

## Solución de problemas

- **«No se pudo conectar a MySQL»**: revisa el servicio `MySQL80`, credenciales del `.env` y el
  puerto 3306.
- **El Excel no se actualiza**: la ruta debe ser escribible; revisa `data/` y los permisos.
- **Error al importar**: verifica que la hoja se llame `estudiante` (o que la primera fila tenga
  encabezados reconocibles) y que las cédulas sean válidas.
- **DSN no detectado**: instala *MySQL Connector/ODBC* y vuelve a ejecutar `crear_dsn.ps1`.

## Licencia

Proyecto académico de inteligencia de negocio. Uso educativo.
