# Generador de anejo fotográfico en Word

Guía de uso del script [`scripts/generar_anejo_fotografico.py`](../scripts/generar_anejo_fotografico.py) para generar anejos fotográficos en formato Word (`.docx`) a partir de un índice en Excel (`.xlsx`).

## 1. Requisitos e instalación

1. Crear y activar el entorno virtual (si aún no existe):
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```
2. Instalar las dependencias del proyecto:
   ```powershell
   pip install -r requirements.txt
   ```

Dependencias principales: `python-docx`, `Pillow` y `openpyxl`.

---

## 2. Tipografía y plantilla por defecto

- **Fuente:** `Arial` (configurable con `--fuente`).
- **Tamaño:** `11 pt` para texto normal, pies de foto y contenido de tablas (configurable con `--tamano`). Los títulos y encabezados de bloque se muestran en negrita ligeramente mayores para facilitar la lectura.
- **Color:** negro (`#000000`) en todo el documento.
- **Imágenes:** se corrige automáticamente la orientación EXIF y se redimensionan manteniendo la proporción original sin deformarlas.
- **Plantilla opcional:** mediante `--plantilla plantillas/tu_plantilla.docx` el script conserva los encabezados, pies de página y márgenes de la plantilla base, ajustando automáticamente el ancho útil de tablas y fotografías.

Si alguna imagen indicada en el Excel no existe o no puede leerse, el script muestra un `[AVISO]` claro en consola y continúa generando el resto del documento sin detenerse.

---

## 3. Modos de generación

### Modo `simple` (agrupado por bloques, sin PK por foto)

Pensado para anejos generales organizados por fases de obra (por ejemplo: *Estado previo*, *Ejecución* y *Estado final*).

- Incluye al inicio una **tabla resumen** con *Fase del registro*, *Rango de fotografías* y *Contenido*.
- Agrupa las imágenes respetando el orden de aparición de la columna `bloque`.
- Inserta cada foto centrada. **Si dos fotos consecutivas del mismo bloque son verticales**, las coloca una al lado de la otra en una tabla sin bordes.
- Añade debajo el pie correlativo: `Fotografía 01. <descripcion>`.

#### Columnas del Excel (`indice_simple.xlsx`)

El script normaliza encabezados (ignora mayúsculas, tildes y espacios). Columnas soportadas:

| Columna | Obligatoria | Descripción | Alias aceptados |
| --- | :---: | --- | --- |
| `bloque` | Sí | Fase o grupo al que pertenece la fotografía (ej. `BLOQUE I: ESTADO PREVIO`). | `fase`, `seccion` |
| `imagen` | Sí | Nombre de archivo o ruta de la imagen. | `archivo`, `foto`, `nombre_archivo`, `fichero`, `ruta_imagen` |
| `descripcion` | Sí | Texto descriptivo para el pie de foto. | `pie_de_foto`, `pie_foto`, `titulo`, `detalle` |
| `contenido_bloque` | No | Resumen manual para la tabla inicial. Si se omite, se genera automáticamente concatenando las descripciones del bloque. | `resumen_bloque`, `contenido` |

#### Ejemplo de ejecución

```powershell
.\.venv\Scripts\python.exe scripts/generar_anejo_fotografico.py `
  --modo simple `
  --excel datos_ejemplo/anejo_fotos/indice_simple.xlsx `
  --carpeta-fotos datos_ejemplo/anejo_fotos `
  --salida salidas/anejo_ejemplo_simple.docx
```

---

### Modo `ficha` (reportes detallados con PK, agrupado por bloques y meses)

Pensado para seguimiento técnico detallado de obra con reportes numerados por PK, fecha y maquinaria.

- Agrupa por la columna `bloque` y opcionalmente por `subbloque` (por ejemplo, `MES DE ABRIL 2026`).
- Cada fila/imagen del Excel genera su propia **tabla independiente con una única fotografía** centrada a todo el ancho disponible de la celda (manteniendo la proporción y la orientación EXIF).
- Numeración correlativa automática en la cabecera, aunque varias fotos compartan el mismo bloque, subbloque o texto:
  `REPORTE FOTOGRÁFICO N.º 01 | <titulo_cabecera>`, `N.º 02`, `N.º 03`...
- Si una celda de la columna `archivo` (o `imagenes`) contiene varios nombres separados por punto y coma (`;`), se separan automáticamente para crear una tabla individual por cada fotografía **conservando sus datos técnicos**.
- Debajo coloca una tabla con los campos técnicos:
  - `FECHA Y UBICACIÓN`
  - `ELEMENTO INTERVENIDO`
  - `MEDIOS / MAQUINARIA`
  - `DESCRIPCIÓN TÉCNICA`
  - `SEGURIDAD Y CONTROL`
  Cualquier fila cuyo valor venga vacío en el Excel se omite automáticamente.

#### Columnas del Excel (`indice_ficha.xlsx`)

| Columna | Obligatoria | Descripción | Alias aceptados |
| --- | :---: | --- | --- |
| `bloque` | Sí | Bloque principal (ej. `BLOQUE I: MOVIMIENTO DE TIERRAS`). | `fase`, `seccion` |
| `subbloque` | No | Subgrupo opcional, como el mes (ej. `MES DE ABRIL 2026`). | `mes`, `periodo`, `sub_bloque` |
| `numero_ficha` | No | Columna informativa opcional (la numeración final de los reportes es siempre correlativa: `01`, `02`, `03`...). | `n_ficha`, `num_ficha`, `ficha`, `id_ficha` |
| `titulo_cabecera` | No | Título mostrado junto al número en la cabecera del reporte. | `titulo`, `cabecera`, `asunto`, `actividad` |
| `archivo` | Sí | Nombre(s) de archivo. Si se separan varios con `;`, se genera una tabla independiente por cada foto conservando los datos de la fila. | `archivos`, `imagenes`, `imagen`, `fotos`, `foto`, `nombre_archivo`, `fichero`, `ruta_imagen` |
| `fecha_ubicacion` | No | Fecha, PK y ubicación. Si no existe, se compone desde `fecha`, `pk` y `ubicacion`. | `fecha_y_ubicacion` |
| `elemento_intervenido` | No | Elemento o unidad de obra registrada. | `elemento`, `unidad_obra` |
| `medios_maquinaria` | No | Equipos, maquinaria o medios empleados. | `medios`, `maquinaria`, `equipos` |
| `descripcion_tecnica` | No | Descripción técnica de los trabajos observados. | `descripcion`, `detalle`, `observaciones` |
| `seguridad_y_control` | No | Notas de seguridad, señalización y control de calidad. | `seguridad_control`, `seguridad`, `control_calidad` |

#### Ejemplo de ejecución

```powershell
.\.venv\Scripts\python.exe scripts/generar_anejo_fotografico.py `
  --modo ficha `
  --excel datos_ejemplo/anejo_fotos/indice_ficha.xlsx `
  --carpeta-fotos datos_ejemplo/anejo_fotos `
  --salida salidas/anejo_ejemplo_ficha.docx
```

---

## 4. Parámetros disponibles

| Parámetro | Obligatorio | Valor por defecto | Descripción |
| --- | :---: | --- | --- |
| `--modo` | Sí | — | `simple` o `ficha`. |
| `--excel` | Sí | — | Ruta al archivo `.xlsx` con el índice. |
| `--salida` | Sí | — | Ruta del archivo `.docx` de salida. |
| `--carpeta-fotos` | No | Carpeta del Excel | Directorio donde buscar las imágenes. |
| `--plantilla` | No | Ninguna | Plantilla `.docx` opcional (ej. `plantillas/base.docx`). |
| `--hoja` | No | Hoja activa | Nombre específico de la hoja del Excel. |
| `--titulo` | No | `ANEJO FOTOGRÁFICO` | Título principal del documento. |
| `--fuente` | No | `Arial` | Tipografía utilizada en todo el documento. |
| `--tamano` | No | `11` | Tamaño base de fuente en puntos. |
| `--max-px` | No | `1800` | Dimensión máxima en píxeles al redimensionar imágenes. |

### Ejemplo con plantilla y tipografía personalizada

```powershell
.\.venv\Scripts\python.exe scripts/generar_anejo_fotografico.py `
  --modo ficha `
  --excel datos_ejemplo/anejo_fotos/indice_ficha.xlsx `
  --carpeta-fotos datos_ejemplo/anejo_fotos `
  --plantilla plantillas/plantilla_proyecto.docx `
  --fuente Calibri `
  --tamano 10 `
  --titulo "ANEJO N.º 4: REPORTAJE FOTOGRÁFICO" `
  --salida salidas/anejo_personalizado.docx
```
