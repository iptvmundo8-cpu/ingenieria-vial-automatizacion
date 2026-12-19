# ingenieria-vial-automatizacion

Repositorio para scripts, plantillas y documentación orientados a la automatización de tareas y flujos de trabajo en ingeniería vial.

## Estructura del repositorio

```text
ingenieria-vial-automatizacion/
├── scripts/           # Scripts de automatización
│   └── .gitkeep
├── plantillas/        # Plantillas base de Excel, Word o CAD
│   └── .gitkeep
├── datos_ejemplo/     # Archivos de prueba pequeños y sin datos confidenciales
│   └── .gitkeep
├── docs/              # Documentación técnica y guías de uso
│   └── .gitkeep
├── salidas/           # Archivos generados automáticamente (contenido ignorado por Git)
│   └── .gitkeep
├── .gitignore         # Reglas de exclusión para Git
└── README.md          # Descripción general y guía de inicio
```

## Scripts disponibles

- **`scripts/generar_anejo_fotografico.py`**: genera anejos fotográficos en Word (`.docx`) a partir de un índice Excel (`.xlsx`), con soporte para dos modos (`simple` y `ficha`), corrección EXIF, redimensionamiento proporcional, emparejado de fotos verticales consecutivas, tipografía configurable (`Arial 11 pt` negro por defecto) y plantillas Word opcionales. Consulta la guía completa en [`docs/anejo_fotografico.md`](docs/anejo_fotografico.md).

## Cómo trabajar en este repositorio

1. **Clonar el repositorio** (si aún no lo tienes localmente):
   ```powershell
   git clone <url-del-repositorio>
   cd ingenieria-vial-automatizacion
   ```
2. **Preparar el entorno de Python e instalar dependencias**:
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   pip install -r requirements.txt
   ```
3. **Organizar los archivos según su función**:
   - Agrega tus scripts en `scripts/`.
   - Guarda las plantillas reutilizables (Excel, Word, CAD) en `plantillas/`.
   - Usa `datos_ejemplo/` solo para pruebas pequeñas y sin información confidencial.
   - Documenta procedimientos, supuestos o guías en `docs/`.
   - Dirige los resultados generados automáticamente a `salidas/` (su contenido se ignora en Git).
4. **Guardar y subir cambios**:
   ```powershell
   git status
   git add .
   git commit -m "Describe tu cambio"
   git push
   ```

> **Nota:** No subas credenciales ni configuraciones locales (`.env`, `*.local`). Revisa `.gitignore` antes de añadir nuevos tipos de archivos.
