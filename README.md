# Generador de oficios TESCH v5.1

Aplicación de escritorio en Python y Tkinter para generar formatos y oficios administrativos del **Tecnológico de Estudios Superiores de Chicoloapan (TESCH)**, incluyendo hojas de disponibilidad de horario, bitácoras en Excel y asistencia con IA.

- **Sitio / Documentación (GitHub Pages):** https://cjostenalexander-tech.github.io/Generador-oficios-tesch/
- **Repositorio:** https://github.com/cjostenalexander-tech/Generador-oficios-tesch

## Características
- Interfaz gráfica con `tkinter` e ícono institucional (`LOGO TESCH.ico`).
- Generación de documentos a partir de plantillas Word (`Oficio machote.docx` y `Disponibilidad de horario 2026-2.docx`).
- Recursos visuales incluidos (`logo tesch.jpg` / `LOGO TESCH.ico`).
- Integración con API compatible con OpenAI/Groq mediante variables de entorno (`.env`).
- Compilación portable a un solo archivo (`GeneradorOficiosTESCH.exe`) con PyInstaller / `auto-py-to-exe`.

## Estructura principal del proyecto
- `generador de oficios tesch actualizacion 5.1.py` — Código principal de la aplicación.
- `Oficio machote.docx` — Plantilla base para oficios.
- `Disponibilidad de horario 2026-2.docx` — Formato de disponibilidad docente.
- `LOGO TESCH.ico` y `logo tesch.jpg` — Identidad visual del TESCH.
- `index.html` — Página de presentación para GitHub Pages.

## Configuración local (`.env`)
El archivo `.env` **no** se incluye en el repositorio ni debe empaquetarse dentro del ejecutable. Crea un `.env` local en la misma carpeta que `GeneradorOficiosTESCH.exe` (o junto al script):

```env
GROQ_API_KEY=tu_clave_aqui


1. Asegúrate de tener **Python 3** instalado y descarga o clona el repositorio.
2. Instala las dependencias necesarias (como `python-docx` si el proyecto las utiliza) y ejecuta el script principal (`generador de oficios tesch actualizacion 5.1.py`) desde terminal o tu entorno de desarrollo.
3. Al iniciar por primera vez, el programa crea automáticamente una base de datos limpia (`usuarios_oficios.db`) para funcionar; si vienes de una instalación anterior, copia ahí tu base de datos y tu CSV de historial antes de abrirlo.

## Requisitos

### Solo ejecutable (`GeneradorOficiosTESCH.exe`)
- Windows de 64 bits (no requiere instalar Python).
- Archivo `.env` local en la misma carpeta que el `.exe` con tu clave de API (por ejemplo, `GROQ_API_KEY=...`).

### Ejecutar o modificar el código fuente
- Python 3.12+
- Dependencias principales: `python-docx`, `openpyxl`, `python-dotenv`, `openai`, `Pillow` (y `tkinter` disponible en la instalación).

### Recompilar el `.exe`
- `pyinstaller` o `auto-py-to-exe`.

