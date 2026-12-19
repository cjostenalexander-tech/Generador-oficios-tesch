# Generador de oficios TESCH v5.1

Aplicación de escritorio desarrollada en **Python** y **Tkinter** para generar formatos y oficios administrativos del Tecnológico de Estudios Superiores de Chicoloapan (TESCH), incluyendo formatos como *Disponibilidad de Horario*.

## Descarga e instalación del ejecutable (`.exe`)

1. Entra a la sección de **Releases** del repositorio y abre la versión **v5.1**:
   `https://github.com/jostenalexander-tech/Generador-oficios-tesch/releases/tag/5.1`
2. En el apartado **Assets**, descarga el archivo **`generador.de.oficios.tesch.actualizacion.5.1.exe`**.
3. Guarda el archivo en una carpeta dedicada (por ejemplo, `GeneradorOficiosTESCH`) en tu equipo con Windows.
   - *Nota:* Si al ejecutar el `.exe` tu programa solicita plantillas (`.docx`), íconos o recursos externos, coloca el ejecutable junto con esos archivos en la misma carpeta antes de abrirlo.

## Instrucciones de uso

1. Haz doble clic sobre **`generador.de.oficios.tesch.actualizacion.5.1.exe`** para iniciar la interfaz gráfica del archivo.
   - Si Windows SmartScreen o tu antivirus muestra una advertencia por ser un ejecutable recién compilado, revisa que provenga del release oficial y haz clic en **Más información > Ejecutar de todas formas** (o agrega una excepción en tu carpeta de trabajo si es necesario).
2. Selecciona el tipo de oficio o formato administrativo que deseas generar y completa los campos solicitados en pantalla.
3. Genera o exporta el documento resultante y verifica los datos antes de enviarlo o imprimirlo.

## Uso desde el código fuente (opcional para desarrollo)

Si deseas revisar o ejecutar el script directamente en lugar del `.exe`:

1. Asegúrate de tener **Python 3** instalado y descarga o clona el repositorio.
2. Instala las dependencias necesarias (como `python-docx` si el proyecto las utiliza) y ejecuta el script principal (`generador de oficios tesch actualizacion 5.1.py`) desde terminal o tu entorno de desarrollo.
3. Al iniciar por primera vez, el programa crea automáticamente una base de datos limpia (`usuarios_oficios.db`) para funcionar; si vienes de una instalación anterior, copia ahí tu base de datos y tu CSV de historial antes de abrirlo.

