# DocToPDF

Aplicación de escritorio desarrollada en Python para convertir documentos de Microsoft Word (`.docx`) a formato PDF mediante una interfaz gráfica sencilla e intuitiva.

Permite convertir documentos individualmente o procesar varios archivos seleccionando una carpeta, mostrando el progreso de cada conversión.

## Características principales

- Conversión de documentos DOCX a PDF.
- Selección individual de documentos.
- Procesamiento por lotes mediante selección de carpetas.
- Barra de progreso en tiempo real.
- Visualización del archivo que se está procesando.
- Validación de formatos y rutas.
- Gestión de errores y notificaciones al usuario.
- Generación de ejecutable para Windows mediante PyInstaller.

## Tecnologías utilizadas

- **Python:** lenguaje principal.
- **Tkinter / ttk:** desarrollo de la interfaz gráfica.
- **docx2pdf:** conversión de documentos.
- **Threading y Queue:** procesamiento en segundo plano y comunicación de resultados.
- **Pathlib:** gestión de rutas y archivos.
- **PyInstaller:** generación del ejecutable.

## Requisitos

- Python 3.8 o posterior.
- Microsoft Word instalado.
- Sistema operativo Windows o macOS.
- Dependencias indicadas en `requirements.txt`.

**Nota:** La conversión depende de Microsoft Word y de la automatización de Office disponible en el equipo.

## Instalación

Clona el repositorio:

```bash
git clone https://github.com/OsCardenas7/DocToPDF.git
cd DocToPDF
```

Crea un entorno virtual:

```bash
python -m venv .venv
```

Actívalo en Windows:

```powershell
.\.venv\Scripts\Activate.ps1
```

Instala las dependencias:

```bash
python -m pip install -r requirements.txt
```

## Ejecución

Inicia la aplicación:

```bash
python ConversorDocToPdf.py
```

Selecciona un documento DOCX o una carpeta que contenga documentos DOCX y pulsa **Convertir a PDF**.

Los archivos PDF generados se guardan junto a sus documentos originales.

## Generar ejecutable

El proyecto incluye una configuración de PyInstaller.

Instala PyInstaller:

```bash
python -m pip install pyinstaller
```

Genera el ejecutable:

```bash
pyinstaller ConversorDocToPdf.spec
```

El ejecutable se genera en la carpeta `dist`.

## Limitaciones

- Solo admite documentos `.docx`; no admite el formato antiguo `.doc`.
- Requiere Microsoft Word instalado para realizar la conversión.
- El procesamiento de carpetas no incluye subcarpetas.


## 📥 Descargar aplicación

Descarga la versión ejecutable para Windows desde:

[Descargar DocToPDF](../../releases/latest)

La aplicación permite convertir documentos DOCX a PDF sin necesidad de ejecutar manualmente el código fuente.

**Requisitos:**
- Windows.
- Microsoft Word instalado.

**Nota:** La aplicación ha sido empaquetada con PyInstaller y probada en un equipo Windows diferente al de desarrollo.


## Autor

**Oscar Cárdenas**

Ingeniero de Sistemas | Especialista en Desarrollo de Software

- GitHub: https://github.com/OsCardenas7
- LinkedIn: https://www.linkedin.com/in/oscar-cardenas-aroca-a9a82522b/

---

Proyecto personal desarrollado con fines prácticos y de aprendizaje en programación y automatización de tareas.
