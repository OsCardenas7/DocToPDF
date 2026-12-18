# DocToPDF

Aplicación de escritorio para convertir documentos de Microsoft Word (`.docx`) a PDF. Puedes seleccionar un documento o una carpeta; al convertir una carpeta, se procesan los archivos `.docx` que contiene directamente, ordenados por nombre.

## Requisitos

- Windows o macOS con Microsoft Word instalado.
- Python 3.8 o posterior.
- `docx2pdf` automatiza Word y no puede convertir documentos si Microsoft Word no está instalado.

## Instalación

1. Clona el repositorio y entra en su carpeta:

   ```powershell
   git clone https://github.com/OsCardenas7/DocToPDF.git
   cd DocToPDF
   ```

2. (Recomendado) Crea un entorno virtual:

   ```powershell
   python -m venv .venv
   ```

   Actívalo en Windows PowerShell:

   ```powershell
   .\.venv\Scripts\Activate.ps1
   ```

   En macOS, actívalo con:

   ```bash
   source .venv/bin/activate
   ```

3. Instala las dependencias:

   ```powershell
   python -m pip install -r requirements.txt
   ```

## Uso

Inicia la aplicación con:

```powershell
python ConversorDocToPdf.py
```

En la ventana, elige un archivo `.docx` o una carpeta con documentos y pulsa **Convertir a PDF**. Los PDF se guardan junto a los documentos de origen.

## Crear un ejecutable en Windows

El proyecto incluye una especificación de PyInstaller. Para generar el ejecutable:

```powershell
python -m pip install pyinstaller
pyinstaller ConversorDocToPdf.spec
```

El resultado se genera en `dist/ConversorDocToPdf.exe`. Microsoft Word también debe estar instalado en el equipo donde se ejecute el programa.

## Archivos del proyecto

- `ConversorDocToPdf.py`: interfaz gráfica y lógica de conversión.
- `ConversorDocToPdf.spec`: configuracion para crear el ejecutable con PyInstaller.
- `requirements.txt`: dependencias de Python.

## Limitaciones

- Solo se admiten archivos `.docx`; los documentos antiguos `.doc` no son compatibles.
- La conversión depende de Microsoft Word y de la automatización de Office disponible en el equipo.
- La selección de carpeta no busca documentos en subcarpetas.
