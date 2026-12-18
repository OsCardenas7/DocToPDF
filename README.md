# DocToPDF

Aplicacion de escritorio para convertir documentos de Microsoft Word (`.docx`) a PDF. Puedes seleccionar un documento o una carpeta; al convertir una carpeta, se procesan los archivos `.docx` que contiene directamente, ordenados por nombre.

## Requisitos

- Windows o macOS.
- Python 3.8 o posterior.
- Microsoft Word instalado. `docx2pdf` automatiza Word y no convierte documentos sin esta aplicacion.

## Instalacion

1. Clona el repositorio y entra en su carpeta:

   ```powershell
   git clone https://github.com/<usuario>/DocToPDF.git
   cd DocToPDF
   ```

2. (Opcional, recomendado) Crea y activa un entorno virtual:

   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

3. Instala las dependencias:

   ```powershell
   python -m pip install -r requirements.txt
   ```

## Uso

Inicia la aplicacion con:

```powershell
python ConversorDocToPdf.py
```

En la ventana, elige un archivo `.docx` o una carpeta con documentos y pulsa **Convertir a PDF**. Los PDF se guardan junto a los documentos de origen.

## Crear un ejecutable en Windows

El proyecto incluye una especificacion de PyInstaller. Para generar el ejecutable:

```powershell
python -m pip install pyinstaller
pyinstaller ConversorDocToPdf.spec
```

El resultado se genera en `dist/ConversorDocToPdf.exe`. Microsoft Word debe estar instalado tambien en el equipo donde se ejecute el programa.

## Archivos del proyecto

- `ConversorDocToPdf.py`: interfaz grafica y logica de conversion.
- `ConversorDocToPdf.spec`: configuracion para crear el ejecutable con PyInstaller.
- `requirements.txt`: dependencias de Python.

## Limitaciones

- Solo se admiten archivos `.docx`; los documentos antiguos `.doc` no son compatibles.
- La conversion depende de Microsoft Word y de la automatizacion de Office disponible en el equipo.
- La seleccion de carpeta no busca documentos en subcarpetas.
