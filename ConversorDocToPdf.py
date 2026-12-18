import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, font, messagebox, ttk

from docx2pdf import convert


def listar_documentos(ruta):
    """Devuelve los DOCX que se convertirán, en el orden de su nombre."""
    if ruta.is_file():
        return [ruta]
    return sorted(
        (
            archivo
            for archivo in ruta.iterdir()
            if archivo.is_file() and archivo.suffix.lower() == ".docx"
        ),
        key=lambda archivo: archivo.name.casefold(),
    )


def _estado_pdf(ruta):
    try:
        archivo = ruta.stat()
    except FileNotFoundError:
        return None
    return archivo.st_mtime_ns, archivo.st_size


def _pdf_generado_durante_conversion(ruta, estado_anterior):
    try:
        estado_actual = _estado_pdf(ruta)
        if estado_actual is None or estado_actual[1] == 0:
            return False
        with ruta.open("rb") as archivo:
            es_pdf = archivo.read(5) == b"%PDF-"
    except OSError:
        return False

    return es_pdf and estado_actual != estado_anterior


def iniciar_interfaz():
    ventana = tk.Tk()
    ventana.title("Word a PDF | Conversor")
    ventana.geometry("760x490")
    ventana.minsize(640, 450)

    colores = {
        "fondo": "#18263B",
        "panel": "#22334D",
        "panel_claro": "#2A3D59",
        "entrada": "#1B2B42",
        "texto": "#F1F5FB",
        "secundario": "#B5C3D8",
        "azul": "#55A6FF",
        "azul_hover": "#78B8FF",
        "azul_presionado": "#3788E0",
        "borde": "#354B69",
        "progreso_fondo": "#344761",
    }
    ventana.configure(bg=colores["fondo"])

    familias = set(font.families(ventana))
    fuente = "Berlin Sans FB" if "Berlin Sans FB" in familias else "Segoe UI"
    fuente_titulo = (fuente, 20, "bold")
    fuente_subtitulo = (fuente, 10)
    fuente_normal = (fuente, 10)
    fuente_boton = (fuente, 10, "bold")
    fuente_archivo = (fuente, 9)

    estilo = ttk.Style(ventana)
    estilo.theme_use("clam")
    estilo.configure(
        "TFrame",
        background=colores["fondo"],
    )
    estilo.configure(
        "Card.TFrame",
        background=colores["panel"],
    )
    estilo.configure(
        "TLabel",
        background=colores["fondo"],
        foreground=colores["texto"],
        font=fuente_normal,
    )
    estilo.configure(
        "Muted.TLabel",
        background=colores["fondo"],
        foreground=colores["secundario"],
        font=fuente_subtitulo,
    )
    estilo.configure(
        "Card.TLabel",
        background=colores["panel"],
        foreground=colores["texto"],
        font=fuente_normal,
    )
    estilo.configure(
        "CardMuted.TLabel",
        background=colores["panel"],
        foreground=colores["secundario"],
        font=fuente_subtitulo,
    )
    estilo.configure(
        "File.TLabel",
        background=colores["panel"],
        foreground=colores["azul_hover"],
        font=fuente_archivo,
    )
    estilo.configure(
        "TButton",
        background=colores["panel_claro"],
        foreground=colores["texto"],
        bordercolor=colores["borde"],
        lightcolor=colores["panel_claro"],
        darkcolor=colores["panel_claro"],
        padding=(12, 9),
        font=fuente_boton,
        relief="flat",
    )
    estilo.map(
        "TButton",
        background=[
            ("disabled", colores["panel_claro"]),
            ("pressed", colores["azul_presionado"]),
            ("active", colores["azul"]),
        ],
        foreground=[("disabled", colores["secundario"])],
        bordercolor=[("active", colores["azul"])],
    )
    estilo.configure(
        "Accent.TButton",
        background=colores["azul"],
        foreground="#10233A",
        bordercolor=colores["azul"],
        lightcolor=colores["azul"],
        darkcolor=colores["azul"],
        padding=(18, 10),
        font=fuente_boton,
    )
    estilo.map(
        "Accent.TButton",
        background=[
            ("disabled", colores["panel_claro"]),
            ("pressed", colores["azul_presionado"]),
            ("active", colores["azul_hover"]),
        ],
        foreground=[("disabled", colores["secundario"])],
    )
    estilo.configure(
        "TEntry",
        fieldbackground=colores["entrada"],
        foreground=colores["texto"],
        insertcolor=colores["texto"],
        bordercolor=colores["borde"],
        padding=9,
    )
    estilo.configure(
        "Blue.Horizontal.TProgressbar",
        troughcolor=colores["progreso_fondo"],
        background=colores["azul"],
        bordercolor=colores["progreso_fondo"],
        lightcolor=colores["azul"],
        darkcolor=colores["azul"],
        thickness=12,
    )

    ruta_seleccionada = tk.StringVar()
    estado = tk.StringVar(value="Elige un documento o una carpeta para comenzar.")
    archivo_actual = tk.StringVar(value="Aún no hay ningún archivo en conversión.")
    progreso_texto = tk.StringVar(value="0 de 0 documentos")
    resultados = queue.Queue()

    def restablecer_progreso():
        barra.configure(maximum=1, value=0)
        progreso_texto.set("0 de 0 documentos")
        archivo_actual.set("Aún no hay ningún archivo en conversión.")

    def elegir_archivo():
        ruta = filedialog.askopenfilename(
            title="Seleccionar documento de Word",
            filetypes=[("Documentos de Word (.docx)", "*.docx")],
        )
        if ruta:
            ruta_seleccionada.set(ruta)
            estado.set("Documento seleccionado. Está listo para convertir.")
            restablecer_progreso()

    def elegir_carpeta():
        ruta = filedialog.askdirectory(title="Seleccionar carpeta con documentos")
        if ruta:
            ruta_seleccionada.set(ruta)
            estado.set("Carpeta seleccionada. Está lista para convertir.")
            restablecer_progreso()

    def habilitar_controles():
        boton_convertir.configure(state="normal")
        boton_archivo.configure(state="normal")
        boton_carpeta.configure(state="normal")

    def comprobar_resultados():
        while True:
            try:
                resultado = resultados.get_nowait()
            except queue.Empty:
                break

            tipo = resultado[0]
            if tipo == "progreso":
                _, indice, total, nombre = resultado
                barra.configure(maximum=total, value=indice - 1)
                progreso_texto.set(f"Completados: {indice - 1} de {total}")
                archivo_actual.set(
                    f"Convirtiendo archivo {indice} de {total}: {nombre}"
                )
            elif tipo == "archivo_completado":
                _, indice, total = resultado
                barra.configure(maximum=total, value=indice)
                progreso_texto.set(f"Completados: {indice} de {total}")
                archivo_actual.set("Documento convertido. Preparando el siguiente...")
            elif tipo == "completado":
                _, total, advertencias_cierre = resultado
                barra.configure(maximum=total, value=total)
                progreso_texto.set(f"{total} de {total} documentos")
                if advertencias_cierre:
                    archivo_actual.set(
                        "Los PDF se generaron, pero Word informó un error al cerrarse."
                    )
                    estado.set("Conversión completada con advertencias.")
                else:
                    archivo_actual.set(
                        "Todos los documentos se convirtieron correctamente."
                    )
                    estado.set("Conversión completada.")
                habilitar_controles()
                if advertencias_cierre:
                    detalles = "\n".join(
                        f"• {nombre}: {error}"
                        for nombre, error in advertencias_cierre
                    )
                    messagebox.showwarning(
                        "Conversión completada con advertencias",
                        (
                            f"Se generaron {total} PDF, pero Word informó errores "
                            "al cerrarse:\n\n"
                            f"{detalles}"
                        ),
                        parent=ventana,
                    )
                else:
                    messagebox.showinfo(
                        "Conversión completada",
                        f"Se convirtieron correctamente {total} documento(s).",
                        parent=ventana,
                    )
                return
            else:
                _, nombre, error = resultado
                archivo_actual.set(f"No se pudo convertir: {nombre}")
                estado.set("La conversión se detuvo por un error.")
                habilitar_controles()
                messagebox.showerror(
                    "Error de conversión",
                    f"No se pudo convertir «{nombre}»:\n{error}",
                    parent=ventana,
                )
                return

        ventana.after(100, comprobar_resultados)

    def convertir_seleccion():
        texto_ruta = ruta_seleccionada.get().strip()
        if not texto_ruta:
            messagebox.showwarning(
                "Falta seleccionar una ruta",
                "Selecciona un archivo DOCX o una carpeta antes de convertir.",
                parent=ventana,
            )
            return

        ruta = Path(texto_ruta)
        if not ruta.exists():
            messagebox.showerror(
                "Ruta no encontrada",
                "La ruta seleccionada ya no existe.",
                parent=ventana,
            )
            return
        if ruta.is_file() and ruta.suffix.lower() != ".docx":
            messagebox.showerror(
                "Formato no compatible",
                "Selecciona un archivo .docx. Los archivos .doc antiguos no son compatibles.",
                parent=ventana,
            )
            return
        if not ruta.is_file() and not ruta.is_dir():
            messagebox.showerror(
                "Ruta no válida",
                "Selecciona un archivo DOCX o una carpeta.",
                parent=ventana,
            )
            return

        documentos = listar_documentos(ruta)
        if not documentos:
            messagebox.showwarning(
                "No hay documentos DOCX",
                "La carpeta seleccionada no contiene archivos .docx.",
                parent=ventana,
            )
            return

        boton_convertir.configure(state="disabled")
        boton_archivo.configure(state="disabled")
        boton_carpeta.configure(state="disabled")
        estado.set("Conversión en curso. Puedes seguir el avance aquí.")
        barra.configure(maximum=len(documentos), value=0)
        progreso_texto.set(f"0 de {len(documentos)} documentos")

        def ejecutar_conversion():
            advertencias_cierre = []
            for indice, documento in enumerate(documentos, start=1):
                resultados.put(
                    ("progreso", indice, len(documentos), documento.name)
                )
                pdf_salida = documento.with_suffix(".pdf")
                estado_anterior = None
                try:
                    estado_anterior = _estado_pdf(pdf_salida)
                    convert(str(documento))
                except Exception as error:
                    if _pdf_generado_durante_conversion(
                        pdf_salida, estado_anterior
                    ):
                        advertencias_cierre.append((documento.name, str(error)))
                    else:
                        resultados.put(("error", documento.name, str(error)))
                        return
                resultados.put(("archivo_completado", indice, len(documentos)))
            resultados.put(
                ("completado", len(documentos), advertencias_cierre)
            )

        threading.Thread(target=ejecutar_conversion, daemon=True).start()
        ventana.after(100, comprobar_resultados)

    contenido = ttk.Frame(ventana, padding=(30, 26))
    contenido.pack(fill="both", expand=True)

    ttk.Label(
        contenido,
        text="Word a PDF",
        font=fuente_titulo,
    ).pack(anchor="w")
    ttk.Label(
        contenido,
        text="Convierte tus documentos de forma sencilla y sigue el avance en tiempo real.",
        style="Muted.TLabel",
        wraplength=680,
    ).pack(anchor="w", pady=(5, 22))

    tarjeta = ttk.Frame(contenido, style="Card.TFrame", padding=20)
    tarjeta.pack(fill="x")
    ttk.Label(
        tarjeta,
        text="1. Selecciona qué quieres convertir",
        style="Card.TLabel",
        font=(fuente, 11, "bold"),
    ).pack(anchor="w", pady=(0, 6))
    ttk.Label(
        tarjeta,
        text="Elige un documento .docx o una carpeta con documentos .docx.",
        style="CardMuted.TLabel",
    ).pack(anchor="w", pady=(0, 12))

    fila_ruta = ttk.Frame(tarjeta, style="Card.TFrame")
    fila_ruta.pack(fill="x")
    ttk.Entry(
        fila_ruta,
        textvariable=ruta_seleccionada,
        state="readonly",
    ).pack(side="left", fill="x", expand=True)
    boton_archivo = ttk.Button(
        fila_ruta, text="Elegir archivo", command=elegir_archivo
    )
    boton_archivo.pack(side="left", padx=(10, 0))
    boton_carpeta = ttk.Button(
        fila_ruta, text="Elegir carpeta", command=elegir_carpeta
    )
    boton_carpeta.pack(side="left", padx=(8, 0))

    ttk.Label(
        contenido,
        text="2. Progreso de conversión",
        font=(fuente, 11, "bold"),
    ).pack(anchor="w", pady=(24, 10))
    barra = ttk.Progressbar(
        contenido,
        style="Blue.Horizontal.TProgressbar",
        mode="determinate",
        maximum=1,
        value=0,
    )
    barra.pack(fill="x")

    fila_progreso = ttk.Frame(contenido)
    fila_progreso.pack(fill="x", pady=(9, 0))
    ttk.Label(fila_progreso, textvariable=progreso_texto).pack(side="right")
    ttk.Label(
        contenido,
        textvariable=archivo_actual,
        style="Muted.TLabel",
        wraplength=690,
    ).pack(anchor="w", pady=(7, 0))

    pie = ttk.Frame(contenido)
    pie.pack(fill="x", side="bottom", pady=(20, 0))
    ttk.Label(
        pie,
        textvariable=estado,
        style="Muted.TLabel",
        wraplength=450,
    ).pack(side="left", fill="x", expand=True)
    boton_convertir = ttk.Button(
        pie,
        text="Convertir a PDF",
        style="Accent.TButton",
        command=convertir_seleccion,
    )
    boton_convertir.pack(side="right")

    ventana.mainloop()


if __name__ == "__main__":
    iniciar_interfaz()
