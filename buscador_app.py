import os
import sys
import time
import threading
import queue
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

import pdfplumber
import docx
from openpyxl import load_workbook
from docx.opc.exceptions import PackageNotFoundError

# ================= RUTAS BASE =================

def resource_path(relative_path):
    """
    Devuelve la ruta correcta tanto en ejecución normal
    como cuando está empaquetado con PyInstaller.
    """
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)




BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ICON_PATH = resource_path("Escudo_cobreloa.ico")


# ================= CONFIGURACIÓN =================

EXTENSIONES_VALIDAS = (".pdf", ".docx", ".xlsx")
CARPETAS_IGNORADAS = ("CAD", "DWG", "PLN CAD", "PLANOS")
TIEMPO_MAX_PDF = 5  # segundos máximos por PDF

cola_ui = queue.Queue()

# ================= MOTOR DE BÚSQUEDA =================

def buscar_en_pdf(ruta, palabra):
    palabra = palabra.lower()
    inicio = time.time()
    total = 0
    paginas = []

    try:
        with pdfplumber.open(ruta) as pdf:
            for i, page in enumerate(pdf.pages, start=1):
                if time.time() - inicio > TIEMPO_MAX_PDF:
                    return None

                texto = page.extract_text()
                if texto:
                    conteo = texto.lower().count(palabra)
                    if conteo > 0:
                        total += conteo
                        paginas.append(i)
    except Exception:
        return None

    if total > 0:
        return {"total": total, "paginas": paginas}
    return None


def buscar_en_docx(ruta, palabra):
    if os.path.basename(ruta).startswith("~$"):
        return None

    try:
        doc = docx.Document(ruta)
    except PackageNotFoundError:
        return None
    except Exception:
        return None

    texto = " ".join(p.text for p in doc.paragraphs).lower()
    total = texto.count(palabra.lower())

    if total > 0:
        return {"total": total, "paginas": []}
    return None


def buscar_en_xlsx(ruta, palabra):
    palabra = palabra.lower()
    total = 0

    try:
        wb = load_workbook(ruta, data_only=True)
    except Exception:
        return None

    for sheet in wb:
        for row in sheet.iter_rows(values_only=True):
            for cell in row:
                if isinstance(cell, str):
                    total += cell.lower().count(palabra)

    if total > 0:
        return {"total": total, "paginas": []}
    return None


def buscar_documentos(palabra, carpeta_base):
    palabra = palabra.lower()
    inicio = time.time()
    resultados = []

    archivos = []
    for root, dirs, files in os.walk(carpeta_base):
        dirs[:] = [d for d in dirs if d.upper() not in CARPETAS_IGNORADAS]
        for f in files:
            if f.lower().endswith(EXTENSIONES_VALIDAS):
                archivos.append(os.path.join(root, f))

    total_archivos = len(archivos)
    procesados = 0

    for ruta in archivos:
        procesados += 1
        porcentaje = int((procesados / total_archivos) * 100)
        cola_ui.put(("PROGRESO", porcentaje))

        resultado = None
        if ruta.lower().endswith(".pdf"):
            resultado = buscar_en_pdf(ruta, palabra)
        elif ruta.lower().endswith(".docx"):
            resultado = buscar_en_docx(ruta, palabra)
        elif ruta.lower().endswith(".xlsx"):
            resultado = buscar_en_xlsx(ruta, palabra)

        if resultado:
            resultados.append((ruta, resultado["total"], resultado["paginas"]))

    tiempo_total = time.time() - inicio
    return resultados, tiempo_total

# ================= INTERFAZ =================

def abrir_archivo(ruta):
    try:
        os.startfile(ruta)
    except Exception as e:
        messagebox.showerror("Error", str(e))


def seleccionar_carpeta():
    carpeta = filedialog.askdirectory()
    if carpeta:
        entry_carpeta.delete(0, tk.END)
        entry_carpeta.insert(0, carpeta)


def iniciar_busqueda():
    palabra = entry_palabra.get().strip()
    carpeta = entry_carpeta.get().strip()

    if not palabra:
        messagebox.showerror("Error", "Ingrese una palabra a buscar")
        return

    if not carpeta or not os.path.isdir(carpeta):
        messagebox.showerror("Error", "Seleccione un directorio válido")
        return

    area_resultados.delete(1.0, tk.END)
    area_resultados.insert(tk.END, f"PALABRA CLAVE: {palabra}\n")
    area_resultados.insert(tk.END, f"DIRECTORIO: {carpeta}\n")
    area_resultados.insert(tk.END, "-" * 60 + "\n")

    progress["value"] = 0
    lbl_estado.config(text="Buscando...")
    btn_buscar.config(state=tk.DISABLED)

    def tarea():
        resultados, tiempo = buscar_documentos(palabra, carpeta)

        def finalizar():
            area_resultados.insert(tk.END, "\nRESULTADOS\n")
            area_resultados.insert(tk.END, "-" * 60 + "\n")

            for ruta, ocurrencias, paginas in resultados:
                nombre = os.path.basename(ruta)

                area_resultados.insert(tk.END, f"Documento: {nombre}\n")

                # ---- HIPERVÍNCULO SOLO EN LA RUTA ----
                inicio_ruta = area_resultados.index("end-1c")
                area_resultados.insert(tk.END, f"Ruta completa: {ruta}\n")
                fin_ruta = area_resultados.index("end-1c")

                tag = f"ruta_{hash(ruta)}"

                area_resultados.tag_add(tag, inicio_ruta, fin_ruta)
                area_resultados.tag_config(
                    tag,
                    foreground="blue",
                    underline=True
                )

                area_resultados.tag_bind(
                    tag,
                    "<Enter>",
                    lambda e: area_resultados.config(cursor="hand2")
                )
                area_resultados.tag_bind(
                    tag,
                    "<Leave>",
                    lambda e: area_resultados.config(cursor="")
                )
                area_resultados.tag_bind(
                    tag,
                    "<Button-1>",
                    lambda e, r=ruta: abrir_archivo(r)
                )

                area_resultados.insert(tk.END, f"Ocurrencias: {ocurrencias}\n")
                if paginas:
                    area_resultados.insert(
                        tk.END,
                        f"Páginas: {', '.join(map(str, paginas))}\n"
                    )

                area_resultados.insert(tk.END, "-" * 50 + "\n")

            minutos = int(tiempo // 60)
            segundos = int(tiempo % 60)

            area_resultados.insert(
                tk.END,
                f"\nTiempo total: {minutos} min {segundos} seg\n"
            )

            lbl_estado.config(text="Búsqueda finalizada")
            btn_buscar.config(state=tk.NORMAL)

        app.after(0, finalizar)

    threading.Thread(target=tarea, daemon=True).start()


def procesar_cola():
    while not cola_ui.empty():
        tipo, valor = cola_ui.get()
        if tipo == "PROGRESO":
            progress["value"] = valor
            lbl_estado.config(text=f"Progreso: {valor}%")
    app.after(100, procesar_cola)

# ================= VENTANA PRINCIPAL =================

app = tk.Tk()
app.title("Software de Tomás – Aguante Cobreloa")
app.iconbitmap(default=ICON_PATH)
app.geometry("950x650")

frame_top = tk.Frame(app)
frame_top.pack(fill=tk.X, padx=10, pady=5)

tk.Label(frame_top, text="Palabra clave:").grid(row=0, column=0, sticky="w")
entry_palabra = tk.Entry(frame_top, width=30)
entry_palabra.grid(row=0, column=1, padx=5)

tk.Label(frame_top, text="Directorio:").grid(row=1, column=0, sticky="w")
entry_carpeta = tk.Entry(frame_top, width=60)
entry_carpeta.grid(row=1, column=1, padx=5)

tk.Button(
    frame_top,
    text="Seleccionar...",
    command=seleccionar_carpeta
).grid(row=1, column=2, padx=5)

btn_buscar = tk.Button(app, text="Buscar", command=iniciar_busqueda)
btn_buscar.pack(pady=5)

progress = ttk.Progressbar(app, length=400, mode="determinate")
progress.pack(padx=10)

lbl_estado = tk.Label(app, text="Listo")
lbl_estado.pack(pady=2)

area_resultados = scrolledtext.ScrolledText(app, wrap=tk.WORD)
area_resultados.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

procesar_cola()
app.mainloop()
