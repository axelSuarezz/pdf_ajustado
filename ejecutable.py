import os
import tempfile
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import win32com.client as win32
import shutil


def convertir_excel_a_pdf(filepath):
    try:
        # PDF final junto al Excel original
        final_pdf = os.path.splitext(filepath)[0] + ".pdf"

        # Si es .xls → lo convierto primero con pandas a .xlsx real
        if filepath.lower().endswith(".xls"):
            # Crear archivo temporal único
            with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
                temp_xlsx = tmp.name

            try:
                df = pd.read_csv(filepath, sep=";", engine="python")
            except Exception:
                df = pd.read_csv(filepath, sep="\t", engine="python")

            df.to_excel(temp_xlsx, index=False)
            filepath = temp_xlsx

        # Exportar con Excel a PDF (primero en TEMP)
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp_pdf:
            temp_pdf = tmp_pdf.name

        excel = win32.gencache.EnsureDispatch('Excel.Application')
        excel.Visible = False
        wb = excel.Workbooks.Open(filepath)

        for sheet in wb.Sheets:
            sheet.PageSetup.Zoom = False
            sheet.PageSetup.FitToPagesTall = False
            sheet.PageSetup.FitToPagesWide = 1

        wb.ExportAsFixedFormat(0, temp_pdf)
        wb.Close(SaveChanges=False)
        excel.Quit()

        # Mover PDF final junto al Excel original
        shutil.move(temp_pdf, final_pdf)

        # Borrar temporal .xlsx si se creó
        if filepath.endswith("_temp.xlsx") and os.path.exists(filepath):
            os.remove(filepath)

        return final_pdf
    except Exception as e:
        return str(e)


def seleccionar_archivo():
    filepath = filedialog.askopenfilename(
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    if not filepath:
        return

    resultado = convertir_excel_a_pdf(filepath)

    if resultado.endswith(".pdf") and os.path.exists(resultado):
        messagebox.showinfo("✅ Éxito", f"PDF generado en:\n{resultado}")
        # 👉 Para abrir automáticamente el PDF:
        # os.startfile(resultado)
    else:
        messagebox.showerror("❌ Error", f"Ocurrió un problema:\n{resultado}")


# ---- Interfaz Tkinter ----
root = tk.Tk()
root.title("Excel ➝ PDF Converter")
root.configure(bg="black")

label = tk.Label(
    root,
    text="Selecciona un archivo Excel (.xls / .xlsx)\npara convertir a PDF",
    bg="black",
    fg="white",
    font=("Consolas", 10)
)
label.pack(pady=20)

btn = tk.Button(
    root,
    text="📂 Seleccionar archivo",
    command=seleccionar_archivo,
    bg="black",
    fg="white",
    font=("Consolas", 10),
    activebackground="gray20",
    activeforeground="white",
    relief="flat",
    padx=10,
    pady=5
)
btn.pack(pady=10)

root.mainloop()
