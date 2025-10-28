import os
import win32com.client as win32

# Ruta del archivo Excel
input_file = r"C:\Users\Sistemas\Desktop\jenifer\35 iva.xlsx"

# Ruta de salida PDF (mismo nombre, distinta extensión)
output_file = os.path.splitext(input_file)[0] + ".pdf"

# Abre Excel
excel = win32.gencache.EnsureDispatch('Excel.Application')
excel.Visible = False  # No mostrar ventana

# Abre el libro
wb = excel.Workbooks.Open(input_file)

# Ajustar para que todo el contenido se imprima
for sheet in wb.Sheets:
    sheet.PageSetup.Zoom = False
    sheet.PageSetup.FitToPagesTall = False  # Permite varias páginas en alto
    sheet.PageSetup.FitToPagesWide = 1      # Ajusta todo el ancho en una sola página

# Exporta a PDF
wb.ExportAsFixedFormat(0, output_file)

# Cierra
wb.Close(SaveChanges=False)
excel.Quit()

print(f"PDF generado en: {output_file}")
