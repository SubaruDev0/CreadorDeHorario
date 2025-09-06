from openpyxl import Workbook
from openpyxl.styles import PatternFill, Alignment, Font
from openpyxl.utils import get_column_letter

# Horas únicas y ordenadas, tal como las pediste
horas = [
    "08:00",
    "09:20",
    "09:30",
    "10:50",
    "11:00",
    "12:20",
    "12:30",
    "13:10",
    "13:11",
    "14:30",
    "14:31",
    "14:40",
    "16:00",
    "16:10",
    "17:30",
    "18:50",
]

dias = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado"]

wb = Workbook()
ws = wb.active
ws.title = "Horario Vacío"

# Configuraciones para estilos
header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
hora_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
center_align = Alignment(horizontal="center", vertical="center")
bold_font = Font(bold=True)

# Encabezado días
ws.cell(row=1, column=1, value="Hora / Día").font = bold_font
ws.cell(row=1, column=1).fill = header_fill
ws.column_dimensions[get_column_letter(1)].width = 12

for i, dia in enumerate(dias, start=2):
    c = ws.cell(row=1, column=i, value=dia)
    c.font = bold_font
    c.fill = header_fill
    ws.column_dimensions[get_column_letter(i)].width = 15

# Columnas de horas
for i, hora in enumerate(horas, start=2):
    c = ws.cell(row=i, column=1, value=hora)
    c.font = bold_font
    c.fill = hora_fill
    c.alignment = center_align
    ws.row_dimensions[i].height = 25

# Celdas vacías para horario (con borde sutil y centrado)
from openpyxl.styles.borders import Border, Side

thin_border = Border(left=Side(style='thin'),
                     right=Side(style='thin'),
                     top=Side(style='thin'),
                     bottom=Side(style='thin'))

for fila in range(2, 2 + len(horas)):
    for col in range(2, 2 + len(dias)):
        celda = ws.cell(row=fila, column=col)
        celda.border = thin_border
        celda.alignment = center_align

# Guardar archivo
archivo = "Horario_vacio.xlsx"
wb.save(archivo)
print(f"Archivo '{archivo}' generado con éxito.")
