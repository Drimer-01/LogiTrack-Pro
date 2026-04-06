"""
generate_excel.py
Genera el archivo LogiTrack_Pro_ERU_Picking.xlsx con 2 hojas:
  - ERU    : Exactitud de Registro por Ubicación (21 columnas, estilo SAP)
  - Picking: Cumplimiento de Picking              (22 columnas, estilo SAP)
"""

import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Estilos globales
# ---------------------------------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor="1A365D")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
DATA_FONT   = Font(name="Calibri", size=10)
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
PCT_FMT  = "0.00%"
DATE_FMT = "DD-MMM"
TIME_FMT = "HH:MM"


def apply_header(ws, headers):
    """Escribe los encabezados con formato de fila 1."""
    for col_idx, name in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=name)
        cell.fill   = HEADER_FILL
        cell.font   = HEADER_FONT
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def apply_data_cell(cell, value=None, fmt=None):
    """Aplica estilo base a una celda de datos."""
    if value is not None:
        cell.value = value
    cell.font   = DATA_FONT
    cell.border = THIN_BORDER
    cell.alignment = Alignment(vertical="center")
    if fmt:
        cell.number_format = fmt


def auto_width(ws, min_width=10):
    """Ajusta el ancho de cada columna al contenido máximo."""
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = max(max_len + 2, min_width)


# ---------------------------------------------------------------------------
# Hoja 1 – ERU (Exactitud de Registro por Ubicación)
# ---------------------------------------------------------------------------
ERU_HEADERS = [
    "Fecha",                  # A  1
    "Centro",                 # B  2
    "Almacén",                # C  3
    "Zona",                   # D  4
    "Pasillo",                # E  5
    "Nivel",                  # F  6
    "Deno Alm",               # G  7
    "Ubicaciones Totales",    # H  8
    "Ubicaciones Exactas",    # I  9
    "Responsable",            # J  10
    "Dif UN",                 # K  11  =H-I
    "ERU %",                  # L  12  =I/H
    "ABS UN",                 # M  13  =ABS(K)
    "Dif Positivo",           # N  14  =IF(K>0,K,0)
    "Dif negativo",           # O  15  =IF(K<0,K,0)
    "Motivo Discrepancia",    # P  16
    "Tipo Conteo",            # Q  17
    "Estado",                 # R  18
    "Último Conteo",          # S  19
    "Observaciones",          # T  20
]

# (fecha_str, centro, almacen, zona, pasillo, nivel, deno_alm,
#  ub_totales, ub_exactas, responsable,
#  motivo, tipo_conteo, estado, ultimo_conteo, observaciones)
ERU_DATA = [
    # Semana 30-Nov (6 filas)
    ("30-Nov", 1002, "L041", "A", "A1", "1-4", "PT Colchones Caj", 245, 243, "Juan Pérez",
     "Mal picking", "Cíclico", "Monitorear", "15-Oct", "Reconteo programado"),
    ("30-Nov", 1002, "L041", "A", "A2", "1-4", "PT Colchones Caj", 238, 235, "María López",
     "Error sistema", "Cíclico", "Monitorear", "15-Oct", "Ajustado"),
    ("30-Nov", 1002, "L041", "B", "B1", "1-3", "PT Colchones Caj", 212, 208, "Carlos Ruiz",
     "Mala recepción", "Cíclico", "Monitorear", "16-Oct", "Pendiente revisión"),
    ("30-Nov", 1002, "L046", "B", "B2", "1-3", "PT SAC",            228, 222, "Ana Torres",
     "Mal picking", "Cíclico", "Monitorear", "16-Oct", "Requiere seguimiento"),
    ("30-Nov", 1002, "L099", "C", "C1", "1-2", "Exhibicion",        156, 151, "Pedro Sánchez",
     "Daño no registrado", "General", "Requiere acción", "17-Oct", "Urgente"),
    ("30-Nov", 1002, "L099", "C", "C2", "1-2", "Exhibicion",        152, 145, "Luis García",
     "Mal picking", "General", "Requiere acción", "17-Oct", "Crítico"),
    # Semana 23-Nov (2 filas)
    ("23-Nov", 1002, "L041", "A", "A1", "1-4", "PT Colchones Caj", 245, 242, "Juan Pérez",
     "Mal picking", "Cíclico", "Monitorear", "15-Oct", "Semana 3"),
    ("23-Nov", 1002, "L041", "B", "B1", "1-3", "PT Colchones Caj", 212, 207, "Carlos Ruiz",
     "Error sistema", "Cíclico", "Monitorear", "16-Oct", "Semana 3"),
    # Semana 16-Nov (2 filas)
    ("16-Nov", 1002, "L041", "A", "A1", "1-4", "PT Colchones Caj", 245, 241, "Juan Pérez",
     "Mala recepción", "Cíclico", "Monitorear", "15-Oct", "Semana 2"),
    ("16-Nov", 1002, "L046", "B", "B2", "1-3", "PT SAC",            228, 220, "Ana Torres",
     "Mal picking", "Cíclico", "Requiere acción", "16-Oct", "Semana 2"),
    # Semana 09-Nov (2 filas)
    ("09-Nov", 1002, "L041", "A", "A1", "1-4", "PT Colchones Caj", 245, 240, "Juan Pérez",
     "Mal picking", "Cíclico", "Monitorear", "15-Oct", "Semana 1"),
    ("09-Nov", 1002, "L099", "C", "C1", "1-2", "Exhibicion",        156, 148, "Pedro Sánchez",
     "Daño no registrado", "General", "Requiere acción", "17-Oct", "Semana 1"),
]


def build_eru_sheet(ws):
    ws.title = "ERU"
    ws.freeze_panes = "A2"

    apply_header(ws, ERU_HEADERS)

    for row_idx, row in enumerate(ERU_DATA, start=2):
        (fecha, centro, almacen, zona, pasillo, nivel, deno_alm,
         ub_tot, ub_exact, responsable,
         motivo, tipo_conteo, estado, ultimo_conteo, obs) = row

        # Columnas estáticas
        apply_data_cell(ws.cell(row=row_idx, column=1),  fecha,        DATE_FMT)
        apply_data_cell(ws.cell(row=row_idx, column=2),  centro)
        apply_data_cell(ws.cell(row=row_idx, column=3),  almacen)
        apply_data_cell(ws.cell(row=row_idx, column=4),  zona)
        apply_data_cell(ws.cell(row=row_idx, column=5),  pasillo)
        apply_data_cell(ws.cell(row=row_idx, column=6),  nivel)
        apply_data_cell(ws.cell(row=row_idx, column=7),  deno_alm)
        apply_data_cell(ws.cell(row=row_idx, column=8),  ub_tot)
        apply_data_cell(ws.cell(row=row_idx, column=9),  ub_exact)
        apply_data_cell(ws.cell(row=row_idx, column=10), responsable)

        # Columnas con fórmulas
        r = row_idx
        apply_data_cell(ws.cell(row=r, column=11), f"=H{r}-I{r}")           # Dif UN
        apply_data_cell(ws.cell(row=r, column=12), f"=I{r}/H{r}", PCT_FMT)  # ERU %
        apply_data_cell(ws.cell(row=r, column=13), f"=ABS(K{r})")           # ABS UN
        apply_data_cell(ws.cell(row=r, column=14), f"=IF(K{r}>0,K{r},0)")   # Dif Positivo
        apply_data_cell(ws.cell(row=r, column=15), f"=IF(K{r}<0,K{r},0)")   # Dif negativo

        # Columnas estáticas finales
        apply_data_cell(ws.cell(row=r, column=16), motivo)
        apply_data_cell(ws.cell(row=r, column=17), tipo_conteo)
        apply_data_cell(ws.cell(row=r, column=18), estado)
        apply_data_cell(ws.cell(row=r, column=19), ultimo_conteo, DATE_FMT)
        apply_data_cell(ws.cell(row=r, column=20), obs)

    auto_width(ws)


# ---------------------------------------------------------------------------
# Hoja 2 – Picking (Cumplimiento de Picking)
# ---------------------------------------------------------------------------
PICKING_HEADERS = [
    "Fecha",                      # A  1
    "Centro",                     # B  2
    "Almacén",                    # C  3
    "Deno Alm",                   # D  4
    "ID Orden",                   # E  5
    "Material",                   # F  6
    "Texto breve de material",    # G  7
    "UM",                         # H  8
    "Operador",                   # I  9
    "Zona",                       # J  10
    "Hora Inicio",                # K  11
    "Hora Fin",                   # L  12
    "Artículos Solicitados",      # M  13
    "Artículos Pickeados",        # N  14
    "Errores",                    # O  15
    "Tipo Error",                 # P  16
    "Dif UN",                     # Q  17  =N-M
    "ABS UN",                     # R  18  =ABS(Q)
    "Precisión %",                # S  19  =(M-O)/M
    "Tiempo Min",                 # T  20  =(L-K)*1440
    "Método",                     # U  21
    "Turno",                      # V  22
]

# (fecha, centro, almacen, deno_alm, id_orden, material, texto_breve, um,
#  operador, zona, hora_inicio, hora_fin,
#  art_sol, art_pick, errores, tipo_error, metodo, turno)
PICKING_DATA = [
    ("30-Nov", 1002, "L041", "PT Colchones Caj", "PICK-4567", "2111023701",
     "COLCHON RESORTE TERRA COTTON CUNA",             "UN", "Carlos R.", "A-12",
     "06:15", "06:28", 24, 24, 0, "Ninguno",                    "Automático", "Mañana"),
    ("30-Nov", 1002, "L041", "PT Colchones Caj", "PICK-4568", "2112020301",
     "COLCHON RESORTE FUTUREPEDIC 1 PLAZA",           "UN", "María L.",  "B-05",
     "08:00", "08:12", 18, 18, 0, "Ninguno",                    "Automático", "Mañana"),
    ("30-Nov", 1002, "L046", "PT SAC",            "PICK-4569", "2112020601",
     "COLCHON RESORTE 5 ESTRELLAS 1 PLAZA",           "UN", "José M.",   "C-08",
     "08:30", "08:48", 32, 31, 1, "Producto equivocado",        "Automático", "Mañana"),
    ("30-Nov", 1002, "L041", "PT Colchones Caj", "PICK-4570", "2114020301",
     "COLCHON RESORTE FUTUREPEDIC 1.5 PLAZA",         "UN", "Ana P.",    "A-03",
     "10:00", "10:14", 20, 20, 0, "Ninguno",                    "Automático", "Mañana"),
    ("30-Nov", 1002, "L041", "PT Colchones Caj", "PICK-4571", "2114021301",
     "COLCHON RESORTE ANTARES 1.5 PLAZAS",            "UN", "Carlos R.", "B-07",
     "10:30", "10:45", 28, 27, 1, "Cantidad incorrecta",        "Manual",     "Mañana"),
    ("30-Nov", 1002, "L099", "Exhibicion",         "PICK-4572", "2114020601",
     "COLCHON RESORTE 5 ESTRELLAS 1.5 PLAZAS",        "UN", "María L.",  "A-09",
     "10:45", "10:53", 15, 15, 0, "Ninguno",                    "Automático", "Mañana"),
    ("30-Nov", 1002, "L041", "PT Colchones Caj", "PICK-4573", "2112021301",
     "COLCHON RESORTE ANTARES 1 PLAZA",               "UN", "José M.",   "D-02",
     "12:00", "12:18", 35, 34, 1, "Ubicación incorrecta",       "Automático", "Tarde"),
    ("30-Nov", 1002, "L046", "PT SAC",            "PICK-4574", "2112021901",
     "COLCHON RESORTE ORION 1 PLAZA",                 "UN", "Luis G.",   "C-04",
     "12:30", "12:42", 22, 22, 0, "Ninguno",                    "Manual",     "Tarde"),
    ("30-Nov", 1002, "L041", "PT Colchones Caj", "PICK-4575", "2112021902",
     "COLCHON RESORTE ORION BLACK 1 PLAZA",           "UN", "Ana P.",    "A-15",
     "14:00", "14:11", 19, 19, 0, "Ninguno",                    "Automático", "Tarde"),
    ("30-Nov", 1002, "L041", "PT Colchones Caj", "PICK-4576", "2112022401",
     "COLCHON RESORTE ACQUA 1 PLAZA",                 "UN", "Carlos R.", "B-03",
     "14:30", "14:46", 26, 25, 1, "Producto equivocado",        "Automático", "Tarde"),
    ("30-Nov", 1002, "L099", "Exhibicion",         "PICK-4577", "2112050401",
     "COLCHON RESORTE CHICAGO 1 PLAZA",               "UN", "María L.",  "C-11",
     "16:00", "16:09", 12, 12, 0, "Ninguno",                    "Automático", "Tarde"),
    ("30-Nov", 1002, "L041", "PT Colchones Caj", "PICK-4578", "2114020501",
     "COLCHON RESORTE 4 ESTRELLAS 1.5 PLAZAS",        "UN", "José M.",   "D-06",
     "16:30", "16:48", 30, 29, 1, "Cantidad incorrecta",        "Automático", "Tarde"),
    ("30-Nov", 1002, "L046", "PT SAC",            "PICK-4579", "2114021501",
     "COLCHON RESORTE ACTIBIO 1.5 PLZ",               "UN", "Luis G.",   "A-08",
     "18:00", "18:14", 25, 25, 0, "Ninguno",                    "Manual",     "Noche"),
    ("30-Nov", 1002, "L041", "PT Colchones Caj", "PICK-4580", "2111023701",
     "COLCHON RESORTE TERRA COTTON CUNA",             "UN", "Ana P.",    "B-09",
     "18:30", "18:41", 16, 16, 0, "Ninguno",                    "Automático", "Noche"),
    ("30-Nov", 1002, "L041", "PT Colchones Caj", "PICK-4581", "2112020301",
     "COLCHON RESORTE FUTUREPEDIC 1 PLAZA",           "UN", "Carlos R.", "C-02",
     "20:00", "20:12", 20, 20, 0, "Ninguno",                    "Automático", "Noche"),
    ("30-Nov", 1002, "L099", "Exhibicion",         "PICK-4582", "2114020301",
     "COLCHON RESORTE FUTUREPEDIC 1.5 PLAZA",         "UN", "María L.",  "D-01",
     "20:30", "20:45", 28, 27, 1, "Ubicación incorrecta",       "Automático", "Noche"),
]


def time_str_to_fraction(time_str):
    """Convierte 'HH:MM' a fracción de día para Excel."""
    h, m = map(int, time_str.split(":"))
    return (h * 60 + m) / 1440


def build_picking_sheet(ws):
    ws.title = "Picking"
    ws.freeze_panes = "A2"

    apply_header(ws, PICKING_HEADERS)

    for row_idx, row in enumerate(PICKING_DATA, start=2):
        (fecha, centro, almacen, deno_alm, id_orden, material, texto_breve, um,
         operador, zona, hora_inicio, hora_fin,
         art_sol, art_pick, errores, tipo_error, metodo, turno) = row

        r = row_idx
        hora_ini_val = time_str_to_fraction(hora_inicio)
        hora_fin_val = time_str_to_fraction(hora_fin)

        apply_data_cell(ws.cell(row=r, column=1),  fecha,        DATE_FMT)
        apply_data_cell(ws.cell(row=r, column=2),  centro)
        apply_data_cell(ws.cell(row=r, column=3),  almacen)
        apply_data_cell(ws.cell(row=r, column=4),  deno_alm)
        apply_data_cell(ws.cell(row=r, column=5),  id_orden)
        apply_data_cell(ws.cell(row=r, column=6),  material)
        apply_data_cell(ws.cell(row=r, column=7),  texto_breve)
        apply_data_cell(ws.cell(row=r, column=8),  um)
        apply_data_cell(ws.cell(row=r, column=9),  operador)
        apply_data_cell(ws.cell(row=r, column=10), zona)
        apply_data_cell(ws.cell(row=r, column=11), hora_ini_val, TIME_FMT)
        apply_data_cell(ws.cell(row=r, column=12), hora_fin_val, TIME_FMT)
        apply_data_cell(ws.cell(row=r, column=13), art_sol)
        apply_data_cell(ws.cell(row=r, column=14), art_pick)
        apply_data_cell(ws.cell(row=r, column=15), errores)
        apply_data_cell(ws.cell(row=r, column=16), tipo_error)

        # Fórmulas
        apply_data_cell(ws.cell(row=r, column=17), f"=N{r}-M{r}")           # Dif UN
        apply_data_cell(ws.cell(row=r, column=18), f"=ABS(Q{r})")           # ABS UN
        apply_data_cell(ws.cell(row=r, column=19), f"=(M{r}-O{r})/M{r}", PCT_FMT)  # Precisión %
        apply_data_cell(ws.cell(row=r, column=20), f"=(L{r}-K{r})*1440")   # Tiempo Min

        apply_data_cell(ws.cell(row=r, column=21), metodo)
        apply_data_cell(ws.cell(row=r, column=22), turno)

    auto_width(ws)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    wb = openpyxl.Workbook()

    # Eliminar hoja por defecto
    del wb[wb.sheetnames[0]]

    ws_eru = wb.create_sheet("ERU")
    build_eru_sheet(ws_eru)

    ws_pick = wb.create_sheet("Picking")
    build_picking_sheet(ws_pick)

    output_path = "LogiTrack_Pro_ERU_Picking.xlsx"
    wb.save(output_path)
    print(f"Archivo generado: {output_path}")


if __name__ == "__main__":
    main()
