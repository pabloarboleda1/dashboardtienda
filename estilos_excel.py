"""Estilo común de las celdas en los Excel que genera la app."""

from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


# Colores para el Excel exportado (mismo espíritu que la planilla original del usuario)
XL_COLOR_HEADER = "2F4F8F"
XL_COLOR_SUBTOTAL = "D9E1F2"
XL_COLOR_OK = "C6EFCE"
XL_COLOR_ALERT = "FFEB9C"
XL_FUENTE = "Arial"


def hs(cell, color=XL_COLOR_HEADER):
    cell.font = Font(name=XL_FUENTE, bold=True, color="FFFFFF", size=10)
    cell.fill = PatternFill("solid", start_color=color, end_color=color)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    borde(cell)


def ss(cell):
    cell.font = Font(name=XL_FUENTE, bold=True, size=10)
    cell.fill = PatternFill("solid", start_color=XL_COLOR_SUBTOTAL, end_color=XL_COLOR_SUBTOTAL)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    borde(cell)


def ds(cell, bg=None, bold=False):
    cell.font = Font(name=XL_FUENTE, bold=bold, size=10)
    if bg:
        cell.fill = PatternFill("solid", start_color=bg, end_color=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    borde(cell)


def borde(cell):
    thin = Side(style="thin", color="BFBFBF")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
