from datetime import datetime

from openpyxl import load_workbook

from bot_piaf_IE import armar_excel, parsear_precio


def test_precio_con_miles_y_decimales():
    assert parsear_precio("$ 12.345,67") == 12345.67


def test_precio_sin_decimales():
    assert parsear_precio("$8.900") == 8900.0


def test_precio_con_espacio_duro():
    assert parsear_precio("$\xa01.250,50") == 1250.5


def test_precio_vacio_o_raro():
    assert parsear_precio(None) is None
    assert parsear_precio("") is None
    assert parsear_precio("Consultar") is None


def test_excel_guarda_precio_como_numero(tmp_path):
    productos = [
        {"producto": "Bife de chorizo x kg", "categoria": "Carnes",
         "precio": 15999.0, "precio_texto": "$15.999,00"},
        {"producto": "Milanesa de soja", "categoria": "Embutidos y rebozados",
         "precio": None, "precio_texto": "No encontrado"},
    ]
    archivo = armar_excel(productos, datetime(2026, 12, 7, 6, 0), carpeta=tmp_path)

    ws = load_workbook(archivo).active
    assert archivo.name == "Piaf V 2026-12-07.xlsx"
    assert ws["A4"].value == "Bife de chorizo x kg"
    assert ws["C4"].value == 15999.0
    assert ws["C5"].value == "No encontrado"
