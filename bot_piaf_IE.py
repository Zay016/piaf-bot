"""Bot de precios de Proveeduria Piaf.

Recorre las categorias del catalogo (WooCommerce), arma un Excel con producto,
categoria y precio, y lo manda por correo. Pensado para correr solo: GitHub
Actions los lunes y un systemd timer en la VM de Google Cloud.
"""

import logging
import os
import re
import smtplib
import sys
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

CATEGORIAS = {
    "Carnes": "https://www.proveeduriapiaf.com.ar/categoria/carnes/",
    "Embutidos y rebozados": "https://www.proveeduriapiaf.com.ar/categoria/embutidos-rebozados/",
}

MAX_PAGINAS = 50
REINTENTOS = 3
ZONA = ZoneInfo("America/Argentina/Buenos_Aires")
CARPETA_SALIDA = Path(os.environ.get("CARPETA_SALIDA", "salidas"))

# Si se leen menos productos que esto, la web cambio o esta caida.
# En ese caso no se manda la lista (estaria incompleta), se manda un aviso.
MINIMO_PRODUCTOS = 20

log = logging.getLogger("piaf")


def parsear_precio(texto):
    """'$ 12.345,67' -> 12345.67. Devuelve None si no se puede leer."""
    if not texto:
        return None
    limpio = re.sub(r"[^\d.,]", "", texto)
    if not limpio:
        return None
    # Formato argentino: el punto separa miles y la coma los decimales
    limpio = limpio.replace(".", "").replace(",", ".")
    try:
        return round(float(limpio), 2)
    except ValueError:
        return None


def extraer_precio(item):
    # Con oferta, el precio vigente esta en <ins> y el viejo (tachado) en <del>.
    # Si se toma el primero del DOM se termina registrando el precio viejo.
    selectores = [
        "ins .woocommerce-Price-amount bdi",
        ".woocommerce-Price-amount bdi",
        ".woocommerce-Price-amount",
    ]
    for selector in selectores:
        loc = item.locator(selector)
        if loc.count() == 0:
            continue
        try:
            return loc.first.text_content(timeout=2000).strip()
        except Exception:
            continue
    return None


def abrir(page, url):
    """page.goto con reintentos. Devuelve la respuesta o None."""
    for intento in range(1, REINTENTOS + 1):
        try:
            return page.goto(url, timeout=60000)
        except Exception as e:
            log.warning("No cargo %s (intento %d/%d): %s", url, intento, REINTENTOS, e)
            page.wait_for_timeout(3000 * intento)
    return None


def scrape_categoria(page, categoria, url_categoria, vistos, resultados):
    for num_pagina in range(1, MAX_PAGINAS + 1):
        url = url_categoria if num_pagina == 1 else f"{url_categoria}page/{num_pagina}/"
        log.info("%s - pagina %d", categoria, num_pagina)

        response = abrir(page, url)
        if response is None:
            break
        if response.status == 404:
            break
        page.wait_for_timeout(2500)

        # A veces aparece un popup que tapa la grilla
        try:
            page.keyboard.press("Escape")
        except Exception:
            pass

        items = page.locator("div.product-grid-item")
        count = items.count()
        if count == 0:
            break

        nuevos = 0
        for i in range(count):
            item = items.nth(i)
            try:
                nombre = item.locator("h3.product-title a").text_content(timeout=3000).strip()
            except Exception:
                continue
            # La paginacion a veces repite productos entre paginas
            if not nombre or nombre in vistos:
                continue
            vistos.add(nombre)

            texto = extraer_precio(item)
            resultados.append({
                "producto": nombre,
                "categoria": categoria,
                "precio": parsear_precio(texto),
                "precio_texto": texto or "No encontrado",
            })
            nuevos += 1

        log.info("   %d productos nuevos", nuevos)
        if nuevos == 0:
            break


def scrape_piaf():
    from playwright.sync_api import sync_playwright

    resultados = []
    vistos = set()
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()
        for categoria, url in CATEGORIAS.items():
            scrape_categoria(page, categoria, url, vistos, resultados)
        browser.close()
    return resultados


def armar_excel(productos, ahora, carpeta=CARPETA_SALIDA):
    carpeta.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Precios"

    ws["A1"] = "Proveedor"
    ws["B1"] = "Proveeduria Piaf"
    ws["A2"] = "Fecha vigente"
    ws["B2"] = ahora.strftime("%Y-%m-%d")
    ws["A1"].font = ws["A2"].font = Font(bold=True)

    encabezado = ["Producto", "Categoria", "Precio"]
    for col, titulo in enumerate(encabezado, start=1):
        celda = ws.cell(row=3, column=col, value=titulo)
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor="305496")

    for fila, prod in enumerate(productos, start=4):
        ws.cell(row=fila, column=1, value=prod["producto"])
        ws.cell(row=fila, column=2, value=prod["categoria"])
        # Si el precio se pudo leer va como numero, para poder hacer cuentas en el Excel
        if prod["precio"] is not None:
            ws.cell(row=fila, column=3, value=prod["precio"]).number_format = '"$" #,##0.00'
        else:
            ws.cell(row=fila, column=3, value=prod["precio_texto"])

    ws.column_dimensions["A"].width = 55
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 14
    ws.freeze_panes = "A4"

    archivo = carpeta / f"Piaf V {ahora.strftime('%Y-%m-%d')}.xlsx"
    wb.save(archivo)
    return archivo


def enviar_mail(asunto, cuerpo, adjunto=None):
    remitente = os.environ["MAIL_REMITENTE"]
    password = os.environ["MAIL_PASSWORD"]
    destinatario = os.environ["MAIL_DESTINATARIO"]

    msg = EmailMessage()
    msg["Subject"] = asunto
    msg["From"] = remitente
    msg["To"] = destinatario
    msg.set_content(cuerpo)

    if adjunto:
        msg.add_attachment(
            adjunto.read_bytes(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=adjunto.name,
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(remitente, password)
        smtp.send_message(msg)
    log.info("Mail enviado a %s", destinatario)


def main():
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(message)s", datefmt="%H:%M:%S")
    ahora = datetime.now(ZONA)
    sin_mail = "--sin-mail" in sys.argv

    productos = scrape_piaf()
    sin_precio = sum(1 for p in productos if p["precio"] is None)
    log.info("Total: %d productos (%d sin precio)", len(productos), sin_precio)

    if len(productos) < MINIMO_PRODUCTOS:
        aviso = (
            f"El bot de Piaf leyo solo {len(productos)} productos, asi que no mando la lista.\n"
            "Probablemente cambio la web o estaba caida. Hay que revisarlo."
        )
        log.error(aviso)
        if not sin_mail:
            enviar_mail(f"[Revisar] Bot Piaf - {ahora:%Y-%m-%d}", aviso)
        return 1

    archivo = armar_excel(productos, ahora)
    log.info("Archivo generado: %s", archivo)

    if not sin_mail:
        enviar_mail(
            f"Precios Piaf - {ahora:%Y-%m-%d}",
            "Adjunto el listado de precios de Proveeduria Piaf.\n\n"
            f"Fecha: {ahora:%Y-%m-%d %H:%M}\n"
            f"Productos: {len(productos)}\n"
            f"Sin precio: {sin_precio}\n",
            archivo,
        )
    return 0


if __name__ == "__main__":
    sys.exit(main())
