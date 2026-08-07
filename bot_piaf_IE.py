import pandas as pd
from openpyxl import Workbook
from datetime import datetime
from playwright.sync_api import sync_playwright

URL = "https://www.proveeduriapiaf.com.ar/categoria/carnes/"
MAX_PAGINAS = 50


def extraer_precio(item):
    # Si hay oferta, el precio rebajado (rojo) esta dentro de <ins>; el tachado dentro de <del>.
    ins_loc = item.locator("ins .woocommerce-Price-amount bdi")
    if ins_loc.count() > 0:
        try:
            return ins_loc.first.text_content(timeout=2000).strip()
        except Exception:
            pass
    # Sin oferta: tomar cualquier precio (no hay <del> que confunda).
    try:
        return item.locator(".woocommerce-Price-amount bdi").first.text_content(timeout=2000).strip()
    except Exception:
        try:
            return item.locator(".woocommerce-Price-amount").first.text_content(timeout=2000).strip()
        except Exception:
            return "No encontrado"


def scrape_piaf():
    resultados = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()

        for num_pagina in range(1, MAX_PAGINAS + 1):
            url = URL if num_pagina == 1 else f"{URL}page/{num_pagina}/"
            print(f"\n--- Pagina {num_pagina}: {url}")

            response = page.goto(url, timeout=60000)
            if response and response.status == 404:
                print("   404, fin de paginacion")
                break
            page.wait_for_timeout(2500)

            # a veces sale un popup que tapa todo
            try:
                page.keyboard.press("Escape")
                page.wait_for_timeout(300)
            except Exception:
                pass

            items = page.locator("div.product-grid-item")
            count = items.count()
            print(f"   {count} productos encontrados")
            if count == 0:
                break

            for i in range(count):
                item = items.nth(i)
                try:
                    nombre = item.locator("h3.product-title a").text_content(timeout=3000).strip()
                except Exception:
                    nombre = ""
                precio = extraer_precio(item)
                if nombre:
                    resultados.append({"Producto": nombre, "Precio": precio})
                    print(f"   {nombre} | {precio}")

        browser.close()
    return pd.DataFrame(resultados)


if __name__ == "__main__":
    df_resultados = scrape_piaf()

    wb = Workbook()
    ws = wb.active
    ws["A1"] = "Proveedor"
    ws["B1"] = "Proveeduria Piaf"
    ws["A2"] = "Fecha vigente"
    ws["B2"] = datetime.now().strftime("%Y-%m-%d")

    # Encabezados de datos en fila 3
    ws["A3"] = "Producto"
    ws["B3"] = "Precio"

    # Escribir datos desde fila 4
    for idx, row in df_resultados.iterrows():
        ws[f"A{idx + 4}"] = row["Producto"]
        ws[f"B{idx + 4}"] = row["Precio"]

    nombre_archivo = f"Piaf V {datetime.now().strftime('%Y-%m-%d')}.xlsx"
    wb.save(nombre_archivo)
    print(f"\nArchivo generado: {nombre_archivo} ({len(df_resultados)} productos)")
