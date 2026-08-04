from playwright.sync_api import sync_playwright

URL = "https://www.proveeduriapiaf.com.ar/categoria/carnes/"


def scrape_piaf():
    resultados = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page()
        page.goto(URL, timeout=60000)
        page.wait_for_timeout(2500)

        items = page.locator("div.product-grid-item")
        count = items.count()
        print(f"{count} productos encontrados")

        for i in range(count):
            item = items.nth(i)
            nombre = item.locator("h3.product-title a").text_content().strip()
            precio = item.locator(".woocommerce-Price-amount").first.text_content().strip()
            resultados.append({"Producto": nombre, "Precio": precio})
            print(f"{nombre} | {precio}")

        browser.close()
    return resultados


if __name__ == "__main__":
    scrape_piaf()
