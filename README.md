# Bot de precios — Proveeduría Piaf

Bot en Python que recorre el catálogo web de un proveedor, arma un Excel con todos los
productos y sus precios, y lo manda por correo **automáticamente**. Corre solo, todas las
semanas, sin que nadie lo ejecute.

Nació de un problema concreto: alguien del área de compras entraba a la web del proveedor,
copiaba los precios a mano y armaba la planilla. Entre 2 y 3 horas cada vez.

## Cómo funciona

```
  systemd timer / GitHub Actions
              │
              ▼
      Playwright abre el catálogo
              │
              ▼
   Recorre las categorías, página por página
              │
              ▼
    Extrae nombre y precio de cada producto
     (si hay oferta, toma el precio rebajado)
              │
              ▼
      pandas + openpyxl → Excel
              │
              ▼
        SMTP → correo con el adjunto
```

## Detalles que importan

- **Precios en oferta.** En una tienda WooCommerce el precio tachado va en `<del>` y el
  vigente en `<ins>`. Si se toma el primer precio que aparece en el DOM, se termina
  registrando el precio viejo. El scraper busca primero dentro de `<ins>` y solo si no
  existe cae al selector general.
- **Sin duplicados.** Se lleva un set de productos ya vistos, porque la paginación a veces
  repite artículos entre páginas.
- **Tolerante a fallos.** Cada extracción tiene su `timeout` y su `try/except`: si un
  producto no se puede leer, queda como `"No encontrado"` y el bot sigue. Un ítem roto no
  tumba la corrida entera.
- **Credenciales fuera del código.** Usuario y contraseña del correo salen de variables de
  entorno (`os.environ`), nunca del repositorio. En GitHub Actions vienen de
  *repository secrets*; en el servidor, de un archivo `.env` con permisos restringidos.

## Ejecución

```bash
python -m venv .venv
.venv/Scripts/activate          # Linux/Mac: source .venv/bin/activate
pip install -r requirements.txt
playwright install chromium
```

Definir las variables de entorno y correrlo:

```bash
python bot_piaf_IE.py
```

| Variable | Para qué |
|---|---|
| `MAIL_REMITENTE` | Casilla desde la que se envía |
| `MAIL_PASSWORD` | Contraseña de aplicación (no la del correo) |
| `MAIL_DESTINATARIO` | Quién recibe el Excel |

## Automatización

Hay dos formas de dejarlo corriendo solo, y las dos están en uso:

- **GitHub Actions** — [`.github/workflows/piaf_bot.yml`](.github/workflows/piaf_bot.yml),
  con `cron` los lunes a las 06:00 de Argentina y ejecución manual desde la pestaña Actions.
- **VM de Google Cloud (Compute Engine)** — con un `systemd timer` diario, entorno virtual
  aislado y Chromium ya instalado en el sistema.

## Stack

`Python` · `Playwright` · `pandas` · `openpyxl` · `smtplib` · `GitHub Actions` ·
`Google Cloud Compute Engine` · `systemd`

---

Proyecto hermano: [casachina-bot](https://github.com/Zay016/casachina-bot), el mismo
problema resuelto contra una tienda Tiendanube.

Hecho por [Zaylene Gascón](https://github.com/Zay016).
