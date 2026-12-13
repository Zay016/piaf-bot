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
   ¿Leyó una cantidad razonable de productos?
        │                         │
        sí                        no
        ▼                         ▼
  openpyxl → Excel        mail de aviso "revisar"
        │
        ▼
  SMTP → correo con el adjunto
```

## Detalles que importan

- **Precios en oferta.** En una tienda WooCommerce el precio tachado va en `<del>` y el
  vigente en `<ins>`. Si se toma el primer precio que aparece en el DOM, se termina
  registrando el precio viejo. El scraper busca primero dentro de `<ins>` y solo si no
  existe cae al selector general.
- **Precios como número.** La web muestra `$ 12.345,67`. El bot lo convierte a `12345.67`
  y lo guarda como número en el Excel, así compras puede ordenar, sumar o comparar sin
  limpiar nada a mano. Si un precio no se puede leer, queda el texto original.
- **Sin duplicados.** Se lleva un set de productos ya vistos, porque la paginación a veces
  repite artículos entre páginas.
- **Tolerante a fallos.** Cada página se reintenta hasta 3 veces y cada extracción tiene su
  `timeout`: un producto roto no tumba la corrida entera.
- **No manda listas incompletas.** Si la web cambió o estaba caída y se leen muy pocos
  productos, no se envía el Excel: llega un mail de aviso para revisarlo.
- **Credenciales fuera del código.** Usuario y contraseña del correo salen de variables de
  entorno, nunca del repositorio. En GitHub Actions vienen de *repository secrets*; en el
  servidor, de un archivo `.env` con permisos restringidos.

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

Para probarlo sin mandar el correo:

```bash
python bot_piaf_IE.py --sin-mail
```

| Variable | Para qué |
|---|---|
| `MAIL_REMITENTE` | Casilla desde la que se envía |
| `MAIL_PASSWORD` | Contraseña de aplicación (no la del correo) |
| `MAIL_DESTINATARIO` | Quién recibe el Excel |
| `CARPETA_SALIDA` | Opcional. Dónde se guarda el Excel (por defecto `salidas/`) |

## Tests

```bash
pip install -r requirements-dev.txt
pytest
```

Cubren la conversión de precios y el armado del Excel. No necesitan navegador ni internet.

## Automatización

Hay dos formas de dejarlo corriendo solo, y las dos están en uso:

- **GitHub Actions**: [`.github/workflows/piaf_bot.yml`](.github/workflows/piaf_bot.yml),
  con `cron` los lunes a las 06:00 de Argentina y ejecución manual desde la pestaña Actions.
  Antes de scrapear corre los tests, y el Excel queda guardado 30 días como *artifact*.
- **VM de Google Cloud (Compute Engine)**: con un `systemd timer` diario, entorno virtual
  aislado y Chromium ya instalado en el sistema.

## Stack

`Python` · `Playwright` · `openpyxl` · `smtplib` · `pytest` · `GitHub Actions` ·
`Google Cloud Compute Engine` · `systemd`

---

Proyecto hermano: [casachina-bot](https://github.com/Zay016/casachina-bot), el mismo
problema resuelto contra una tienda Tiendanube.

Hecho por [Zaylene Gascón](https://github.com/Zay016).
