# Accesorios Katalella — cómo funciona la plataforma

Revisado el 5 de diciembre de 2026 sobre el repositorio `dmg9207-dev/Katalella` (commit `b9c3e6a`).

## 1. Piezas

| Pieza | Dónde vive | Para qué sirve |
|---|---|---|
| Tienda web (`index.html`) | GitHub Pages: https://dmg9207-dev.github.io/Katalella/ | Catálogo, carrito y formulario de pedido. Es un único archivo HTML con CSS y JS dentro, sin compilar. |
| Fotos de productos (`img/prod/`) | Mismo repositorio | Se nombran `<id>-<nombre>.jpg` (ej. `o013-topos-virgen-milagrosa.jpg`). |
| Hoja de Google + Apps Script (`apps-script/Codigo.gs`) | Google Sheets / Apps Script, publicado como aplicación web | Es el “backend”: guarda productos, stock, pedidos, ajustes y visitas. |
| Avisos | CallMeBot (WhatsApp) y Gmail (MailApp) | Avisan de cada pedido nuevo. |
| Videos para redes (`videos/`) | GitHub Pages: `/Katalella/videos/` | Página con 20 videos, portadas y el texto para copiar en Instagram (`textos.json`). |
| Cola de Instagram (`ig/cola.json`, `ig/v/`) | Mismo repositorio | 48 publicaciones programadas del 11-nov al 18-dic-2026 (34 videos, 14 carruseles), publicadas con Windsor.ai (permisos en `.claude/settings.json`). |

El hosting es GitHub Pages (`.nojekyll`) y el backend es Google Apps Script. Cloudflare se usa para **Turnstile**, la verificación anti-bots del formulario de pedido (ver sección 7).

## 2. Flujo de un cliente

1. **Carga de la tienda.** El navegador pide `GET <API_URL>` (la URL `script.google.com/macros/s/.../exec` en `index.html`). La primera vez de cada sesión añade `?visita=1`, lo que suma 1 en la pestaña **Visitas**.
2. **`doGet`** lee la primera pestaña de la hoja y devuelve los productos con `mostrar ≠ NO`, **sin la columna costo**, más el valor de envío y el mínimo para envío gratis.
3. **Catálogo.** Categorías fijas en `CATS` (Oro laminado, Aretes, Candongas, Cadenas, Juegos, Anillos, Pulseras). Si una categoría tiene varios `tipo`, aparecen subcategorías. Etiquetas automáticas: *Agotado* (stock 0), *Últimas N* (stock ≤ 3), *Próximamente* (sin precio).
4. **Carrito.** Se guarda en `localStorage` (`katalella_cart`); no deja pasar del stock.
5. **Envío y pago.** Datos del cliente, departamento/ciudad, forma de pago (Nequi, Bre-B o contraentrega), si paga el envío aparte, y transportadora (Servientrega o Interrapidísimo).
6. **`doPost`** (con bloqueo para pedidos simultáneos):
   - normaliza el celular (quita `+57`, espacios y guiones);
   - si hay `turnstile_secret`, verifica con Cloudflare que quien compra es una persona;
   - rechaza más de 3 pedidos del mismo celular en 10 minutos;
   - une líneas repetidas del mismo producto y valida stock con los precios **de la hoja** (no confía en los del navegador);
   - descuenta la cantidad en la hoja;
   - crea una fila en **Pedidos** con el número siguiente al mayor existente (`KAT-0001`, `KAT-0002`…, no se repite aunque se borren filas), estado inicial *Pendiente de pago* o *Contraentrega · por enviar*, y la ganancia (`precio − costo`);
   - envía el aviso por WhatsApp (CallMeBot) y correo.
7. **Confirmación.** La tienda muestra el número de pedido, las instrucciones de pago y abre WhatsApp con el resumen del pedido para que el cliente lo envíe.

## 3. Reglas de negocio

| Regla | Valor | Dónde se cambia |
|---|---|---|
| Envío gratis desde | $60.000 | `ENVIO_GRATIS_DESDE` en `Codigo.gs` (la tienda lo toma de ahí) |
| Valor del envío | $18.000 | `VALOR_ENVIO` en `Codigo.gs` |
| Envío local gratis | El Carmen de Chucurí, Santander (cualquier valor) | `esLocal_` (servidor) y `esLocal` (tienda) |
| Datos de transferencia | Nequi / llave Bre-B y titular | `db.settings` en `index.html` |
| WhatsApp de contacto | `WA` y enlaces del pie en `index.html` | |

Cómo se reparte el cobro: con contraentrega se cobra todo al recibir; con transferencia se transfiere el subtotal más el envío, salvo que el cliente elija pagar el envío al recibir.

## 4. La hoja de Google

**Primera pestaña (productos)** — columnas reconocidas por nombre (no por posición):
`id`, `seccion`, `nombre`, `precio`, `cantidad`, `costo`, `mostrar` (`NO` la oculta), `frase`, `descripcion`, `fotos` (nombres separados por coma, o URLs completas), `tipo`, `material`.
Prefijos de id: `o…` oro laminado, `n…` y `c…` resto. El `material` (Oro laminado 18k, Covergold, Rodio) decide el texto de fabricación que se muestra.

**Pedidos** — una fila por pedido; el estado se cambia a mano (*Pagado · por enviar*, *Enviado*, *Entregado*).
**Ajustes** — `whatsapp_avisos`, `callmebot_apikey`, `correo_avisos`, `turnstile_sitekey`, `turnstile_secret`.
**Visitas** — visitas por día y total.

Funciones para ejecutar a mano en Apps Script: `prepararTienda` (crea pestañas, agrega las filas de Ajustes que falten y pide permisos), `probarAviso` (aviso de prueba), `actualizarCatalogo` (migración de noviembre; se puede repetir sin duplicar).

## 5. Tareas habituales

- **Agregar un producto:** subir la foto a `img/prod/` en el repositorio y añadir la fila en la hoja. No hace falta tocar el código.
- **Cambiar precio o stock:** editar la hoja; se ve al recargar la tienda.
- **Cambiar código de Apps Script:** después de guardar, publicar una *nueva versión* del despliegue existente (Implementar → Gestionar implementaciones → Editar) para que la URL no cambie. Si se crea un despliegue nuevo, hay que actualizar `API_URL` en `index.html`.
- **Publicar la tienda:** hacer push a la rama principal; GitHub Pages la actualiza en un par de minutos.

## 6. Estado al 5-dic-2026

237 productos visibles, todos con precio, foto existente y material; ninguno agotado, 2 con stock ≤ 3. La tienda en vivo es idéntica al repositorio y carga sin errores en consola ni imágenes rotas.

## 7. Cloudflare Turnstile (protección contra pedidos falsos)

La tienda y el Apps Script ya tienen el código. Queda **apagado** mientras las claves estén vacías, así que nada se rompe antes de configurarlo.

**Cómo activarlo (una sola vez):**
1. En el panel de Cloudflare → **Turnstile** → *Add widget*. Nombre: `Katalella`. Hostname: `dmg9207-dev.github.io`. Modo: *Managed*. Guardar.
2. Copiar la **Site Key** y la **Secret Key**.
3. En Apps Script, pegar el nuevo `Codigo.gs`, guardar y ejecutar `prepararTienda` (crea las filas `turnstile_sitekey` y `turnstile_secret` en **Ajustes**).
4. Pegar las dos claves en la columna *valor* de esas filas.
5. Publicar el Apps Script: Implementar → Gestionar implementaciones → Editar (lápiz) → Versión: *Nueva versión* → Implementar. (Así la URL no cambia.)

**Cómo funciona:** `doGet` entrega la Site Key a la tienda; la tienda carga el widget de Cloudflare en el paso “Envío y pago” (casi siempre invisible) y manda el token con el pedido; `doPost` lo verifica con `challenges.cloudflare.com/turnstile/v0/siteverify` usando la Secret Key. Para apagarlo, borrar las dos claves.

Si cambias el dominio de la tienda, agrega el nuevo hostname al widget en Cloudflare.
