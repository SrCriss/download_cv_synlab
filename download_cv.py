import asyncio
import os
from playwright.async_api import async_playwright
from openpyxl import load_workbook
from datetime import datetime
from dotenv import load_dotenv

load_dotenv()

# 🔹 Configuración
URL_LOGIN = os.getenv("URL_LOGIN")
USUARIO = os.getenv("USUARIO")
PASSWORD = os.getenv("PASSWORD")
TIPO_DOC = os.getenv("TIPO_DOC")
RUTA_EXCEL = os.getenv("RUTA_EXCEL")
RUTA_DESCARGAS = os.getenv("RUTA_DESCARGAS")
COLUMNA_DOC = "A"
COLUMNA_ESTADO = "C"
FECHA_INICIO = "01/02/2025"

async def automatizar_descargas():
    wb = load_workbook(RUTA_EXCEL)
    ws = wb.active

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False)
        context = await browser.new_context(accept_downloads=True)
        page = await context.new_page()

        # 1️⃣ Login
        await page.goto(URL_LOGIN)
        await page.fill('input[name="usuario"]', USUARIO)
        await page.fill('input[name="clave"]', PASSWORD)
        await page.select_option('select[name="tipo_documento"]', TIPO_DOC)
        await page.check('#ch_poli_tart_datos')
        await page.click('#btn_ingreso')
        await page.wait_for_load_state("networkidle")

        # 2️⃣ Recorrer Excel
        for row in range(2, ws.max_row + 1):
            numero_doc = ws[f"{COLUMNA_DOC}{row}"].value
            if not numero_doc:
                continue

            print(f"\n📄 Procesando documento: {numero_doc}")

            try:
                # Buscar el documento
                await page.fill("#nit", str(numero_doc))
                # Quita readonly y establece la fecha
                await page.eval_on_selector(
                    "#fecha",
                    "el => { el.removeAttribute('readonly'); el.value = '01/02/2025'; }"
                )
                await page.click("#buscar")
                await page.wait_for_selector("#tabla tr", timeout=10000)

                filas_selector = "#tabla tbody tr td.details-control"
                filas_count = await page.locator(filas_selector).count()
                print(f"📄 Se encontraron {filas_count} filas desplegables para {numero_doc}")

                encontrado = False
                texto_buscar = "carga viral"

                for i in range(filas_count):
                    fila_a = page.locator(filas_selector).nth(i)
                    await fila_a.scroll_into_view_if_needed()
                    print(f"➡️ Intentando desplegar fila index {i} (1-based {i+1})...")
                    try:
                        await fila_a.click(force=True)
                    except Exception as e:
                        print(f"⚠️ Error al clickear fila {i+1}: {e}")
                        continue

                    fila_tr = fila_a.locator("xpath=ancestor::tr[1]")
                    expanded_tr = fila_tr.locator("xpath=following-sibling::tr[1]")

                    try:
                        await expanded_tr.locator("table").wait_for(state="visible", timeout=3000)
                    except Exception:
                        print(f"⚠️ No apareció subtabla para la fila index {i} (puede no tener detalle).")
                        continue

                    tabla_detalle = expanded_tr.locator("table")
                    xpath_busqueda = (
                        ".//td[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), "
                        f"'{texto_buscar.lower()}')]"
                    )
                    elementos_texto = tabla_detalle.locator(f"xpath={xpath_busqueda}")
                    count_text = await elementos_texto.count()

                    if count_text == 0:
                        snippet = (await tabla_detalle.inner_text())[:400].replace("\n", " ")
                        print(f"⏩ No encontró '{texto_buscar}' en fila index {i}. Snippet: {snippet}...")
                        continue

                    print(f"✅ '{texto_buscar}' encontrado en la subtabla de fila index {i} (coincidencias: {count_text})")

                    # ---- NUEVO: actuar sobre la SUBFILA específica ----
                    subfila = elementos_texto.nth(0).locator("xpath=ancestor::tr[1]")

                    boton_opciones_subfila = subfila.locator("button.dropdown-toggle").first
                    if await boton_opciones_subfila.count() == 0:
                        print("⚠️ No encontré el botón 'Opciones' en la subfila; sigo con la siguiente.")
                        continue

                    await boton_opciones_subfila.scroll_into_view_if_needed()
                    await boton_opciones_subfila.click()
                    await page.wait_for_timeout(600)

                    link_confidencial_subfila = subfila.locator("a#confidencial")
                    if await link_confidencial_subfila.count() == 0:
                        print("⚠️ a#confidencial no está en la subfila actual. Sigo con la siguiente subfila.")
                        continue

                    try:
                        await link_confidencial_subfila.scroll_into_view_if_needed()
                        await link_confidencial_subfila.click()
                        print("➡️ Click en a#confidencial (subfila específica) realizado.")
                    except Exception as e:
                        print(f"⚠️ Error al clickear a#confidencial en la subfila: {e}, intento forzado.")
                        try:
                            await link_confidencial_subfila.click(force=True)
                        except Exception as e2:
                            print(f"❌ Click forzado falló: {e2}. Continuo con la siguiente subfila.")
                            continue

                    # esperar modal
                    try:
                        await page.locator(".swal2-popup.swal2-show").wait_for(state="visible", timeout=5000)
                    except Exception:
                        print("⚠️ Modal no apareció a tiempo tras click en confidencial. Continúo.")
                        continue

                    boton_descarga = page.locator(".swal2-popup a.btn", has_text="Descargar").first
                    if await boton_descarga.count() == 0:
                        print("⚠️ No se encontró 'Descargar' en el modal; continúo.")
                        continue

                    async with context.expect_page() as nueva_pagina_info:
                        await boton_descarga.click()
                    nueva_pagina = await nueva_pagina_info.value

                    try:
                        async with nueva_pagina.expect_download() as download_info:
                            await nueva_pagina.wait_for_load_state("networkidle", timeout=30000)
                        download = await download_info.value
                    except Exception as e:
                        print(f"❌ No se detectó descarga en la nueva pestaña: {e}")
                        try: await nueva_pagina.close()
                        except: pass
                        continue

                    nombre_archivo = download.suggested_filename
                    ruta_final = f"{RUTA_DESCARGAS}/{nombre_archivo}"
                    await download.save_as(ruta_final)
                    print(f"📥 Archivo guardado en: {ruta_final}")

                    # marcar y guardar en Excel inmediatamente
                    ws[f"{COLUMNA_ESTADO}{row}"] = "OK"
                    wb.save(RUTA_EXCEL)
                    encontrado = True

                    # cerrar nueva pestaña y cerrar modal
                    await nueva_pagina.close()
                    modal_boton = page.locator("button.swal2-confirm.swal2-styled")
                    if await modal_boton.is_visible():
                        await modal_boton.click()
                    await page.wait_for_timeout(800)

                    # ya descargamos para este documento -> salir del for de subfilas
                    break

                # fin for subfilas
                if not encontrado:
                    print(f"❌ No se encontró la opción para el documento {numero_doc}")
                    ws[f"{COLUMNA_ESTADO}{row}"] = "NO ENCONTRADO"
                    wb.save(RUTA_EXCEL)

            except Exception as e:
                print(f"🚨 Error con el documento {numero_doc}: {e}")
                ws[f"{COLUMNA_ESTADO}{row}"] = "ERROR"
                wb.save(RUTA_EXCEL)

        # Cerrar navegador al final (descomentar si lo deseas)
        #await browser.close()

    print("\n✅ Proceso completado con actualización en Excel.")

if __name__ == "__main__":
    asyncio.run(automatizar_descargas())