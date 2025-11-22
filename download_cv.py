import asyncio
import os
from playwright.async_api import async_playwright
from openpyxl import load_workbook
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
COLUMNA_ESTADO = "B"


# ---------------------------------------------------------------------
# 🟦 FUNCIÓN: LOGIN ROBUSTO
# ---------------------------------------------------------------------
async def hacer_login(page):
    print("🔐 Realizando login...")

    await page.goto(URL_LOGIN)
    await page.wait_for_load_state("networkidle")

    await page.fill('input[name="usuario"]', USUARIO)
    await page.fill('input[name="clave"]', PASSWORD)
    await page.select_option('select[name="tipo_documento"]', TIPO_DOC)
    await page.check("#ch_poli_tart_datos")
    await page.click("#btn_ingreso")

    await page.wait_for_load_state("networkidle")
    await asyncio.sleep(2)

    print("✅ Sesión iniciada correctamente.")


# ---------------------------------------------------------------------
# 🟦 FUNCIÓN: REVISAR SI SESIÓN EXPIRÓ
# ---------------------------------------------------------------------
async def sesion_expirada(page):
    try:
        return await page.get_by_text("contraseña").count() > 0
    except:
        return False


# ---------------------------------------------------------------------
# 🟦 SCRIPT PRINCIPAL
# ---------------------------------------------------------------------
async def automatizar_descargas():
    wb = load_workbook(RUTA_EXCEL)
    ws = wb.active

    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=False)
        context = await browser.new_context(accept_downloads=True)
        page = await context.new_page()

        # login inicial
        await hacer_login(page)

        # ---------------------------------------------------------------
        # RECORRER EXCEL
        # ---------------------------------------------------------------
        for row in range(2, ws.max_row + 1):
            numero_doc = ws[f"{COLUMNA_DOC}{row}"].value
            estado_actual = ws[f"{COLUMNA_ESTADO}{row}"].value

            if estado_actual not in ["NO ENCONTRADO", "ERROR"]:
                print(f"⏭ Omitiendo documento {numero_doc} (estado {estado_actual})")
                continue

            print(f"\n📄 Reprocesando documento: {numero_doc} ({estado_actual})")

            try:
                # sesion expirada → relogin
                if await sesion_expirada(page):
                    print("⚠️ Sesión expirada. Reingresando...")
                    await hacer_login(page)

                # LIMPIAR Y ESCRIBIR DOCUMENTO
                await page.fill("#nit", "")
                await page.fill("#nit", str(numero_doc))

                # quitar readonly de fecha
                await page.eval_on_selector(
                    "#fecha",
                    "el => { el.removeAttribute('readonly'); el.value = '01/02/2025'; }",
                )

                # intentar presionar buscar con reintentos
                for intento in range(4):
                    try:
                        await page.click("#buscar", timeout=6000)
                        break
                    except:
                        print(f"⚠️ No se pudo presionar buscar (intento {intento + 1})")
                        await asyncio.sleep(2)
                else:
                    print("❌ No se pudo presionar buscar después de varios intentos.")
                    ws[f"{COLUMNA_ESTADO}{row}"] = "ERROR"
                    wb.save(RUTA_EXCEL)
                    continue

                # esperar modal error (si aparece)
                try:
                    popup = page.locator(".swal2-popup.swal2-show")
                    await popup.wait_for(timeout=3000)
                    await page.get_by_role("button", name="intentar de nuevo").click()
                    print("❗ Documento no encontrado (modal).")
                    ws[f"{COLUMNA_ESTADO}{row}"] = "NO ENCONTRADO"
                    wb.save(RUTA_EXCEL)
                    continue
                except:
                    pass

                # esperar tabla de resultados
                await page.wait_for_selector("#tabla tbody tr", timeout=20000)

                filas = page.locator("#tabla tbody tr td.details-control")
                total_filas = await filas.count()

                print(f"📌 Filas detectadas: {total_filas}")

                encontrado = False

                # -----------------------------------------------------------
                # RECORRER CADA FILA DE RESULTADOS
                # -----------------------------------------------------------
                for i in range(total_filas):
                    fila_icono = filas.nth(i)
                    await fila_icono.scroll_into_view_if_needed()

                    # expandir fila
                    try:
                        await fila_icono.click(force=True)
                    except:
                        print(f"⚠️ Fila {i + 1}: no se pudo expandir.")
                        continue

                    fila_tr = fila_icono.locator("xpath=ancestor::tr[1]")
                    despliegue = fila_tr.locator("xpath=following-sibling::tr[1]")

                    try:
                        await despliegue.locator("table").wait_for(
                            state="visible", timeout=8000
                        )
                    except:
                        print(f"⚠️ Fila {i + 1}: no cargó subtabla.")
                        continue

                    tabla_sub = despliegue.locator("table tbody tr")

                    total_subfilas = await tabla_sub.count()

                    for j in range(total_subfilas):
                        subfila = tabla_sub.nth(j)

                        # extraer texto exacto del examen
                        try:
                            nombre_examen = await subfila.locator(
                                "td:nth-child(2)"
                            ).inner_text(timeout=2000)
                            nombre_examen = nombre_examen.strip().lower()
                        except:
                            continue

                        # OMITIR carga viral
                        if "carga viral" in nombre_examen or "plasma" in nombre_examen:
                            print(
                                f"Fila {i + 1}-{j + 1}: Carga Viral detectada → omitiendo."
                            )
                            continue

                        # abrir dropdown
                        boton_opc = subfila.locator("button.dropdown-toggle")

                        for intento in range(4):
                            try:
                                await boton_opc.click(timeout=6000)
                                # esperar que aparezca opción “Descargar”
                                opcion_descargar = subfila.get_by_text("Descargar")
                                await opcion_descargar.wait_for(timeout=2500)
                                break
                            except:
                                print(f"Reintento {intento + 1}: no aparece el menú.")
                                await asyncio.sleep(1)
                        else:
                            print(f"❌ No se pudo abrir menú en fila {i + 1}-{j + 1}")
                            continue

                        opcion_descargar = subfila.get_by_text("Descargar")

                        # ---------------------------------------------------
                        # DESCARGA DEL PDF
                        # ---------------------------------------------------
                        try:
                            async with context.expect_page() as nueva_pag_evt:
                                await opcion_descargar.click()

                            nueva_pagina = await nueva_pag_evt.value

                            async with nueva_pagina.expect_download() as download_evt:
                                await nueva_pagina.wait_for_load_state(
                                    "networkidle", timeout=30000
                                )

                            download = await download_evt.value
                        except Exception as e:
                            print(f"❌ No se detectó descarga: {e}")
                            await nueva_pagina.close()
                            continue

                        # guardar archivo con nombre sugerido
                        nombre_archivo = download.suggested_filename
                        ruta_final = f"{RUTA_DESCARGAS}/{nombre_archivo}"
                        await download.save_as(ruta_final)

                        print(f"📥 Archivo guardado: {ruta_final}")

                        ws[f"{COLUMNA_ESTADO}{row}"] = "OK"
                        wb.save(RUTA_EXCEL)
                        encontrado = True

                        await nueva_pagina.close()
                        break

                    if encontrado:
                        break

                if not encontrado:
                    print(f"❌ No se encontró archivo descargable para {numero_doc}")
                    ws[f"{COLUMNA_ESTADO}{row}"] = "NO ENCONTRADO"
                    wb.save(RUTA_EXCEL)

            except Exception as e:
                print(f"🚨 Error inesperado procesando {numero_doc}: {e}")
                ws[f"{COLUMNA_ESTADO}{row}"] = "ERROR"
                wb.save(RUTA_EXCEL)

    print("\n✅ Proceso completado con actualización en Excel.")


if __name__ == "__main__":
    asyncio.run(automatizar_descargas())
