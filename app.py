import asyncio
import gc
import io
import json
import os
import re
import tempfile
import time
import zipfile
import pandas as pd
import streamlit as st
from playwright.async_api import async_playwright
from google import genai

st.set_page_config(page_title="Descargador ANMAT", page_icon="💊", layout="centered")

api_key = st.secrets.get("GEMINI_API_KEY", os.environ.get("GEMINI_API_KEY", ""))
if not api_key:
    st.error("Falta configurar GEMINI_API_KEY en los Secrets de Streamlit.")
    st.stop()

client = genai.Client(api_key=api_key)

st.title("💊 Descargador de Fichas ANMAT")
st.write("Subí el archivo Excel con las columnas **item**, **desc**, **MARCAS** y **ANMAT** para generar los PDFs automáticamente.")

def desempate_local(desc_excel, marca_excel, opciones):
    """Respaldo en Python si Gemini sigue saturado tras los reintentos."""
    texto_excel = f"{desc_excel} {marca_excel}".upper()
    reemplazos = {
        "F/A": "FRASCO AMPOLLA",
        "AMP": "AMPOLLA",
        "COMP": "COMPRIMIDO",
        "SUSP": "SUSPENSION",
        "SOL": "SOLUCION",
        "INY": "INYECTABLE",
        "GR": "G",
    }
    for k, v in reemplazos.items():
        texto_excel = re.sub(rf"\b{k}\b", v, texto_excel)

    tokens_excel = set(re.findall(r"[A-Z0-9]+", texto_excel))
    numeros_excel = set(re.findall(r"\d+", texto_excel))

    mejor_idx = 0
    mejor_puntaje = -1
    for op in opciones:
        texto_op = " ".join([
            op.get("laboratorio", ""),
            op.get("nombre_comercial", ""),
            op.get("forma_farmaceutica", ""),
            op.get("presentacion", ""),
            op.get("generico", ""),
        ]).upper()
        tokens_op = set(re.findall(r"[A-Z0-9]+", texto_op))
        numeros_op = set(re.findall(r"\d+", texto_op))

        puntaje = len(tokens_excel & tokens_op) + (3 * len(numeros_excel & numeros_op))
        if puntaje > mejor_puntaje:
            mejor_puntaje = puntaje
            mejor_idx = op["indice"]

    return mejor_idx

def elegir_mejor_opcion(desc_excel, marca_excel, opciones):
    prompt = f"""
    Sos un asistente farmacéutico experto en licitaciones hospitalarias de Argentina.
    Tengo este producto en mi Excel:
    - Descripción: {desc_excel}
    - Marca/Laboratorio: {marca_excel}

    El Vademécum de ANMAT devolvió estas opciones para ese N° de Certificado:
    {json.dumps(opciones, ensure_ascii=False, indent=2)}

    Devolvé ÚNICAMENTE un objeto JSON con este formato exacto (sin texto extra ni markdown):
    {{"indice": <numero_de_indice_elegido_o_-1_si_ninguno_coincide>, "motivo": "<explicacion_breve>"}}
    """
    esperas = [3, 6, 12, 20]
    ultimo_error = ""

    for intento in range(len(esperas) + 1):
        try:
            response = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=prompt,
                config={"response_mime_type": "application/json"}
            )
            data = json.loads(response.text)
            return data.get("indice", 0), data.get("motivo", ""), False
        except Exception as e:
            ultimo_error = str(e)
            if intento < len(esperas) and any(cod in ultimo_error for cod in ["503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED"]):
                time.sleep(esperas[intento])
                continue
            break

    idx_local = desempate_local(desc_excel, marca_excel, opciones)
    return idx_local, f"IA saturada (respaldo local eligió #{idx_local}): {ultimo_error[:120]}", True

async def abrir_navegador(p):
    browser = await p.chromium.launch(
        headless=True,
        executable_path="/usr/bin/chromium",
        args=[
            "--no-sandbox",
            "--disable-dev-shm-usage",
            "--disable-gpu",
            "--disable-setuid-sandbox",
        ]
    )
    context = await browser.new_context(viewport={"width": 1366, "height": 900})
    page = await context.new_page()
    return browser, context, page

async def procesar_excel(df_lote, progress_bar, status_text):
    reporte = []
    total = len(df_lote)

    with tempfile.TemporaryDirectory() as tmpdir:
        ruta_zip = os.path.join(tmpdir, "pdfs_anmat.zip")

        async with async_playwright() as p:
            browser, context, page = await abrir_navegador(p)

            with zipfile.ZipFile(ruta_zip, "w", zipfile.ZIP_DEFLATED) as zf:
                for i_row, (_, row) in enumerate(df_lote.iterrows()):
                    item = str(row["item"]).strip().replace(".0", "")
                    desc = str(row["desc"]).strip()
                    marca = str(row.get("MARCAS", "")).strip()
                    anmat = str(row["ANMAT"]).strip().replace(".0", "")
                    nombre_pdf = f"R {item}.pdf"

                    status_text.text(f"Procesando [{i_row + 1}/{total}] — Renglón {item} (ANMAT {anmat})...")
                    progress_bar.progress((i_row + 1) / total)

                    if not anmat or anmat.lower() == "nan":
                        reporte.append({"Item": item, "ANMAT": "", "Estado": "Omitido", "Archivo": "", "Detalle": "Celda vacía"})
                        continue

                    # Reiniciar Chrome cada 15 renglones para liberar RAM
                    if (i_row > 0 and i_row % 15 == 0) or not browser.is_connected() or page.is_closed():
                        try:
                            await browser.close()
                        except Exception:
                            pass
                        gc.collect()
                        browser, context, page = await abrir_navegador(p)

                    exito = False
                    ultimo_error = ""

                    for intento_web in range(2):
                        try:
                            await page.goto(
                                "https://servicios.pami.org.ar/vademecum/views/consultaPublica/listado.zul",
                                wait_until="domcontentloaded",
                                timeout=45000
                            )
                            await page.wait_for_selector("text=Certificado", timeout=30000)

                            input_cert = page.locator("xpath=//span[contains(text(), 'Certificado')]/ancestor::td[1]/following-sibling::td[1]//input").first
                            await input_cert.click()
                            await input_cert.fill(anmat)
                            await input_cert.press("Tab")

                            await page.get_by_role("button", name="Buscar").click()
                            await page.wait_for_timeout(3500)

                            grid_resultados = page.locator(".z-grid").filter(has_text="Envase Secundario").last
                            filas = grid_resultados.locator("tbody tr.z-row")
                            cantidad = await filas.count()

                            if cantidad == 0:
                                reporte.append({"Item": item, "ANMAT": anmat, "Estado": "No encontrado", "Archivo": "", "Detalle": ""})
                                exito = True
                                break

                            indice_elegido = 0
                            motivo = "Único resultado"
                            estado_final = "OK"

                            if cantidad > 1:
                                opciones = []
                                for i in range(cantidad):
                                    celdas = filas.nth(i).locator("> td")
                                    textos = [await celdas.nth(c).inner_text() for c in range(await celdas.count())]
                                    opciones.append({
                                        "indice": i,
                                        "laboratorio": textos[2].strip() if len(textos) > 2 else "",
                                        "nombre_comercial": textos[3].strip() if len(textos) > 3 else "",
                                        "forma_farmaceutica": textos[4].strip() if len(textos) > 4 else "",
                                        "presentacion": textos[5].strip() if len(textos) > 5 else "",
                                        "generico": textos[7].strip() if len(textos) > 7 else "",
                                    })
                                indice_elegido, motivo, revisar = elegir_mejor_opcion(desc, marca, opciones)
                                if revisar:
                                    estado_final = "Revisar"
                                if indice_elegido < 0 or indice_elegido >= cantidad:
                                    indice_elegido = 0
                                    estado_final = "Revisar"
                                    motivo = f"Sin coincidencia clara, se descargó el primero ({motivo})"

                            fila_target = filas.nth(indice_elegido)
                            boton_lupa = fila_target.locator("a[title='Ver Detalles']").first
                            await boton_lupa.scroll_into_view_if_needed()

                            paginas_antes = len(context.pages)
                            await boton_lupa.click()

                            await page.wait_for_timeout(3000)
                            if len(context.pages) > paginas_antes:
                                ficha_page = context.pages[-1]
                                await ficha_page.wait_for_load_state("domcontentloaded")
                                es_nueva_pestana = True
                            else:
                                ficha_page = page
                                es_nueva_pestana = False

                            await ficha_page.wait_for_selector("text=Volver a la consulta", timeout=25000)
                            await ficha_page.wait_for_timeout(1500)

                            ruta_pdf = os.path.join(tmpdir, nombre_pdf)
                            await ficha_page.pdf(
                                path=ruta_pdf,
                                format="A4",
                                print_background=True,
                                margin={"top": "10mm", "bottom": "10mm", "left": "10mm", "right": "10mm"}
                            )
                            zf.write(ruta_pdf, arcname=nombre_pdf)
                            os.remove(ruta_pdf) # Borra el PDF suelto para no llenar memoria/disco

                            if es_nueva_pestana:
                                await ficha_page.close()

                            reporte.append({"Item": item, "ANMAT": anmat, "Estado": estado_final, "Archivo": nombre_pdf, "Detalle": motivo})
                            exito = True
                            break

                        except Exception as e:
                            ultimo_error = str(e)
                            try:
                                await browser.close()
                            except Exception:
                                pass
                            gc.collect()
                            browser, context, page = await abrir_navegador(p)

                    if not exito:
                        reporte.append({"Item": item, "ANMAT": anmat, "Estado": "Error", "Archivo": "", "Detalle": ultimo_error})

            try:
                await browser.close()
            except Exception:
                pass

        with open(ruta_zip, "rb") as f:
            zip_bytes = f.read()

    excel_buffer = io.BytesIO()
    df_reporte = pd.DataFrame(reporte)
    df_reporte.to_excel(excel_buffer, index=False)
    excel_buffer.seek(0)

    return zip_bytes, excel_buffer.getvalue(), df_reporte

uploaded_file = st.file_uploader("Elegí tu archivo Excel (.xlsx)", type=["xlsx"])

if uploaded_file is not None:
    df = pd.read_excel(uploaded_file)
    total_filas = len(df)
    st.caption(f"Archivo cargado: **{total_filas} renglones** detectados.")

    if total_filas > 50:
        st.info("💡 Para evitar cortes por límite de memoria, procesá de a **50 renglones** por tanda.")

    col_ini, col_fin = st.columns(2)
    with col_ini:
        desde = st.number_input("Desde fila:", min_value=1, max_value=total_filas, value=1, step=1)
    with col_fin:
        hasta_default = min(50, total_filas)
        hasta = st.number_input("Hasta fila:", min_value=desde, max_value=total_filas, value=max(desde, hasta_default), step=1)

    if st.button(f"🚀 Procesar filas {desde} a {hasta}", type="primary"):
        df_lote = df.iloc[desde - 1 : hasta]
        progress_bar = st.progress(0)
        status_text = st.empty()

        zip_bytes, excel_bytes, df_reporte = asyncio.run(procesar_excel(df_lote, progress_bar, status_text))

        st.session_state["zip_bytes"] = zip_bytes
        st.session_state["excel_bytes"] = excel_bytes
        st.session_state["df_reporte"] = df_reporte
        st.session_state["rango_label"] = f"{desde}_a_{hasta}"
        status_text.success(f"¡Tanda {desde} a {hasta} terminada!")

if "zip_bytes" in st.session_state:
    rango = st.session_state.get("rango_label", "lote")
    col1, col2 = st.columns(2)
    with col1:
        st.download_button(
            label=f"📦 Descargar PDFs ({rango}).zip",
            data=st.session_state["zip_bytes"],
            file_name=f"pdfs_anmat_{rango}.zip",
            mime="application/zip",
            use_container_width=True
        )
    with col2:
        st.download_button(
            label=f"📊 Descargar Reporte ({rango}).xlsx",
            data=st.session_state["excel_bytes"],
            file_name=f"reporte_descargas_{rango}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
    st.dataframe(st.session_state["df_reporte"], use_container_width=True)
