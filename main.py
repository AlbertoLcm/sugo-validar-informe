import asyncio
import os
import getpass
import pandas as pd
from playwright.async_api import (
    async_playwright,
    Page,
    TimeoutError as PlaywrightTimeoutError,
)
import re

# --- CONFIGURACIÓN GLOBAL ---
CARPETA_RESULTADOS = "Resultados"
INPUT_FILE = "Datos Consulta.xlsx"
TEMP_EXITOS_CSV = f"{CARPETA_RESULTADOS}/temp_exitos_backup.csv"
TEMP_ERRORES_CSV = f"{CARPETA_RESULTADOS}/temp_errores_backup.csv"
FILE_ERRORES = f"{CARPETA_RESULTADOS}/Reporte_Errores.xlsx"
FILE_EXITOS = f"{CARPETA_RESULTADOS}/Reporte_Exitos.xlsx"
LOG_FILE = f"{CARPETA_RESULTADOS}/Logs_Ejecucion.txt"

BATCH_GUARDADO = 50

URL_LOGIN = "https://acprod.intranet.com.mx/mbom_mx_ws/mbom_mx_web/PortalLogon"
URL_ESTATUS_FOLIO = "https://acprod.intranet.com.mx:443/boixp_mx_web/boixp_mx_web/servlet/ServletOperacionWeb?OPERACION=VGOMX012&LOCALE=es_ES&DATOS_ENTRADA.FLUJO_LANZAR=GOMXFL10090"
URL_CONSULTA_CEDULA = "https://acprod.intranet.com.mx/boixp_mx_web/boixp_mx_web/servlet/ServletOperacionWeb?OPERACION=VGOMX042&LOCALE=es_ES&DATOS_ENTRADA.FLUJO_LANZAR=GOMXFL10190"
URL_SUGO = "https://acprod.intranet.com.mx/mbom_mx_ws/mbom_mx_web/mbom_mx_web_jsp/portal3.jsp"

URL_REPOSITORIO_WIZARD = "acprod.intranet.com.mx"
URL_REPOSITORIO_SUGO = "image-viewer.jsp"

# --- UTILIDADES ---
def log_print(mensaje):
    """Imprime en consola y añade la línea al archivo de exportación de logs."""
    print(mensaje)
    try:
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(mensaje + "\n")
    except Exception:
        pass

def limpiar_consola():
    """Limpia la terminal dependiendo del sistema operativo."""
    os.system('cls' if os.name == 'nt' else 'clear')

def mostrar_interfaz_login():
    limpiar_consola()
    
    # Arte ASCII usando caracteres de bloque sólidos y cajas Unicode
    interfaz = """
    ┌─────────────────────────────────────────────────────────┐
    │                                                         │
    │   ███████╗██╗   ██╗ ██████╗  ██████╗                    │
    │   ██╔════╝██║   ██║██╔════╝ ██╔═══██╗                   │
    │   ███████╗██║   ██║██║  ███╗██║   ██║                   │
    │   ╚════██║██║   ██║██║   ██║██║   ██║                   │
    │   ███████║╚██████╔╝╚██████╔╝╚██████╔╝                   │
    │   ╚══════╝ ╚═════╝  ╚═════╝  ╚═════╝                    │
    │                                                         │
    │             BOT VALIDADOR DE INFORMES                   │
    │             Módulo de Automatización v1.0               │
    └─────────────────────────────────────────────────────────┘
    
    [!] Ingrese sus credenciales de acceso para continuar.
    """
    log_print(interfaz)

async def guardar_incremental_csv(datos, archivo, lock, columns=None):
    """Guarda un batch de datos en disco de forma incremental en un CSV."""
    if not datos: return

    def _guardar_sincrono():
        df = pd.DataFrame(datos)
        if columns and df.shape[1] == len(columns):
            df.columns = columns
        existe = os.path.exists(archivo)
        df.to_csv(archivo, mode="a", header=not existe, index=False, encoding="utf-8-sig")

    async with lock:
        await asyncio.to_thread(_guardar_sincrono)

def convertir_csv_a_excel():
    """Convierte los archivos temporales CSV a los archivos Excel finales."""
    log_print("\n[INFO] Generando archivos Excel de resultados...")
    
    # Procesar Exitos
    if os.path.exists(TEMP_EXITOS_CSV):
        try:
            df_exitos = pd.read_csv(TEMP_EXITOS_CSV)
            df_exitos.to_excel(FILE_EXITOS, index=False)
            log_print(f"  └─ Generado: {FILE_EXITOS}")
        except Exception as e:
            log_print(f"  └─ [ERROR] No se pudo generar Excel de éxitos: {e}")

    # Procesar Errores
    if os.path.exists(TEMP_ERRORES_CSV):
        try:
            df_errores = pd.read_csv(TEMP_ERRORES_CSV)
            df_errores.to_excel(FILE_ERRORES, index=False)
            log_print(f"  └─ Generado: {FILE_ERRORES}")
        except Exception as e:
            log_print(f"  └─ [ERROR] No se pudo generar Excel de errores: {e}")

    # Eliminar archivos temporales
    for temp_file in [TEMP_EXITOS_CSV, TEMP_ERRORES_CSV]:
        if os.path.exists(temp_file):
            try:
                os.remove(temp_file)
            except Exception as e:
                log_print(f"  └─ [ERROR] No se pudo eliminar archivo temporal {temp_file}: {e}")

# --- NAVEGACIÓN Y SESIÓN ---
async def obtener_estado_sesion(browser, user, password):
    log_print(f"\n[INFO] Iniciando sesión para el usuario: {user}...")
    context = await browser.new_context(
        ignore_https_errors=True, viewport={"width": 1280, "height": 800}
    )
    page = await context.new_page()
    try:
        await page.goto(URL_LOGIN, wait_until="domcontentloaded")
        await asyncio.sleep(2)
        await page.fill(".name", user)
        await page.fill(".pass", password)
        await asyncio.sleep(1)

        async with context.expect_page() as page_info:
            if await page.locator("//p[@onclick='validaCampos()']").is_visible():
                await page.evaluate("""() => validaCampos()""")
            else:
                await page.keyboard.press("Enter")

        log_print(f"[OK] Usuario {user} autenticado exitosamente.")

        popup = await page_info.value
        await popup.wait_for_load_state()
        await asyncio.sleep(3)

        storage = await context.storage_state()
        await context.close()
        return storage
    except Exception as e:
        log_print(f"[ERROR] Durante el login: {e}")
        return None

# --- LÓGICA DE EXTRACCIÓN DINÁMICA ---
async def validar_informe_sugo(folio_sugo, count, total, page, descarga=False):
    """
    Valida en SUGO el estatus del informe.
    Retorna un diccionario con los resultados de la extracción, incluyendo
    la columna 'Estatus Informe' seteada a 'OK' si hay archivos tipo Word.
    """
    log_print(f"\n[FOLIO - {count}/{total}] {folio_sugo}")
    log_print("  ├─ Estado   : Iniciando validación en portal...")

    # Diccionario para almacenar el resultado de la extracción
    resultado_extraccion = {
        "Folio": folio_sugo,
        "Estatus Informe": "",
        "Mensaje": "",
        "Exito": False
    }

    page_repositorio = None

    try:        
        checkbox = page.locator("#rSugo")
        await checkbox.click()

        await page.fill("#fSugo", folio_sugo)
        await page.evaluate("buscar();")

        await page.wait_for_selector("#panelDatos1", timeout=3000)

        checkbox_folio = page.locator("#radSelec0")
        await checkbox_folio.click()

        try:
            await page.evaluate("lanzarIMAXDocu();")

            page_repositorio = None
            intentos = 0
            max_intentos = 40

            while intentos < max_intentos:
                for p in page.context.pages:
                    if not p.is_closed():
                        if p != page and not p.is_closed():
                            if URL_REPOSITORIO_SUGO in p.url or URL_REPOSITORIO_WIZARD in p.url:
                                page_repositorio = p
                                break
                
                if page_repositorio:
                    break
                    
                await asyncio.sleep(0.5)
                intentos += 1

            if not page_repositorio:
                log_print("  └─ [ERROR]  : No se abrió el repositorio. Verifica conexión/VPN.")
                resultado_extraccion["Mensaje"] = "No se abrió el repositorio."
                return resultado_extraccion

            await page_repositorio.wait_for_load_state("domcontentloaded")
            
        except Exception as e:
            log_print("  └─ [ERROR]  : No se abrió el repositorio. Verifica conexión/VPN.")
            resultado_extraccion["Mensaje"] = "Ocurrio un error inesperado al abrir el repositorio."
            return resultado_extraccion
        
        url_current = page_repositorio.url

        if URL_REPOSITORIO_WIZARD in url_current:
            log_print("  └─ [INFO]   : Repositorio WIZARD detectado. Validar cierre del folio.")
            resultado_extraccion["Mensaje"] = "Repositorio WIZARD detectado."
            return resultado_extraccion
            
        elif URL_REPOSITORIO_SUGO in url_current:
            log_print("  ├─ Acceso   : Repositorio SUGO cargado correctamente.")
            
            await page_repositorio.locator("frame[src*='ListaDeImagenes.jsp']").wait_for(timeout=10_000, state="visible")

            frame_documents = page_repositorio.frame_locator("frame[src*='ListaDeImagenes.jsp']")
            table = frame_documents.locator("#imgDivList table")
            await table.wait_for(state="visible")

            enlaces = await table.locator("a[name='imgList']").all()

            log_print(f"  ├─ Archivos : {len(enlaces)} documento(s) encontrado(s)")

            tiene_formato_word = False
            lista_nombres_archivos = []

            for i, enlace in enumerate(enlaces):
                url_archivo = await enlace.evaluate("el => el.href")
                title_file = await enlace.locator("img").get_attribute("title")
                title_file = title_file.strip().replace("\n", " ").replace("\r", " ")
                lista_nombres_archivos.append(title_file)

                # Validar si el archivo es tipo word (.rtf, .doc, .docx)
                if re.search(r'\.(rtf|doc|docx)$', title_file, re.IGNORECASE):
                    tiene_formato_word = True

                es_ultimo_archivo = (i == len(enlaces) - 1)
                rama_archivo = "└─" if es_ultimo_archivo else "├─"
                pilar_descarga = " " if es_ultimo_archivo else "│"

                log_print(f"  │   {rama_archivo} [{i+1}] {title_file}")

                if descarga:
                    respuesta = await page.context.request.get(url_archivo)
                    
                    if respuesta.status == 200:
                        os.makedirs("Descargas", exist_ok=True)
                        nombre_archivo = f'Descargas/{folio_sugo}_{i+1}.pdf'
                        
                        with open(nombre_archivo, "wb") as archivo:
                            archivo.write(await respuesta.body())
                            
                        log_print(f"  │   {pilar_descarga}   └─ [OK] Descarga exitosa: {nombre_archivo}")
                    else:
                        log_print(f"  │   {pilar_descarga}   └─ [ERROR] Falló la descarga (Status HTTP: {respuesta.status})")
            
            # Asignar 'OK' si se detectó algún archivo con formato tipo Word
            if tiene_formato_word:
                resultado_extraccion["Estatus Informe"] = "OK"
                resultado_extraccion["Mensaje"] = "Validación Completa en SUGO"
            else:
                resultado_extraccion["Estatus Informe"] = "Sin Detectar"
                resultado_extraccion["Mensaje"] = "No se detectaron archivos tipo Word en el folio."

            resultado_extraccion["Exito"] = True
            log_print("  └─ Estatus  : Procesamiento completado con éxito.")
            return resultado_extraccion

    except PlaywrightTimeoutError:
        log_print("  └─ [ERROR]  : No se encontró el informe en el portal principal.")
        resultado_extraccion["Mensaje"] = "Folio no encontrado en portal (Timeout)"
        return resultado_extraccion
    
    except Exception as e:
        log_print(f"  └─ [ERROR]  : Excepción inesperada - {str(e)}")
        resultado_extraccion["Mensaje"] = f"Error Inesperado: {str(e)}"
        return resultado_extraccion

    finally:
        if page_repositorio:
            await page_repositorio.close()

async def main():
    mostrar_interfaz_login()
    
    # Usar print puro aquí para no loguear el prompt de password por seguridad
    print("    Autenticación de Usuario")
    user_input = input("    Usuario    : ").strip()
    pass_input = getpass.getpass("    Contraseña : ").strip()

    os.makedirs(CARPETA_RESULTADOS, exist_ok=True)
    
    # Limpiar archivos de la ejecución anterior
    for f in [TEMP_EXITOS_CSV, TEMP_ERRORES_CSV, FILE_EXITOS, FILE_ERRORES, LOG_FILE]:
        if os.path.exists(f):
            try: os.remove(f)
            except: pass

    try:
        df_input = pd.read_excel(INPUT_FILE, dtype=str, header=None)
        df_input = df_input.dropna(subset=[0])
        # Saltamos el encabezado
        df_input = df_input.iloc[1:]
        df_input[0] = df_input[0].astype(str).str.strip()
        folios_totales = df_input[0].tolist()
        
    except Exception as e:
        log_print(f"\n[ERROR] Leyendo el archivo Excel ({INPUT_FILE}): {e}")
        return

    log_print(f"\nConfiguración finalizada. Iniciando [{len(folios_totales)}] consultas.")
    log_print(f"Respaldo automático cada {BATCH_GUARDADO} consultas.\n")

    # Listas para el batch
    batch_exitos = []
    batch_errores = []
    columnas_excel = ["Folio", "Estatus Informe", "Mensaje"]
    lock_csv = asyncio.Lock()

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True, 
            channel="chrome"
        )
        
        storage_state = await obtener_estado_sesion(browser, user_input, pass_input)

        if not storage_state:
            log_print("[ERROR] Falló el login. Abortando proceso.")
            await browser.close()
            return

        context = await browser.new_context(storage_state=storage_state, ignore_https_errors=True)
        page = await context.new_page()
        await page.goto(URL_ESTATUS_FOLIO, wait_until="domcontentloaded")

        # Bucle de iteración de folios
        for idx, folio_sugo in enumerate(folios_totales):
            resultado = await validar_informe_sugo(folio_sugo, idx + 1, len(folios_totales), page)
            
            # Formatear la fila eliminando la llave interna de control
            fila_guardado = {
                "Folio": resultado["Folio"],
                "Estatus Informe": resultado["Estatus Informe"],
                "Mensaje": resultado["Mensaje"]
            }

            if resultado["Exito"]:
                batch_exitos.append(fila_guardado)
            else:
                batch_errores.append(fila_guardado)

            # Guardado incremental si alcanzamos el BATCH
            if (idx + 1) % BATCH_GUARDADO == 0:
                log_print(f"\n[SISTEMA] Guardando respaldo incremental ({idx + 1} registros procesados)...")
                await guardar_incremental_csv(batch_exitos, TEMP_EXITOS_CSV, lock_csv, columnas_excel)
                await guardar_incremental_csv(batch_errores, TEMP_ERRORES_CSV, lock_csv, columnas_excel)
                batch_exitos.clear()
                batch_errores.clear()
        
        # Guardado final de residuos si quedaron datos en las listas
        if batch_exitos or batch_errores:
            log_print(f"\n[SISTEMA] Guardando respaldo final de registros restantes...")
            await guardar_incremental_csv(batch_exitos, TEMP_EXITOS_CSV, lock_csv, columnas_excel)
            await guardar_incremental_csv(batch_errores, TEMP_ERRORES_CSV, lock_csv, columnas_excel)

        # Generar los archivos finales
        convertir_csv_a_excel()

        log_print("\n[INFO] Proceso completado. Cerrando navegador...\n")
        await browser.close()


if __name__ == "__main__":
    asyncio.run(main())