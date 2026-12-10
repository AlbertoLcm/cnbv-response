"""
cnbv_downloader.py
==================
Automatización sincrónica con Playwright para descargar archivos (carátulas y
XMLs) publicados en el portal CNBV (websitiaa.cnbv.gob.mx).

Optimizaciones:
    - Extracción masiva de la tabla vía inyección JavaScript (page.evaluate) para mayor velocidad.
    - Manejo de estado en bloque (Checkpoint) con Pandas y CSV temporal.
    - Capacidad de reanudación: Si falla, retoma desde la fila pendiente.
"""

import os
import sys
import json
import shutil
from pathlib import Path
from datetime import datetime
from typing import Dict, Tuple, List, Optional
import asyncio
import httpx
import urllib.parse

import pandas as pd
from playwright.async_api import (
    async_playwright,
    Page,
    TimeoutError as PlaywrightTimeoutError,
)
from tqdm.asyncio import tqdm as tqdm_async

from app.config import (
    ARCHIVO_CREDENCIALES,
    FOLDER_DOCUMENTS,
    FOLDER_GENERATES,
    ARCHIVO_LAYOUT_DESCARGAS,
    URL_CNBV_LOGIN,
    URL_CNBV_PUBLICADOS,
    MAP_CLASIFICACION_OFICIOS,
    OPCIONES_AREAS,
    CHECKPOINT_EVERY,
    DESCARGAS_TEMPORAL,
    COLUMNS_URL,
    WORKS_DOWNLOADS
)

ARCHIVO_CHECKPOINT = os.path.join(FOLDER_GENERATES, "checkpoint_descargas.csv")

# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------

async def guardar_incremental_csv(datos, archivo, lock=None, columns=None):
    if datos is None:
        return

    if hasattr(datos, "empty"):
        if datos.empty:
            return
    elif not datos:
        return

    def _guardar_sincrono():
        df = datos.copy() if isinstance(datos, pd.DataFrame) else pd.DataFrame(datos)
        if columns and df.shape[1] == len(columns):
            df.columns = columns
        df.to_csv(archivo, mode="w", header=True, index=False, encoding="utf-8-sig")

    if lock is not None:
        async with lock:
            await asyncio.to_thread(_guardar_sincrono)
    else:
        await asyncio.to_thread(_guardar_sincrono)


async def procesar_tarea_con_metadata(tarea_coro, indice, clasif):
    res = await tarea_coro
    return res, indice, clasif


def cargar_credenciales() -> tuple[str, str]:
    try:
        with open(ARCHIVO_CREDENCIALES, "r", encoding="utf-8") as f:
            creds = json.load(f)
        return creds["usuario"], creds["contrasena"]
    except FileNotFoundError:
        print(f"❌ Error: No se encontró el archivo '{ARCHIVO_CREDENCIALES}'.")
        sys.exit(1)
    except KeyError as exc:
        print(f"❌ Error: Formato de credenciales inválido. Falta la clave {exc}.")
        sys.exit(1)
    except Exception as exc:
        print(f"❌ Error inesperado al cargar credenciales: {exc}")
        sys.exit(1)

def obtener_ruta_carpeta_area(folder, area: str) -> str:
    """Devuelve la ruta de la carpeta para un área, creando la carpeta si no existe."""
    nombre_area = (area or "SinArea").strip()
    if 'operaciones' in nombre_area.lower():
        nombre_area = "Operaciones Ilicitas"

    nombre_area = "".join(c if c.isalnum() or c in "._-" else "_" for c in nombre_area) or "SinArea"
    ruta_area = os.path.join(folder, nombre_area)
    os.makedirs(ruta_area, exist_ok=True)
    return ruta_area


async def descargar_un_archivo(
    url: str,
    cookie_dict: dict,
    clasificacion: str,
    oficio_autoridad: str,
    index: int,
    semaforo: asyncio.Semaphore,
    area: str = "",
) -> dict:
    """
    Descarga un único archivo de forma asíncrona, limitada por semáforo.
    Retorna un dict con keys: status, message, clasificacion, nombre_archivo.
    """
    async with semaforo:
        oficio_autoridad = str(oficio_autoridad).replace("/", "-").strip()

        if not url or not url.strip():
            return {
                "status": "SIN_URL",
                "message": "No se encontró alguna URL",
                "clasificacion": clasificacion,
                "nombre_archivo": "",
            }

        try:
            parsed_url = urllib.parse.urlparse(url)
            parametros = urllib.parse.parse_qs(parsed_url.query)
            file_param = parametros.get("file", [""])[0]

            if not file_param:
                return {
                    "status": "ERROR",
                    "message": "No se encontró el nombre del archivo en la URL",
                    "clasificacion": clasificacion,
                    "nombre_archivo": "",
                }

            if clasificacion.lower().strip() == "req":
                nombre_archivo = f"{oficio_autoridad}_{file_param.split('.')[0]}.pdf"
            else:
                nombre_archivo = file_param

            nombre_archivo = urllib.parse.unquote(nombre_archivo).replace("/", "_")
            carpeta_area = obtener_ruta_carpeta_area(FOLDER_DOCUMENTS, area)
            ruta_guardado = os.path.join(carpeta_area, nombre_archivo)

            async with httpx.AsyncClient(cookies=cookie_dict, verify=False, timeout=60.0) as client:
                headers = {
                    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
                    "Accept": "*/*",
                }
                respuesta = await client.get(url, headers=headers)
                respuesta.raise_for_status()

                with open(ruta_guardado, "wb") as f:
                    f.write(respuesta.content)

            return {
                "status": "OK",
                "message": "Descargado correctamente",
                "clasificacion": clasificacion,
                "nombre_archivo": nombre_archivo,
            }

        except httpx.ReadError:
            return {
                "status": "ERROR",
                "message": "La conexión se cortó durante la descarga",
                "clasificacion": clasificacion,
                "nombre_archivo": "",
            }
        except Exception as exc:
            return {
                "status": "ERROR",
                "message": f"No se pudo descargar el archivo: {exc}",
                "clasificacion": clasificacion,
                "nombre_archivo": "",
            } 

# ---------------------------------------------------------------------------
# Entorno de salida
# ---------------------------------------------------------------------------

def preparar_entorno(limpiar_todo: bool = False) -> None:
    """
    Si limpiar_todo es True, borra el historial.
    De lo contrario, solo asegura que los directorios existan para poder reanudar.
    """
    if limpiar_todo and os.path.exists(FOLDER_GENERATES):
        shutil.rmtree(FOLDER_GENERATES)

    os.makedirs(FOLDER_GENERATES, exist_ok=True)
    os.makedirs(FOLDER_DOCUMENTS, exist_ok=True)


# ---------------------------------------------------------------------------
# Automatización principal
# ---------------------------------------------------------------------------

async def extraer_datos_tabla_js(page: Page) -> pd.DataFrame:
    """
    Extrae la tabla completa usando JavaScript puro para máxima velocidad.
    Retorna un DataFrame de Pandas inicializado.
    """
    js_script = """
        () => {
            const rows = document.querySelectorAll('#ctl00_DefaultPlaceholder_GridResult tr');
            const data = [];
            for (let i = 1; i < rows.length; i++) {
                const tds = rows[i].querySelectorAll('td');
                if (tds.length < 13) continue;

                const link1 = tds[10].querySelector('a');
                const link2 = tds[11].querySelector('a');
                const link3 = tds[12].querySelector('a');

                data.push({
                    row_index: i + 1,
                    "Oficio Autoridad": tds[5].innerText.trim(),
                    Expediente: tds[6].innerText.trim(),
                    Publicacion: tds[7].innerText.trim(),
                    Plazo: tds[9].innerText.trim(),
                    URL_oficio: link1 ? link1.href : "",
                    URL_req:    link2 ? link2.href : "",
                    URL_xml:    link3 ? link3.href : "",
                });
            }
            return data;
        }
    """

    datos_crudos = await page.evaluate(js_script)
    df = pd.DataFrame(datos_crudos)

    if not df.empty:
        df["Expediente Corto"] = df["Expediente"].apply(
            lambda x: x[-10:] if isinstance(x, str) and len(x) >= 10 else x
        )
        df["Clasificacion"] = df["Expediente"].apply(
            lambda x: MAP_CLASIFICACION_OFICIOS.get(x[2:4], "Desconocido")
            if isinstance(x, str) and len(x) >= 4
            else "Desconocido"
        )
        for col in ["Oficio", "Req", "XML"]:
            if col not in df.columns:
                df[col] = "PENDIENTE"
        for col in ["Archivo Oficio", "Archivo Req", "Archivo XML"]:
            if col not in df.columns:
                df[col] = ""

    return df


def _actualizar_df_con_resultado(
    df: pd.DataFrame, idx: int, clasificacion: str, resultado: dict
) -> str:
    """Aplica el resultado de una descarga al DataFrame y devuelve el estado final."""
    estado = resultado.get("status", "ERROR")
    if estado not in {"OK", "SIN_URL"}:
        estado = "ERROR"

    nombre_archivo = resultado.get("nombre_archivo", "")
    df.at[idx, clasificacion] = estado

    col_nombre = {"Oficio": "Archivo Oficio", "Req": "Archivo Req", "XML": "Archivo XML"}.get(clasificacion)
    if col_nombre:
        df.at[idx, col_nombre] = nombre_archivo

    return estado


async def _ejecutar_descargas(
    pendientes: List[Tuple],
    cookie_dict: dict,
    df_proceso: pd.DataFrame,
    semaforo: asyncio.Semaphore,
    lock: asyncio.Lock,
    desc: str = "Descargando",
) -> int:
    """
    Lanza las descargas de `pendientes`, actualiza `df_proceso` y devuelve
    el número de errores.
    Cada elemento de `pendientes` es (idx, clasificacion, url, oficio_autoridad, area).
    """
    tareas = [
        procesar_tarea_con_metadata(
            descargar_un_archivo(url, cookie_dict, clasificacion, oficio_autoridad, idx, semaforo, area),
            idx,
            clasificacion,
        )
        for idx, clasificacion, url, oficio_autoridad, area in pendientes
    ]

    total = len(tareas)

    resultados = await tqdm_async.gather(
        *tareas,
        desc=desc,
        unit="archivos",
        colour="blue",
        leave=True,
    )

    errores = 0
    for completadas, (resultado, idx, clasificacion) in enumerate(resultados, start=1):
        estado = _actualizar_df_con_resultado(df_proceso, idx, clasificacion, resultado)

        if estado == "ERROR":
            errores += 1

        if completadas % CHECKPOINT_EVERY == 0 or completadas == total:
            await guardar_incremental_csv(df_proceso, DESCARGAS_TEMPORAL, lock)

    return errores


async def reintentar_descargas_errores(
    cookie_dict: dict,
    df_proceso: pd.DataFrame,
    semaforo: asyncio.Semaphore,
) -> pd.DataFrame:
    """
    Pregunta al usuario si desea reintentar los registros marcados como ERROR.
    Repite el ciclo mientras queden errores y el usuario confirme reintentar.
    """
    lock = asyncio.Lock()

    while True:
        pendientes = []
        for idx, row in df_proceso.iterrows():
            oficio_autoridad = str(row.get("Oficio Autoridad", ""))
            area = str(row.get("Area", ""))
            for clasificacion, col_url in COLUMNS_URL:
                if str(row.get(clasificacion, "")).strip() != "ERROR":
                    continue
                url = row.get(col_url)
                if pd.notna(url) and isinstance(url, str) and url.strip():
                    pendientes.append((idx, clasificacion, url, oficio_autoridad, area))

        if not pendientes:
            print("    [INFO] No hay registros con errores para reintentar.")
            break

        respuesta = (await asyncio.to_thread(input, "    ¿Volver a intentar los errores? [s/n]: ")).strip().lower()
        print("\n")
        if respuesta not in {"s", "si", "sí", "y", "yes"}:
            print("    [INFO] Se omite el reintento de archivos con errores.")
            break

        errores = await _ejecutar_descargas(
            pendientes, cookie_dict, df_proceso, semaforo, lock, desc="    Reintentando"
        )
        await guardar_incremental_csv(df_proceso, DESCARGAS_TEMPORAL, lock)
        print(f"\n    [SUCCESS] Reintento completado. Errores restantes: {errores}")

    return ( df_proceso, errores )


async def ejecutar_automatizacion(
    usuario: str,
    password: str,
    fecha_inicio: str,
    fecha_fin: str,
    areas: Optional[List[str]] = None,
) -> Optional[pd.DataFrame]:
    """
    Navega al portal CNBV, extrae la tabla mediante JS y ejecuta las descargas.
    """
    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            channel="chrome"
        )
        context = await browser.new_context(accept_downloads=True, ignore_https_errors=True)
        page = await context.new_page()

        try:
            # --- Login ---
            await page.goto(URL_CNBV_LOGIN)
            await page.fill("#ctl00_DefaultPlaceholder_textBoxUser", usuario)
            await page.fill("#ctl00_DefaultPlaceholder_textBoxPassword", password)
            await page.click("#ButtonValidate")
            await page.wait_for_load_state("networkidle")

            playwright_cookies = await context.cookies()
            cookie_dict = {cookie["name"]: cookie["value"] for cookie in playwright_cookies}

            # --- Validar áreas ---
            selected_areas = [a for a in (areas or OPCIONES_AREAS) if a in OPCIONES_AREAS]
            if not selected_areas:
                print(f"    [INFO] No se encontró ninguna área válida. Se usarán todas las áreas disponibles.")
                selected_areas = list(OPCIONES_AREAS)

            # --- Consulta por área ---
            dataframes_por_area: List[pd.DataFrame] = []

            for area in selected_areas:
                await page.goto(URL_CNBV_PUBLICADOS)
                await page.select_option("#ctl00_DefaultPlaceholder_ComboBoxAreas", label=area)
                await page.select_option("#ctl00_DefaultPlaceholder_ComboBoxEstatusOficio", label="Todos")
                await page.fill("#ctl00_DefaultPlaceholder_TextFechaPublicacion1", fecha_inicio)
                await page.fill("#ctl00_DefaultPlaceholder_TextFechaPublicacion2", fecha_fin)
                await page.click("#ctl00_DefaultPlaceholder_ButtonQuery")

                try:
                    await page.wait_for_selector("#ctl00_DefaultPlaceholder_GridResult", timeout=30_000)
                    print(f"    Tabla consultada: {area}")

                    try:
                        await page.wait_for_load_state("networkidle", timeout=15_000)
                    except Exception:
                        pass

                    # Esperar a que la tabla se estabilice
                    filas_locator = page.locator("#ctl00_DefaultPlaceholder_GridResult tr")
                    conteo_previo = 0
                    estabilidad = 0
                    max_intentos = 30
                    intentos = 0
                    while estabilidad < 5 and intentos < max_intentos:
                        await page.wait_for_timeout(1000)
                        conteo_actual = await filas_locator.count()
                        if conteo_actual == conteo_previo and conteo_actual > 1:
                            estabilidad += 1
                        else:
                            estabilidad = 0
                            conteo_previo = conteo_actual
                        intentos += 1

                except PlaywrightTimeoutError:
                    print(f"    → No se encontraron datos para '{area}'. Continuando con la siguiente área.")
                    continue

                df_area = await extraer_datos_tabla_js(page)
                if df_area.empty:
                    print(f"    → No se encontraron registros para '{area}'.")
                    continue

                df_area["Area"] = area
                dataframes_por_area.append(df_area)
                print(f"        → Oficios totales: {len(df_area)} preparados.")

            if not dataframes_por_area:
                print(f"    [INFO] No se encontraron registros en ninguna de las áreas seleccionadas.")
                return None

            df_proceso = pd.concat(dataframes_por_area, ignore_index=True)
            total_oficios = len(df_proceso)

            for col_check, _ in COLUMNS_URL:
                if col_check not in df_proceso.columns:
                    df_proceso[col_check] = "PENDIENTE"

            await guardar_incremental_csv(df_proceso, DESCARGAS_TEMPORAL)

            semaforo = asyncio.Semaphore(WORKS_DOWNLOADS)
            lock_csv = asyncio.Lock()

            pendientes = []
            for idx, row in df_proceso.iterrows():
                oficio_autoridad = str(row.get("Oficio Autoridad", ""))
                area = str(row.get("Area", ""))
                for clasificacion, col_url in COLUMNS_URL:
                    url = str(row.get(col_url, "") or "").strip()
                    if url:
                        pendientes.append((idx, clasificacion, url, oficio_autoridad, area))
                    else:
                        df_proceso.at[idx, clasificacion] = "SIN_URL"

            total_descargas = len(pendientes)
            print(f"\n    [OK] Total oficios: {total_oficios}")
            print(f"    [OK] Total archivos: {total_descargas}\n")

            errores = 0
            if pendientes:
                errores = await _ejecutar_descargas(
                    pendientes, cookie_dict, df_proceso, semaforo, lock_csv, desc="    Descargando"
                )
                await guardar_incremental_csv(df_proceso, DESCARGAS_TEMPORAL, lock_csv)
            else:
                print("No se encontraron URLs válidas para descargar.")

            # --- Reintento de errores en bucle ---
            if errores > 0:
                print(f"    [INFO] {errores} archivos tuvieron error.")
                df_proceso, count_errores = await reintentar_descargas_errores(cookie_dict, df_proceso, semaforo)
                errores = count_errores

            # --- Exportar a Excel ---
            if os.path.exists(DESCARGAS_TEMPORAL):
                try:
                    if os.path.getsize(DESCARGAS_TEMPORAL) > 0:
                        df_final = pd.read_csv(DESCARGAS_TEMPORAL, dtype=str, encoding="utf-8-sig")
                        df_final.to_excel(ARCHIVO_LAYOUT_DESCARGAS, index=False)

                        columnas_descarga = [col for col in ["Oficio", "Req", "XML"] if col in df_final.columns]
                        archivos_descargados = int(df_final[columnas_descarga].eq("OK").sum().sum()) if columnas_descarga else 0

                        print(f"\n    [+] Archivos descargados con éxito: {archivos_descargados}")
                        print(f"    [-] Errores finales: {errores}")
                        os.remove(DESCARGAS_TEMPORAL)
                    else:
                        print("    [INFO] El archivo temporal quedó vacío.")
                except Exception as exc:
                    print(f"    [ERROR] Al convertir a Excel: {exc}")
            else:
                print("    [INFO] No se encontraron resultados para exportar.")

            return ARCHIVO_LAYOUT_DESCARGAS

        except Exception as exc:
            print(f"[ERROR] Error crítico durante la automatización: {exc}")
            return None

        finally:
            await context.close()
            await browser.close()


# ---------------------------------------------------------------------------
# Entry point del módulo
# ---------------------------------------------------------------------------

def download_files_cnbv(
        fecha_inicio: str, 
        fecha_fin: str, 
        forzar_limpio: bool = False, 
        areas: Optional[List[str]] = None
    ) -> str | None:

    """
    Orquesta el proceso completo de descarga de archivos del portal CNBV.

    Args:
        fecha_inicio: Fecha de inicio en formato 'AAAA-MM-DD'.
        fecha_fin:    Fecha de fin en formato 'AAAA-MM-DD'.
        forzar_limpio: Si es True, ignora el checkpoint anterior y empieza de cero.

    Returns:
        Ruta del archivo Excel de resultados, o None si no hubo datos que exportar.
    """
    usuario, password = cargar_credenciales()
    preparar_entorno(limpiar_todo=forzar_limpio)

    # Si forzar limpio, borramos el checkpoint explícitamente
    if forzar_limpio and os.path.exists(ARCHIVO_CHECKPOINT):
        os.remove(ARCHIVO_CHECKPOINT)

    ruta_excel = asyncio.run(
        ejecutar_automatizacion(
            usuario, 
            password, 
            fecha_inicio, 
            fecha_fin,
            areas
        )
    )

    return ruta_excel