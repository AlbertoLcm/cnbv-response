"""
Punto de entrada del proyecto cnbv-response-automation.

Recopila todas las entradas del usuario AL INICIO (sin interrupciones),
luego orquesta las tres etapas del flujo de forma desatendida:

    1. Descarga de archivos (carátulas + XMLs) del portal CNBV.
    2. Enriquecimiento del layout con el Folio SUGO (portal interno).
    3. Extracción de datos y generación de documentos Word SITI/BBVA.
"""

import asyncio
import getpass
import json
import platform
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Tuple, Optional

import pandas as pd
from tqdm import tqdm

from app.config import (
    COLUMNAS_CON_SUGO,
    FOLDER_DOCUMENTS,
    FOLDER_GENERATES,
    ARCHIVO_CREDENCIALES,
    FOLDER_SITI_DOCS,
    OUTPUT_EXCEL,
    OUTPUT_JSON,
    ARCHIVO_LAYOUT_DESCARGAS,
    OUTPUT_TEMPORAL,
    FOLDER_SITI_DOCS_ESPECIALES,
    FOLDER_SITI_DOCS_HACENDARIO_INS,
    FOLDER_SITI_DOCS_HACENDARIO_INF,
    FOLDER_SITI_DOCS_ESPECIALES_NEGATIVAS
)
from app.utils import print_banner_ascii
from app.rpa.cnbv_downloader import download_files_cnbv
from app.rpa.sugo_enricher import enrich_layout_with_folio_sugo
from app.extractor.data_exporter import extract_data_folios_to_json
from app.document.word_generator import (
    generar_plantilla_general,
    generar_plantilla_amparos,
    generar_plantilla_judicial,
    generar_plantilla_amparos_judiciales,
    generar_plantilla_opis,
    generar_plantilla_amparos_opis,
    generar_plantilla_amparos_judiciales_especiales,
    generar_plantilla_judicial_especiales,
    generar_plantilla_opis_especiales,
    generar_plantilla_hacendario,
    generar_plantilla_hacendario_inf,
    generar_plantilla_judicial_especiales_negativas,
    generar_plantilla_judicial_opis_negativas
)


# ---------------------------------------------------------------------------
# Helpers de logging
# ---------------------------------------------------------------------------
def imprimir_resumen_final(OUTPUT_EXCEL, OUTPUT_JSON, FOLDER_SITI_DOCS, tiempo_total):
    VERDE = '\033[92m'
    CYAN = '\033[96m'
    AMARILLO = '\033[93m'
    BOLD = '\033[1m'
    RESET = '\033[0m'
    
    print(f"\n{VERDE}{BOLD}  PROCESO COMPLETADO CON ÉXITO {RESET}")
    print(f"{VERDE}━" * 50 + f"{RESET}")
    print(f"  {BOLD}Excel SUGO{RESET}    →  {CYAN}{OUTPUT_EXCEL}{RESET}")
    print(f"  {BOLD}JSON datos{RESET}    →  {CYAN}{OUTPUT_JSON}{RESET}")
    print(f"  {BOLD}Docs Word{RESET}     →  {CYAN}{FOLDER_SITI_DOCS}{RESET}")
    print(f"  {BOLD}Tiempo total{RESET}  →  {AMARILLO}{tiempo_total}{RESET}")
    print(f"{VERDE}━" * 50 + f"{RESET}\n")

def _seccion(titulo: str) -> None:
    ts = datetime.now().strftime("%H:%M:%S")
    CYAN = '\033[96m'
    GRIS = '\033[90m'
    BOLD = '\033[1m'
    RESET = '\033[0m'
    linea = "━" * (len(titulo) + 15)
    print(f"\n{GRIS}[{ts}]{RESET} {CYAN}{BOLD}✦ {titulo.upper()} {RESET}")
    print(f"{CYAN}{linea}{RESET}")

def _ok(msg: str) -> None: print(f"    [OK]  {msg}")
def _info(msg: str) -> None: print(f"    [INFO]   {msg}")
def _warn(msg: str) -> None: print(f"    [WARN]   {msg}")
def _error(msg: str) -> None: print(f"    [ERROR]  {msg}")
def _elapsed(segundos: float) -> str:
    m, s = divmod(int(segundos), 60)
    return f"{m}m {s}s" if m else f"{s}s"

# ---------------------------------------------------------------------------
# Recopilación de entradas y validación
# ---------------------------------------------------------------------------

def _pedir_fecha(mensaje: str) -> Tuple[datetime, str]:
    while True:
        raw = input(f"  {mensaje}").strip()
        try:
            return datetime.strptime(raw, "%Y-%m-%d"), raw
        except ValueError:
            _warn("Formato incorrecto. Usa AAAA-MM-DD  (ej: 2024-03-15)")

def recopilar_inputs() -> Dict[str, str]:
    print("\n  Ingresa los datos necesarios para el proceso completo.")
    print("  El sistema correrá sin interrupciones una vez que confirmes.\n")
    print("  📅  Rango de fechas para búsqueda en el portal CNBV")
    print("      Formato: AAAA-MM-DD\n")

    fecha_inicio_obj, fecha_inicio_str = _pedir_fecha("Fecha INICIO: ")
    while True:
        fecha_fin_obj, fecha_fin_str = _pedir_fecha("Fecha FIN:    ")
        if fecha_fin_obj >= fecha_inicio_obj: break
        _warn("La fecha de fin debe ser igual o posterior a la de inicio.")

    print("\n  🔐  Credenciales del portal interno SUGO\n")
    sugo_user = input("  Usuario SUGO:     ").strip()
    sugo_pass = getpass.getpass("  Contraseña SUGO: ").strip()

    print("\n  ------------ Resumen de configuración ------------")
    print(f"  Período CNBV : {fecha_inicio_str}  →  {fecha_fin_str}")
    print(f"  Usuario SUGO : {sugo_user}")
    print("  ----------------------------------------------------")

    if input("\n  ¿Iniciar proceso? [S/n]: ").strip().lower() not in ("", "s", "si", "sí", "y", "yes"):
        print("\n  Proceso cancelado por el usuario.")
        sys.exit(0)

    return {"fecha_inicio": fecha_inicio_str, "fecha_fin": fecha_fin_str, "sugo_user": sugo_user, "sugo_pass": sugo_pass}

def _validar_layout_sugo(excel_path: str) -> Optional[pd.DataFrame]:
    try:
        df = pd.read_excel(excel_path, dtype=str).fillna("")
    except Exception as exc:
        _error(f"No se pudo leer '{excel_path}': {exc}")
        sys.exit(1)

    faltantes = [c for c in COLUMNAS_CON_SUGO if c not in df.columns]
    if faltantes:
        _error(f"El layout no tiene las columnas requeridas: {', '.join(faltantes)}")
        sys.exit(1)

    sin_folio = df["Folio Sugo"].isna() | (df["Folio Sugo"].astype(str).str.strip() == "")
    if sin_folio.any():
        _error(f"{len(df[sin_folio])} registro(s) sin 'Folio Sugo'")
        if input("\n  ¿Deseas volver a ejecutar la extracción SUGO con el archivo temporal generado? [S/n]: ").strip().lower() in ("", "s", "si", "sí", "y", "yes"):
            return None
        sys.exit("Proceso detenido: faltan datos en 'Folio Sugo'.")

    _ok(f"Layout validado — {len(df)} registros con Folio SUGO completo.")
    return df


# ---------------------------------------------------------------------------
# Mapeo y Extracción de Clientes (Lógica unificada y optimizada)
# ---------------------------------------------------------------------------

def _obtener_fecha_hoy() -> str:
    meses = {1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto", 9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"}
    ahora = datetime.now()
    return f"{ahora.day} de {meses[ahora.month]} de {ahora.year}"

def _procesar_clientes(oficio: dict, area: str, tipo_doc: str) -> List[dict]:
    """Helper global para extraer clientes aplicando las reglas específicas por plantilla."""
    xml = oficio.get("xml_extraido", {}) or {}
    solicitud_partes = xml.get("SolicitudPartes", [])
    clientes = []

    # Configuración de variables predeterminadas dependiendo del tipo de documento
    defaults = {
        'normal':         {"estatus": "Bloqueada", "caracter": "Titular", "saldo": "$", "moneda": "MXN", "tipo_cta": "Cuenta de "},
        'especial':       {"estatus": "", "caracter": "", "saldo": "", "moneda": "", "tipo_cta": "Cuenta"},
        'hacendario_ins': {"estatus": "", "caracter": "", "saldo": "", "moneda": "", "tipo_cta": "Cuenta de "},
        'hacendario_inf': {"estatus": "", "caracter": "", "saldo": "$", "moneda": "MXN", "tipo_cta": "Cuenta de "}
    }
    cfg = defaults.get(tipo_doc, defaults['normal'])

    for solicitud in xml.get("SolicitudesEspecificas", []):
        for p_data in solicitud.get("PersonasSolicitud", []):
            
            tipo_persona = str(p_data.get("Persona", "")).upper()
            if not tipo_persona or tipo_persona == "NONE":
                tipo_persona = "FISICA"
                for parte in solicitud_partes:
                    if parte.get("Nombre") == p_data.get("Nombre") and parte.get("Paterno") == p_data.get("Paterno"):
                        tipo_persona = str(parte.get("Persona", "FISICA")).upper()
                        break
            
            nombre = p_data.get("Nombre", "NO ENCONTRADO") or ""
            paterno = p_data.get("Paterno", "") or ""
            materno = p_data.get("Materno", "") or ""
            rfc = p_data.get("Rfc", "SIN RFC") or "SIN RFC"
            comp = p_data.get("Complementarios", "") or ""
            dom = p_data.get("Domicilio", "") or ""

            # Se corrige la indentación de este bloque para que ocurra DENTRO del for p_data
            if "MORAL" in tipo_persona:
                nombre_completo = nombre.strip()
            else:
                nombre_completo = " ".join(p.strip() for p in [nombre, paterno, materno] if p and p.strip() and p.strip() != "NO ENCONTRADO")
            
            if not nombre_completo:
                nombre_completo = "NO ENCONTRADO"

            # Se corrige .get(x, y) a .get(x) or y
            cuenta = {
                "no_cuenta": "",
                "tipo_cuenta": cfg["tipo_cta"],
                "estatus_cuenta": oficio.get("Estatus") or cfg["estatus"],
                "caracter_cuenta": oficio.get("Carácter") or cfg["caracter"],
                "sucursal": "",
                "saldo": oficio.get("Saldo") or cfg["saldo"],
                "moneda": oficio.get("Moneda") or cfg["moneda"]
            }

            cliente = {"nombre": nombre_completo, "rfc": rfc, "cuentas": [cuenta]}

            if tipo_doc == 'normal':
                cliente["observaciones"] = f"No registra cotitulares.\nNo registra servicio de nómina vigente.\n{comp}" if area == "Judicial" else ""
            else:
                if not (tipo_doc in ['hacendario_ins', 'hacendario_inf'] and area != "Judicial"):
                    cliente["observaciones"] = f"CURP:{comp}\n Domicilio:{dom}"

            clientes.append(cliente)

    # Se corrige el array vacío por defecto añadiendo una cuenta vacía con la configuración cfg
    if not clientes:
        cuenta_vacia = {
            "no_cuenta": "",
            "tipo_cuenta": cfg["tipo_cta"],
            "estatus_cuenta": oficio.get("Estatus") or cfg["estatus"],
            "caracter_cuenta": oficio.get("Carácter") or cfg["caracter"],
            "sucursal": "",
            "saldo": oficio.get("Saldo") or cfg["saldo"],
            "moneda": oficio.get("Moneda") or cfg["moneda"]
        }
        clientes.append({"nombre": "NO ENCONTRADO", "rfc": "SIN RFC", "observaciones": "", "cuentas": [cuenta_vacia]})

    return clientes

def _generar_variables_base(oficio: dict, area: str, clasificacion: str, clientes: list, folio_jud: str, vaciar_folio: bool = False) -> dict:
    """Retorna el esquema estructural idéntico a todos los documentos base."""
    return {
        "oficio":           oficio.get("Oficio", ""),
        "area":             area,
        "expediente":       oficio.get("Expediente", "") if area == "Judicial" or area == "Hacendario" else "",
        "folio":            "" if vaciar_folio else (folio_jud if area == "Judicial" else oficio.get("Expediente", "")),
        "expediente_corto": oficio.get("Expediente_Corto", ""),
        "autoridad":        oficio.get("autoridad_extraida", ""),
        "tipo_respuesta":   "Total",
        "tipo_asunto":      clasificacion,
        "clientes":         clientes,
        "observaciones":    "",
        "obs_adicionales":  "",
        "variable_dof":     oficio.get("Folio_Sugo", ""),
    }

def _generar_variables_base_neg(oficio: dict, area: str, clasificacion: str, clientes: list, folio_jud: str, vaciar_folio: bool = False) -> dict:
    """Retorna el esquema estructural idéntico a todos los documentos base."""
    return {
        "oficio":           oficio.get("Oficio", ""),
        "area":             area,
        "expediente":       "",
        "folio":            oficio.get("Expediente", ""),
        "expediente_corto": oficio.get("Expediente_Corto", ""),
        "autoridad":        oficio.get("autoridad_extraida", ""),
        "tipo_respuesta":   "Total",
        "tipo_asunto":      clasificacion,
        "clientes":         clientes,
        "observaciones":    "",
        "obs_adicionales":  "",
        "variable_dof":     oficio.get("Folio_Sugo", ""),
    }

# ---------------------------------------------------------------------------
# Preparación de variables de Word 
# ---------------------------------------------------------------------------

def _preparar_variables_word(oficio: dict) -> Tuple[str, dict, str]:
    area = oficio.get("Area", "")
    clasificacion = oficio.get("Clasificacion", "")
    folio_jud = (oficio.get("xml_extraido", {}) or {}).get("DatosGenerales", {}).get("Cnbv_Folio", "")
    ref_1 = (oficio.get("xml_extraido", {}) or {}).get("DatosGenerales", {}).get("Referencia1", "") 
    
    clientes = _procesar_clientes(oficio, area, 'normal')
    variables = _generar_variables_base(oficio, area, clasificacion, clientes, folio_jud, vaciar_folio=False)

    if area == "Aseguramiento":
        if 'Amparo' in clasificacion: return 'Amparo', variables, area
        if 'Desbloqueo' in clasificacion:
            variables["obs_adicionales"] = "Se procede a dejar sin efecto el oficio de embargo requerido en el presente"
        elif 'Aseguramiento' in clasificacion:
            nombres = [c.get("nombre") for c in clientes if c.get("nombre") != "NO ENCONTRADO"]
            variables["obs_adicionales"] = ""
        else:
            variables["obs_adicionales"] = ""
        return 'general', variables, area

    elif area == "Judicial":
        if 'Amparo' in clasificacion: return 'Amparo', variables, area
        if 'Aseguramiento' in clasificacion:
            variables["obs_adicionales"] = f"EXP {ref_1}\nEs oportuno hacer de su conocimiento que la citada cuenta se localizó con el nombre y RFC que han quedado precisados, dejando a su consideración el manejo de la información proporcionada. Asimismo, la cuenta se bloquea únicamente para cargos. El cliente arriba citado no tiene más cuentas registradas. En caso de requerir mayor información y/o documentación del cliente citado, deberá especificar con precisión la de su interés."
        elif 'Desbloqueo' in clasificacion:
            variables["obs_adicionales"] = "Se procede a dejar sin efecto el oficio de embargo requerido en el presente"
        return 'Judicial', variables, area

    elif area == "Operaciones Ilícitas":
        if 'Amparo' in clasificacion: return 'Amparo', variables, area
        if 'Aseguramiento' in clasificacion:
            nombres = [c.get("nombre") for c in clientes if c.get("nombre") != "NO ENCONTRADO"]
            variables["obs_adicionales"] = f"Se incluye en la LISTA DE PERSONAS BLOQUEADAS a {', '.join(nombres)} por lo que se suspende la realización de cualquier acto, operación o servicio a nombre de la(s) persona(s).\n\nEn acatamiento a lo instruido hacemos de su conocimiento que con fecha {_obtener_fecha_hoy()} se iniciaron las gestiones internas pertinentes para proceder con la notificación de la inclusión a la lista de personas bloqueadas, de lo cual anexamos el/los formato(s) “acuse de recibo”  con el/los que se estará dando seguimiento a la notificación, sin embargo, manifestamos nuestra imposibilidad para realizar la notificación en el plazo de 24 horas, toda vez que dicha gestión conlleva la intervención de diversos procesos internos de disciplina, auditoría y logística; motivo por el cual resulta insuficiente el término para completar las gestiones."
            return 'Aseguramiento', variables, area
        elif 'Desbloqueo' in clasificacion:
            variables["obs_adicionales"] = "Se procede a dejar sin efecto el oficio de embargo requerido en el presente"
            return 'Desbloqueo', variables, area
        
        return 'Desconocido', variables, area

    else:
        return 'Desconocido', variables, area

    return 'Desconocido', {}, area

def _preparar_variables_word_especiales(oficio: dict) -> Tuple[str, dict, str]:
    area = oficio.get("Area", "")
    clasificacion = oficio.get("Clasificacion", "")
    clientes = _procesar_clientes(oficio, area, 'especial')
    variables = _generar_variables_base(oficio, area, clasificacion, clientes, "", vaciar_folio=True)

    msj_info = "Lo anterior conforme a la información proporcionada por el área de Atención a Autoridades de esta Institución y en términos de lo estipulado por el artículo 5, 19 de la Ley de la Comisión Nacional Bancaria y de Valores, los artículos 97 y 142 de la Ley de Instituciones de Crédito, en relación con el artículo 2, fracción V, inciso a), artículo 9, fracción I de las “Disposiciones de carácter general que establecen el procedimiento para la atención de los requerimientos de información y documentación que las autoridades competentes formulan a las entidades financieras sujetas a la supervisión de la Comisión Nacional Bancaria y de Valores, por conducto de ésta” y artículo 6 de las Disposiciones de carácter general aplicables a los requerimientos de información que formulen las autoridades a que se refieren los artículos 142 de la Ley de Instituciones de Crédito, 34 de la Ley de Ahorro y Crédito Popular, 44 de la Ley de Uniones de Crédito, 69 de la Ley para Regular las Actividades de las Sociedades Cooperativas de Ahorro y Préstamo y 55 de la Ley de Fondos de Inversión, siendo el uso y divulgación de la Comisión Nacional Bancaria y de Valores, su absoluta responsabilidad."

    if area == "Judicial":
        if 'Amparo' in clasificacion: return 'Amparo', variables, area
        if 'Aseguramiento' in clasificacion:
            variables["obs_adicionales"] = "Es oportuno hacer de su conocimiento que la citada cuenta se localizó con el nombre y RFC que han quedado precisados, dejando a su consideración el manejo de la información proporcionada. Asimismo, la cuenta se bloquea únicamente para cargos. El cliente arriba citado no tiene más cuentas registradas. En caso de requerir mayor información y/o documentación del cliente citado, deberá especificar con precisión la de su interés."
        elif 'Desbloqueo' in clasificacion:
            variables["obs_adicionales"] = "Se procede a dejar sin efecto el oficio de embargo requerido en el presente"
        else:
            variables.update({"tipo_asunto": "Información", "obs_adicionales": msj_info})
        return 'Judicial', variables, area

    elif area == "Operaciones Ilícitas":
        if 'Amparo' in clasificacion: return 'Amparo', variables, area
        if 'Aseguramiento' in clasificacion:
            nombres = [c.get("nombre") for c in clientes if c.get("nombre") != "NO ENCONTRADO"]
            variables["obs_adicionales"] = f"Se incluye en la LISTA DE PERSONAS BLOQUEADAS a {', '.join(nombres)} por lo que se suspende la realización de cualquier acto, operación o servicio a nombre de la(s) persona(s).\n\n En acatamiento a lo instruido hacemos de su conocimiento que con fecha {_obtener_fecha_hoy()} se iniciaron las gestiones internas pertinentes para proceder con la notificación de la inclusión a la lista de personas bloqueadas, de lo cual anexamos el/los formato(s) “acuse de recibo”  con el/los que se estará dando seguimiento a la notificación, sin embargo, manifestamos nuestra imposibilidad para realizar la notificación en el plazo de 24 horas, toda vez que dicha gestión conlleva la intervención de diversos procesos internos de disciplina, auditoría y logística; motivo por el cual resulta insuficiente el término para completar las gestiones."
            return 'Aseguramiento', variables, area
        elif 'Desbloqueo' in clasificacion:
            variables["obs_adicionales"] = "Se procede a dejar sin efecto el oficio de embargo requerido en el presente"
            return 'Desbloqueo', variables, area
        elif 'Desconocido' in clasificacion:
            variables.update({"tipo_asunto": "Información", "obs_adicionales": msj_info})
            return 'Desconocido', variables, area

    return 'Desconocido', {}, area

def _preparar_variables_word_especiales_negativa(oficio: dict) -> Tuple[str, dict, str]:
    area = oficio.get("Area", "")
    clasificacion = oficio.get("Clasificacion", "")
    clientes = _procesar_clientes(oficio, area, 'especial')
    variables = _generar_variables_base(oficio, area, clasificacion, clientes, "", vaciar_folio=True) if area == "Judicial" else _generar_variables_base_neg(oficio, area, clasificacion, clientes, "", vaciar_folio=True)

    nombre_cliente = clientes[0]['nombre'] if clientes else 'NO ENCONTRADO'
    msj_comun = f"Nos permitimos comunicarles que nos encontramos imposibilitados para atender sus solicitudes toda vez que es indispensable nos proporcionen datos para particularizar la identidad de {nombre_cliente} como son sus R.F.C. con homoclave, a fin de proceder de conformidad con lo requerido, preservando el secreto financiero tutelado en el Artículo 142 de la Ley de Instituciones de Crédito."

    if area == "Judicial":
        if 'Amparo' in clasificacion: return 'Amparo', variables, area
        
        variables["observaciones"] = msj_comun
        variables.update({"tipo_respuesta":"Aclaración", "tipo_asunto": "Información", "obs_adicionales": msj_comun})
        
        return 'Judicial', variables, area

    elif area == "Operaciones Ilícitas":
        if 'Amparo' in clasificacion: return 'Amparo', variables, area
        
        variables["observaciones"] = msj_comun
        variables.update({"tipo_respuesta":"Aclaración", "tipo_asunto": "Información", "obs_adicionales": msj_comun})
        
        return 'Operaciones Ilícitas', variables, area

    return 'Desconocido', {}, area

def _preparar_variables_word_hacendario_insumos(oficio: dict) -> Tuple[str, dict, str]:
    area, clasificacion = oficio.get("Area", ""), oficio.get("Clasificacion", "")
    clientes = _procesar_clientes(oficio, area, 'hacendario_ins')
    
    if area == "Hacendario" and "Desconocido" in clasificacion:
        variables = _generar_variables_base(oficio, area, "Información", clientes, "", vaciar_folio=True)
        variables["obs_adicionales"] = "Se proporciona la información y/o documentación solicitada por la autoridad competente en atención a las disposiciones aplicables señaladas en su requerimiento, en términos de los artículos 142 y 97 de la Ley de Instituciones de Crédito; siendo el uso y divulgación de la misma responsabilidad de la autoridad solicitante."
        return 'Desconocido', variables, area
    return 'Desconocido', {}, area

def _preparar_variables_word_hacendario_informativa(oficio: dict) -> Tuple[str, dict, str]:
    area, clasificacion = oficio.get("Area", ""), oficio.get("Clasificacion", "")
    clientes = _procesar_clientes(oficio, area, 'hacendario_inf')
    
    if area == "Hacendario" and "Desconocido" in clasificacion:
        variables = _generar_variables_base(oficio, area, "Información", clientes, "", vaciar_folio=True)
        variables["obs_adicionales"] = "El cliente arriba citado, NO cuenta con el servicio de cajas de seguridad.\nSe proporciona la información y/o documentación solicitada por la autoridad competente en atención a las disposiciones aplicables señaladas en su requerimiento, en términos de los artículos 142 y 97 de la Ley de Instituciones de Crédito; siendo el uso y divulgación de la misma responsabilidad de la autoridad solicitante."
        return 'Desconocido', variables, area
    return 'Desconocido', {}, area


# ---------------------------------------------------------------------------
# Gestor Maestro de Documentos Word
# ---------------------------------------------------------------------------

def _ejecutar_generacion_masiva(json_path: str, dir_salida: str, callback_router) -> None:
    """Motor genérico que abstrae el manejo de JSON, tqdm y excepciones para evitar repetirlo."""
    try:
        with open(json_path, "r", encoding="utf-8") as f:
            data = json.load(f)
    except Exception as e:
        _error(f"Error al leer '{json_path}': {e}")
        sys.exit(1)

    if not data:
        _warn("El archivo JSON está vacío. No hay documentos que generar.")
        return

    print(f"\n    [OK] Total de oficios detectados: {len(data)}\n")
    barra = tqdm(data, desc="    Generando Informes", colour="blue", bar_format="{l_bar}{bar}| {n_fmt}/{total_fmt} [{elapsed}<{remaining}]")
    dir_salida_path = str(Path(dir_salida))
    
    generados = 0
    errores = 0
    omitidos = 0

    for oficio in barra:
        folio = oficio.get("Folio_Sugo", "Desconocido")
        try:
            procesado, exito = callback_router(oficio, dir_salida_path)
            
            # Si el documento no pertenece a esta iteración (ej. Hacendario en el generador general)
            if not procesado:
                omitidos += 1
                continue
                
            if exito:
                generados += 1
            else: 
                errores += 1
                tqdm.write(f"  [WARN] Retorno nulo o falso. No se generó doc para: '{folio}'")
                
        except Exception as e:
            errores += 1
            tqdm.write(f"  [ERROR] Excepción al generar doc para '{folio}': {e}")

    total_esperado = len(data) - omitidos
    print(f"\n    [OK] Documentos generados con éxito: {generados}/{total_esperado}.")
    if errores: 
        print(f"    [WARN] {errores} documento(s) con error — revisa los avisos anteriores.")


def _generar_documentos(json_path: str, dir_salida: str) -> None:
    def _rutear(oficio, path):
        tipo_plantilla, vars_dict, area = _preparar_variables_word(oficio)
        if area == "Aseguramiento": 
            ruta = generar_plantilla_amparos(vars_dict, dir_salida=path) if tipo_plantilla == 'Amparo' else generar_plantilla_general(vars_dict, dir_salida=path)
            return True, bool(ruta)
        if area == "Judicial": 
            ruta = generar_plantilla_amparos_judiciales(vars_dict, dir_salida=path) if tipo_plantilla == 'Amparo' else generar_plantilla_judicial(vars_dict, dir_salida=path)
            return True, bool(ruta)
        if area == "Operaciones Ilícitas": 
            ruta = generar_plantilla_amparos_opis(vars_dict, dir_salida=path) if tipo_plantilla == 'Amparo' else generar_plantilla_opis(vars_dict, dir_salida=path)
            return True, bool(ruta)
        return False, False
    _ejecutar_generacion_masiva(json_path, dir_salida, _rutear)


def _generar_documentos_especiales(json_path: str, dir_salida: str) -> None:
    def _rutear(oficio, path):
        tipo_plantilla, vars_dict, area = _preparar_variables_word_especiales(oficio)
        if area == "Judicial": 
            ruta = generar_plantilla_amparos_judiciales_especiales(vars_dict, dir_salida=path) if tipo_plantilla == 'Amparo' else generar_plantilla_judicial_especiales(vars_dict, dir_salida=path)
            return True, bool(ruta)
        if area == "Operaciones Ilícitas": 
            ruta = generar_plantilla_amparos_opis(vars_dict, dir_salida=path) if tipo_plantilla == 'Amparo' else generar_plantilla_opis_especiales(vars_dict, dir_salida=path)
            return True, bool(ruta)
        return False, False
    _ejecutar_generacion_masiva(json_path, dir_salida, _rutear)


def _generar_documentos_especiales_negativas(json_path: str, dir_salida: str) -> None:
    def _rutear(oficio, path):
        tipo_plantilla, vars_dict, area = _preparar_variables_word_especiales_negativa(oficio)
        if area == "Judicial": 
            ruta = generar_plantilla_judicial_especiales_negativas(vars_dict, dir_salida=path)
            return True, bool(ruta)

        if area == "Operaciones Ilícitas":
            ruta = generar_plantilla_judicial_opis_negativas(vars_dict, dir_salida=path)
            return True, bool(ruta)
        return False, False
    _ejecutar_generacion_masiva(json_path, dir_salida, _rutear)



def _generar_documentos_hacendarios_insumos(json_path: str, dir_salida: str) -> None:
    def _rutear(oficio, path):
        tipo_plantilla, vars_dict, area = _preparar_variables_word_hacendario_insumos(oficio)
        if area == "Hacendario":
            ruta = generar_plantilla_hacendario(vars_dict, dir_salida=path)
            return True, bool(ruta)
        return False, False
    _ejecutar_generacion_masiva(json_path, dir_salida, _rutear)


def _generar_documentos_hacendarios_informativas(json_path: str, dir_salida: str) -> None:
    def _rutear(oficio, path):
        tipo_plantilla, vars_dict, area = _preparar_variables_word_hacendario_informativa(oficio)
        if area == "Hacendario":
            ruta = generar_plantilla_hacendario_inf(vars_dict, dir_salida=path)
            return True, bool(ruta)
        return False, False
    _ejecutar_generacion_masiva(json_path, dir_salida, _rutear)

# ---------------------------------------------------------------------------
# Punto de entrada
# ---------------------------------------------------------------------------

def main() -> None:
    print_banner_ascii()

    _seccion("Configuración inicial")
    _info(f"Credenciales CNBV: {ARCHIVO_CREDENCIALES}")
    _info(f"Carpeta de resultados: {FOLDER_GENERATES}")
    inputs = recopilar_inputs()

    tiempo_total_inicio = time.time()

    # =========================================================================
    # ETAPA 1: Descarga CNBV
    # =========================================================================

    _seccion("Etapa 1 / 3  —  Descarga portal CNBV")
    t0 = time.time()

    archivo_layout = download_files_cnbv(
        fecha_inicio=inputs["fecha_inicio"],
        fecha_fin=inputs["fecha_fin"],
        forzar_limpio=True,
        #areas=["Aseguramiento", "Judicial", "Operaciones Ilícitas", "Hacendario"]
        areas=["Aseguramiento", "Judicial", "Operaciones Ilícitas"]
    )

    if not archivo_layout:
        _warn("La descarga no encontró registros en el período indicado. Fin de proceso.")
        sys.exit(0)

    _info(f"Tiempo etapa 1: {_elapsed(time.time() - t0)}")

    # =========================================================================
    # ETAPA 2: Enriquecimiento SUGO
    # =========================================================================
    
    _seccion("Etapa 2 / 3  —  Extracción Folio SUGO")
    _info(f"Iniciando sesión en SUGO: '{inputs['sugo_user']}'...")
    
    df = None

    # Bucle que permite reintentar la extracción si _validar_layout_sugo falla
    while True:
        t0_sugo = time.time()
        
        resultado_sugo = asyncio.run(
            enrich_layout_with_folio_sugo(
                excel_file=ARCHIVO_LAYOUT_DESCARGAS,
                output_excel=OUTPUT_EXCEL,
                output_csv_temporal=OUTPUT_TEMPORAL,
                user=inputs["sugo_user"],
                password=inputs["sugo_pass"],
            )
        )

        if resultado_sugo != "OK":
            _error("La extracción de Folio SUGO falló. Revisa las credenciales o conexión.")
            reintentar = input("\n  ¿Deseas volver a ejecutar la extracción SUGO? [S/n]: ").strip().lower()
            if reintentar in ("", "s", "si", "sí", "y", "yes"):
                continue
            else:
                sys.exit("Proceso detenido: SUGO no pudo abrirse.")

        _ok(f"Excel enriquecido guardado en: {OUTPUT_EXCEL}")
        _info(f"Tiempo etapa 2 (iteración actual): {_elapsed(time.time() - t0_sugo)}")

        # ── Validación del layout ────────────────────────────────────────────────
        _seccion("Validación del layout enriquecido")
        df_validado = _validar_layout_sugo(OUTPUT_EXCEL)

        if df_validado is not None:
            df = df_validado
            break 
        else:
            # El usuario eligió reintentar, se imprime mensaje y el loop vuelve a comenzar
            _info("Reanudando extracción SUGO utilizando el archivo temporal...")
            print("-" * 50)
            _seccion("Etapa 2 / 3  —  Reintento de Extracción SUGO")

    # =========================================================================
    # ETAPA 3a: Extracción Word + XML → JSON
    # =========================================================================

    _seccion("Etapa 3 / 3  —  Extracción de datos y documentos Word")
    t0_etapa3 = time.time()

    df = pd.read_excel(OUTPUT_EXCEL, dtype=str).fillna("")

    _info(f"Extrayendo datos de {len(df)} oficios desde '{FOLDER_DOCUMENTS}'...")
    extract_data_folios_to_json(
        folios_dict=df.to_dict("records"),
        folder_documents=FOLDER_DOCUMENTS,
        json_output=OUTPUT_JSON,
    )
    _ok(f"JSON de datos generado: {OUTPUT_JSON}")

    # ── ETAPA 3b: Generación de documentos Word ──────────────────────────────
    _info(f"Generando documentos Word en '{FOLDER_SITI_DOCS}'...")
    _generar_documentos(json_path=OUTPUT_JSON, dir_salida=FOLDER_SITI_DOCS)
    #_generar_documentos_especiales(json_path=OUTPUT_JSON, dir_salida=FOLDER_SITI_DOCS_ESPECIALES)
    #_generar_documentos_especiales_negativas(json_path=OUTPUT_JSON, dir_salida=FOLDER_SITI_DOCS_ESPECIALES_NEGATIVAS)
    #_generar_documentos_hacendarios_insumos(json_path=OUTPUT_JSON, dir_salida=FOLDER_SITI_DOCS_HACENDARIO_INS)
    #_generar_documentos_hacendarios_informativas(json_path=OUTPUT_JSON, dir_salida=FOLDER_SITI_DOCS_HACENDARIO_INF)
    _info(f"Tiempo etapa 3: {_elapsed(time.time() - t0_etapa3)}")

    # ── Resumen final ─────────────────────────────────────────────────────────
    tiempo_total = _elapsed(time.time() - tiempo_total_inicio)
    
    imprimir_resumen_final(OUTPUT_EXCEL, OUTPUT_JSON, FOLDER_SITI_DOCS, tiempo_total)


if __name__ == "__main__":
    if platform.system() == "Windows":
        asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

    try:
        main()
    except KeyboardInterrupt:
        print("\n\n[INFO] Ejecución interrumpida por el usuario (Ctrl+C). Saliendo...")
        sys.exit(0)
