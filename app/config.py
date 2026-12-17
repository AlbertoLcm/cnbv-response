"""
config.py
=========
Configuración central del proyecto: rutas, URLs y constantes.
Importa este módulo en lugar de definir constantes locales en cada archivo.
"""

import os

from app.paths import DIRECTORIO_TRABAJO, archivo_credenciales

# ---------------------------------------------------------------------------
# Directorios y archivos de salida
# ---------------------------------------------------------------------------
FOLDER_GENERATES: str = str(DIRECTORIO_TRABAJO / "dist")
FOLDER_DOCUMENTS: str = os.path.join(FOLDER_GENERATES, "documents")
FOLDER_SITI_DOCS: str = os.path.join(FOLDER_GENERATES, "informes_aseguramientos")
FOLDER_SITI_DOCS_ESPECIALES: str = os.path.join(FOLDER_GENERATES, "informes_especiales", "positivas")
FOLDER_SITI_DOCS_ESPECIALES_NEGATIVAS: str = os.path.join(FOLDER_GENERATES, "informes_especiales", "negativas")

FOLDER_SITI_DOCS_HACENDARIO_INS: str = os.path.join(FOLDER_GENERATES, "informes_hacendario", "insumos")
FOLDER_SITI_DOCS_HACENDARIO_INF: str = os.path.join(FOLDER_GENERATES, "informes_hacendario", "informativas")

INPUT_FILE: str = str(DIRECTORIO_TRABAJO / "layout.xlsx")
OUTPUT_EXCEL: str = os.path.join(FOLDER_GENERATES, "layout_folio_sugo.xlsx")
OUTPUT_JSON: str = os.path.join(FOLDER_GENERATES, "extract_data.json")
OUTPUT_JSON_ESPECIALES: str = os.path.join(FOLDER_GENERATES, "extract_data_especiales.json")
OUTPUT_TEMPORAL: str = os.path.join(FOLDER_GENERATES, "resultados_folio_sugo_temp.csv")

# Variables Bot descarga CNBV DOWNLOADER
ARCHIVO_LAYOUT_DESCARGAS: str = os.path.join(FOLDER_GENERATES, "layout_descargas.xlsx")
DESCARGAS_TEMPORAL: str = os.path.join(FOLDER_GENERATES, "layout_descargas.csv")
OPCIONES_AREAS = ("Hacendario", "Judicial", "Aseguramiento", "Operaciones Ilícitas")
COLUMNS_URL = [
  ("Oficio", "URL_oficio"),
#   ("Req", "URL_req"), # Omitimos la descarga del requerimiento.
  ("XML", "URL_xml")
]
WORKS_DOWNLOADS = 30

# ---------------------------------------------------------------------------
# Credenciales y resultados CNBV
# ---------------------------------------------------------------------------
ARCHIVO_CREDENCIALES: str = str(archivo_credenciales())

# ---------------------------------------------------------------------------
# Columnas esperadas en el layout Excel
# ---------------------------------------------------------------------------
COLUMNAS_REQUERIDAS: list[str] = [
    "Oficio Autoridad",
    "Expediente",
    "Publicacion",
    "Clasificacion",
    "Plazo",
    "Expediente Corto",
    "Oficio",
    "XML",
    "Archivo Oficio",
    "Archivo XML",
]

COLUMNAS_CON_SUGO: list[str] = [
    "Oficio Autoridad",
    "Folio Sugo",
    "Extract Folio Sugo",
    "Expediente",
    "Publicacion",
    "Clasificacion",
    "Plazo",
    "Expediente Corto",
    "Oficio",
    "XML",
    "Archivo Oficio",
    "Archivo XML",
]

# ---------------------------------------------------------------------------
# Configuración del proceso de enriquecimiento SUGO
# ---------------------------------------------------------------------------
CHECKPOINT_EVERY: int = 25   # Guarda el CSV temporal cada N registros procesados
NUM_PESTANAS: int = 5        # Número de pestañas / workers paralelos en Playwright

# ---------------------------------------------------------------------------
# URLs del sistema interno
# ---------------------------------------------------------------------------
URL_LOGIN: str = (
    "https://acprod.intranet.com.mx/mbom_mx_ws/mbom_mx_web/PortalLogon"
)
URL_ESTATUS_FOLIO: str = (
    "https://acprod.intranet.com.mx:443/boixp_mx_web/boixp_mx_web/servlet/"
    "ServletOperacionWeb?OPERACION=VGOMX012&LOCALE=es_ES"
    "&DATOS_ENTRADA.FLUJO_LANZAR=GOMXFL10090"
)
URL_CONSULTA_CEDULA: str = (
    "https://acprod.intranet.com.mx/boixp_mx_web/boixp_mx_web/servlet/"
    "ServletOperacionWeb?OPERACION=VGOMX042&LOCALE=es_ES"
    "&DATOS_ENTRADA.FLUJO_LANZAR=GOMXFL10190"
)
URL_SUGO: str = (
    "https://acprod.intranet.com.mx/mbom_mx_ws/mbom_mx_web/mbom_mx_web_jsp/portal3.jsp"
)

# ---------------------------------------------------------------------------
# URLs del portal público CNBV
# ---------------------------------------------------------------------------
URL_CNBV_LOGIN: str = "https://websitiaa.cnbv.gob.mx/logOn.aspx"
URL_CNBV_PUBLICADOS: str = "https://websitiaa.cnbv.gob.mx/Publicados.aspx"


MAP_CLASIFICACION_OFICIOS = {
    "DE": "Desbloqueo",
    "TF": "Transferencia o Situación de fondos",
    "AS": "Aseguramiento",
    "AR": "Amparo"
}
