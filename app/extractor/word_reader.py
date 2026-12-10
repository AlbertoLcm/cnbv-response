"""
word_reader.py
==============
Funciones para extraer texto y datos clave de documentos Word (.docx).
"""

import re
import docx
import fitz
from typing import Literal

_PATTERN_GENERAL = re.compile(r"emitido por\s+(.+?),\s*a efecto", re.IGNORECASE | re.DOTALL)
_PATTERN_OPI = re.compile(r"suscrito por\s+(.+?),\s*a efecto", re.IGNORECASE | re.DOTALL)

DocumentType = Literal["OPI", "GENERAL"]

def extractor_text_document_word(document_path: str) -> str:
    """
    Extrae el texto completo de un documento Word bajando al XML subyacente.

    Esto permite leer Controles de Contenido, Campos de Formulario y Textboxes
    que la API de alto nivel de python-docx ignora.

    Args:
        document_path: Ruta absoluta o relativa al archivo .docx.

    Returns:
        Texto completo del documento. Devuelve cadena vacía si ocurre un error.
    """
    try:
        doc = docx.Document(document_path)
        fragmentos: list[str] = []

        for elemento in doc.element.body.iter():
            if elemento.tag.endswith("}t"):
                if elemento.text:
                    fragmentos.append(elemento.text)
            elif elemento.tag.endswith("}p"):
                fragmentos.append("\n")

        return "".join(fragmentos)

    except Exception as exc:
        print(f"[word_reader] Error al leer '{document_path}': {exc}")
        return ""


def extractor_text_oficio_pdf(document_path: str) -> str:
    """
    Extrae el texto de un PDF usando PyMuPDF y limpia los espacios/saltos de línea.
    """
    try:
        fragmentos: list[str] = []
        
        with fitz.open(document_path) as doc:
            for pagina in doc:
                texto = pagina.get_text()
                if texto:
                    fragmentos.append(texto)

        texto_completo = "\n".join(fragmentos)
        
        texto_limpio = re.sub(r'\s+', ' ', texto_completo)

        return texto_limpio.strip()
        
    except Exception as exc:
        print(f"[pdf_reader_fitz] Error al leer '{document_path}': {exc}")
        return ""


def search_autoridad(text: str, type_document: DocumentType) -> str | None:
    """
    Extrae el nombre completo de la autoridad solicitante a partir del texto del oficio.

    Args:
        text: Texto completo del documento (Word/PDF).
        type_document: Tipo de documento esperado (ej. 'OPI', 'GENERAL').

    Returns:
        El nombre de la autoridad limpio, o None si el patrón no se encuentra.
    """
    pattern = _PATTERN_OPI if type_document == "OPI" else _PATTERN_GENERAL

    match = pattern.search(text)

    if match:
            autoridad_cruda = match.group(1)
            autoridad_limpia = re.sub(r'\s+', ' ', autoridad_cruda)
            
            return autoridad_limpia.strip()

    return None
