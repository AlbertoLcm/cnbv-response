import os
from datetime import datetime

from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from app.rpa.cnbv_downloader import obtener_ruta_carpeta_area

# ---------------------------------------------------------------------------
# Constantes y Rutas
# ---------------------------------------------------------------------------
DIRECTORIO_ACTUAL = os.path.dirname(os.path.abspath(__file__))
_LOGO_PATH = os.path.abspath(os.path.join(DIRECTORIO_ACTUAL, "..", "assets", "bbva.png"))

_DATOS_FIRMA = [
    "______________________________________",
    "VANESSA RAMIREZ PATIÑO",
    "GERENTE",
    "BBVA MÉXICO, S.A.",
    "INSTITUCIÓN DE BANCA MÚLTIPLE",
    "GRUPO FINANCIERO BBVA MÉXICO",
]

_DATOS_FIRMA_ESPECIALES = [
    "______________________________________",
    "XXXX",
    "ANALISTA",
    "BBVA MÉXICO, S.A.",
    "INSTITUCIÓN DE BANCA MÚLTIPLE",
    "GRUPO FINANCIERO BBVA MÉXICO",
]

_DATOS_FIRMA_HACENDARIO = [
    "______________________________________",
    "MIGUEL ÁNGEL GARCÍA RODRÍGUEZ",
    "GERENTE",
    "BBVA MÉXICO, S.A.",
    "INSTITUCIÓN DE BANCA MÚLTIPLE",
    "GRUPO FINANCIERO BBVA MÉXICO",
]

_DIAS = {0: "Lunes", 1: "Martes", 2: "Miércoles", 3: "Jueves", 4: "Viernes", 5: "Sábado", 6: "Domingo"}
_MESES = {1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto", 9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"}

# ---------------------------------------------------------------------------
# Helpers de formato
# ---------------------------------------------------------------------------
def configurar_idioma_espanol(doc, lang_code='es-MX') -> None:
    for style in doc.styles:
        if hasattr(style, "element"):
            rpr = style.element.get_or_add_rPr()
            langs = rpr.xpath('w:lang')
            if langs:
                langs[0].set(qn('w:val'), lang_code)
            else:
                new_lang = OxmlElement('w:lang')
                new_lang.set(qn('w:val'), lang_code)
                rpr.append(new_lang)

def set_col_widths(table, widths: list) -> None:
    for row in table.rows:
        for idx, width in enumerate(widths):
            row.cells[idx].width = width

def set_row_heights_and_align(table, height) -> None:
    for row in table.rows:
        row.height = height
        for cell in row.cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM

def set_cell_background(cell, color_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd   = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  color_hex)
    tc_pr.append(shd)

def _add_cell_borders(cell, border_names: list[str] = None) -> None:
    if border_names is None:
        border_names = ["top", "left", "bottom", "right"]
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = OxmlElement("w:tcBorders")
    for name in border_names:
        tag = OxmlElement(f"w:{name}")
        tag.set(qn("w:val"), "single")
        tag.set(qn("w:sz"),  "4")
        tc_borders.append(tag)
    tc_pr.append(tc_borders)

def _remove_cell_borders(cell) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = OxmlElement("w:tcBorders")
    for name in ["top", "left", "bottom", "right"]:
        border_elm = OxmlElement(f"w:{name}")
        border_elm.set(qn("w:val"), "none")
        tc_borders.append(border_elm)
    tc_pr.append(tc_borders)

def _remove_table_padding(table) -> None:
    """Elimina el margen interno (padding) izquierdo y derecho de todas las celdas de una tabla."""
    tbl = table._element
    tblPr = tbl.xpath('w:tblPr')
    if tblPr:
        tblPr_elem = tblPr[0]
    else:
        tblPr_elem = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr_elem)
        
    existing_mar = tblPr_elem.xpath('w:tblCellMar')
    for el in existing_mar:
        tblPr_elem.remove(el)
        
    cell_mar = OxmlElement('w:tblCellMar')
    for m in ['left', 'right', 'top', 'bottom']:
        mar = OxmlElement(f'w:{m}')
        mar.set(qn('w:w'), '0')
        mar.set(qn('w:type'), 'dxa')
        cell_mar.append(mar)
        
    tblPr_elem.append(cell_mar)

# ---------------------------------------------------------------------------
# MOTOR PRINCIPAL DE GENERACIÓN
# ---------------------------------------------------------------------------
def _generar_documento_base(
    variables: dict, 
    dir_salida: str, 
    coord_letra: str, 
    atencion_texto: str, 
    es_simple: bool, 
    datos_firma: list, 
    usa_folio_sugo: bool,
    intro_texto: str = "",
    es_hacendario: bool = False,
    incluir_tabla_doc: bool = False,  
    usa_folio_hacendario: bool = False,
    es_negativa: bool = False # <-- NUEVA BANDERA PARA NEGATIVAS

) -> str | None:
    doc = Document()
    estilo = doc.styles["Normal"]
    estilo.font.name, estilo.font.size = "Helvetica", Pt(9)
    estilo.paragraph_format.space_after = Pt(0)   
    estilo.paragraph_format.space_before = Pt(0)  
    estilo.paragraph_format.line_spacing = 1.0
    
    section = doc.sections[0]
    section.top_margin, section.bottom_margin = Cm(3.53), Cm(1.76)
    section.left_margin, section.right_margin = Cm(1.41), Cm(1.41)

    # 1. LOGO EN EL ENCABEZADO
    try:
        if os.path.exists(_LOGO_PATH):
            hdr_table = section.header.add_table(1, 1, Inches(5))
            hdr_table.autofit = False
            hdr_cell = hdr_table.cell(0, 0)
            _remove_cell_borders(hdr_cell)
            p_hdr = hdr_cell.paragraphs[0]
            p_hdr.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_hdr.add_run().add_picture(_LOGO_PATH, width=Inches(1.5))
        else:
            doc.add_paragraph(f"<<< LOGO NO ENCONTRADO EN {_LOGO_PATH} >>>")
    except Exception as exc:
        print(f"Error al cargar logo: {exc}")

    doc.add_paragraph()

    # 2. FECHA
    ahora = datetime.now()
    fecha_hoy = f"{_DIAS[ahora.weekday()]}, {ahora.day} de {_MESES[ahora.month]} de {ahora.year}"
    doc.add_paragraph(variables.get("fecha", fecha_hoy)).alignment = WD_ALIGN_PARAGRAPH.LEFT
    doc.add_paragraph()

    # 3. ENCABEZADO + RECUADRO ACUSE
    tbl_enc = doc.add_table(rows=1, cols=2)
    tbl_enc.autofit = False
    tbl_enc.rows[0].height = Cm(1.8)
    set_col_widths(tbl_enc, [Cm(11.48), Cm(7.252)])

    p_izq = tbl_enc.cell(0, 0).paragraphs[0]
    run_izq = p_izq.add_run(f"Comisión Nacional Bancaria y de Valores\nVicepresidencia de Supervisión de Procesos Preventivos\nDirección General de Atención a Autoridades\nCoordinación de Atención a Autoridades \"{coord_letra}\"")
    run_izq.bold, run_izq.font.size = True, Pt(10)

    celda_der = tbl_enc.cell(0, 1)
    celda_der.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p_der = celda_der.paragraphs[0]
    p_der.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_acuse = p_der.add_run("\nAcuse de recibo CNBV")
    run_acuse.bold, run_acuse.font.color.rgb = True, RGBColor(166, 166, 166)
    _add_cell_borders(celda_der)

    doc.add_paragraph()
    if atencion_texto:
        doc.add_paragraph(atencion_texto).runs[0].bold = True
        doc.add_paragraph()

    # 4. TABLA DE DATOS DEL OFICIO
    tbl_oficio = doc.add_table(rows=4, cols=3)
    tbl_oficio.style, tbl_oficio.autofit = "Table Grid", False
    
    # Aplicar quita-espacios a la tabla principal si es hacendario o negativa
    if es_hacendario or es_negativa: 
        _remove_table_padding(tbl_oficio)

    set_col_widths(tbl_oficio, [Cm(2.0), Cm(4.5), Cm(12.25)])
    set_row_heights_and_align(tbl_oficio, Cm(0.6))

    celda_asunto = tbl_oficio.cell(0, 0)
    celda_asunto.merge(tbl_oficio.cell(3, 0))
    celda_asunto.vertical_alignment = WD_ALIGN_VERTICAL.CENTER # <-- Cambiado a CENTER para alinear en el centro
    celda_asunto.text = "Asunto:"
    p_asunto = celda_asunto.paragraphs[0]
    p_asunto.runs[0].bold = True
    p_asunto.alignment = WD_ALIGN_PARAGRAPH.LEFT # <-- Cambiado a LEFT para quitar centrado

    filas = [("Oficio:", "oficio"), ("Expediente:", "expediente"), ("Folio:", "folio"), ("Autoridad solicitante:", "autoridad")]
    for i, (label, key) in enumerate(filas):
        tbl_oficio.cell(i, 1).text = label
        tbl_oficio.cell(i, 2).text = variables.get(key, "")
    doc.add_paragraph()

    # DEPENDIENDO DEL TIPO DE PLANTILLA (Simple, Negativa o Completa)
    if es_simple:
        table_obs = doc.add_table(rows=2, cols=1)
        table_obs.style, table_obs.autofit = 'Table Grid', False
        table_obs.columns[0].width = Cm(16.0)
        table_obs.cell(0, 0).paragraphs[0].add_run("Observaciones").bold = True
        table_obs.cell(1, 0).text = variables.get("observaciones", "")
        table_obs.rows[1].height = Cm(1.0)
        for _ in range(5): doc.add_paragraph()
        
    elif es_negativa:
        # <-- PLANTILLA ESPECIAL NEGATIVA -->
        tbl_tipos = doc.add_table(rows=2, cols=2)
        tbl_tipos.style, tbl_tipos.autofit = "Table Grid", False
        
        _remove_table_padding(tbl_tipos)

        set_col_widths(tbl_tipos, [Cm(4.5), Cm(14.25)])
        set_row_heights_and_align(tbl_tipos, Cm(0.6))
        for i, (lbl, key) in enumerate([("Tipo de respuesta:", "tipo_respuesta"), ("Tipo de asunto:", "tipo_asunto")]):
            tbl_tipos.cell(i, 0).text = lbl
            tbl_tipos.cell(i, 0).paragraphs[0].runs[0].bold = True
            tbl_tipos.cell(i, 1).text = variables.get(key, "")
        
        doc.add_paragraph()
        if intro_texto:
            doc.add_paragraph(intro_texto)
            doc.add_paragraph()
            
        # Tabla de Observaciones a lo ancho
        table_obs = doc.add_table(rows=2, cols=1)
        table_obs.style, table_obs.autofit = 'Table Grid', False
        _remove_table_padding(table_obs)
        set_col_widths(table_obs, [Cm(18.75)])
        set_row_heights_and_align(table_obs, Cm(0.6))
        
        table_obs.cell(0, 0).text = "Observaciones"
        table_obs.cell(0, 0).paragraphs[0].runs[0].bold = True
        table_obs.cell(1, 0).text = variables.get("observaciones", "")
        table_obs.rows[1].height = Cm(1.0) # Asegura espacio para texto largo
        
        for _ in range(5): doc.add_paragraph()
        
    else:
        # 5. Tabla de Tipos y Clientes (General/Judicial/OPIS)
        tbl_tipos = doc.add_table(rows=2, cols=2)
        tbl_tipos.style, tbl_tipos.autofit = "Table Grid", False
        
        if es_hacendario: _remove_table_padding(tbl_tipos)

        set_col_widths(tbl_tipos, [Cm(4.5), Cm(14.25)])
        set_row_heights_and_align(tbl_tipos, Cm(0.6))
        for i, (lbl, key) in enumerate([("Tipo de respuesta:", "tipo_respuesta"), ("Tipo de asunto:", "tipo_asunto")]):
            tbl_tipos.cell(i, 0).text = lbl
            tbl_tipos.cell(i, 0).paragraphs[0].runs[0].bold = True
            tbl_tipos.cell(i, 1).text = variables.get(key, "")
        
        doc.add_paragraph()
        if intro_texto:
            doc.add_paragraph(intro_texto)
        doc.add_paragraph()

        # Tablas de Clientes
        for cliente in variables.get("clientes", []):
            tbl_cliente = doc.add_table(rows=1, cols=4)
            tbl_cliente.style, tbl_cliente.autofit = "Table Grid", False
            
            if es_hacendario: _remove_table_padding(tbl_cliente)
            
            set_col_widths(tbl_cliente, [Cm(2.5), Cm(9.5), Cm(1.5), Cm(5.25)])
            set_row_heights_and_align(tbl_cliente, Cm(0.6))
            tbl_cliente.cell(0, 0).text, tbl_cliente.cell(0, 1).text = "NOMBRE:", cliente.get("nombre", "")
            tbl_cliente.cell(0, 2).text, tbl_cliente.cell(0, 3).text = "RFC:", cliente.get("rfc", "")
            for cell in tbl_cliente.rows[0].cells:
                set_cell_background(cell, "A6A6A6")
                for run in cell.paragraphs[0].runs: run.bold = True
            
            doc.add_paragraph().paragraph_format.space_after = Pt(2)
            
            cuentas = cliente.get("cuentas", [])
            tbl_cuentas = doc.add_table(rows=len(cuentas) + 2, cols=7)
            tbl_cuentas.style, tbl_cuentas.autofit = "Table Grid", False
            
            if es_hacendario: _remove_table_padding(tbl_cuentas)
            
            set_col_widths(tbl_cuentas, [Cm(2.5), Cm(3.2), Cm(2.0), Cm(1.8), Cm(4.7), Cm(2.5), Cm(2.05)])
            
            encabezados = ["No. Cuenta", "Tipo", "Estatus", "Carácter", "Ubicación/Sucursal", "Saldo", "Moneda"]
            for i, txt in enumerate(encabezados):
                c = tbl_cuentas.cell(0, i)
                c.text = txt
                c.paragraphs[0].alignment, c.paragraphs[0].runs[0].bold = WD_ALIGN_PARAGRAPH.CENTER, True
                set_cell_background(c, "D9D9D9")
                
            for i, cta in enumerate(cuentas, start=1):
                datos_cta = [cta.get("no_cuenta", ""), cta.get("tipo_cuenta", ""), cta.get("estatus_cuenta", ""), cta.get("caracter_cuenta", ""), cta.get("sucursal", ""), cta.get("saldo", ""), cta.get("moneda", "")]
                for j, val in enumerate(datos_cta):
                    c = tbl_cuentas.cell(i, j)
                    c.text = str(val)
                    c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            fila_obs = len(cuentas) + 1
            tbl_cuentas.cell(fila_obs, 0).text = "Observaciones"
            tbl_cuentas.cell(fila_obs, 0).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            c_obs = tbl_cuentas.cell(fila_obs, 1)
            c_obs.merge(tbl_cuentas.cell(fila_obs, 6))
            c_obs.text = cliente.get("observaciones", "")
            c_obs.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
            
            for row in tbl_cuentas.rows:
                row.height = Cm(0.8)
                for cell in row.cells: cell.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM # <-- BOTTOM
            
            doc.add_paragraph()

            # -------------------------------------------------------------------
            # TABLA DE DOCUMENTACIÓN (SOLO HACENDARIO SI SE SOLICITA)
            # -------------------------------------------------------------------
            if es_hacendario and incluir_tabla_doc:
                for cta in cuentas:
                    doc_data = cta.get("documentacion", {})
                    
                    tbl_doc = doc.add_table(rows=12, cols=7)
                    tbl_doc.style, tbl_doc.autofit = "Table Grid", False
                    
                    _remove_table_padding(tbl_doc)

                    set_col_widths(tbl_doc, [Cm(4.75), Cm(1.25), Cm(4.75), Cm(1.25), Cm(2.75), Cm(1.0), Cm(3.0)])
                    
                    # Fila 0: Titulo
                    c_tit = tbl_doc.cell(0, 0)
                    c_tit.merge(tbl_doc.cell(0, 6))
                    c_tit.text = f"Documentación que se proporciona (Cuenta: {cta.get('no_cuenta', '')})"
                    c_tit.paragraphs[0].runs[0].bold = True
                    
                    # Fila 1: Documento
                    tbl_doc.cell(1, 0).text = "Documento"
                    tbl_doc.cell(1, 0).paragraphs[0].runs[0].bold = True
                    
                    # Fila 2: Estados de cuenta
                    tbl_doc.cell(2, 0).text = "Estados de cuenta"
                    tbl_doc.cell(2, 1).text = doc_data.get("edo_cta_aplica", "Si")
                    tbl_doc.cell(2, 1).paragraphs[0].runs[0].bold = True
                    tbl_doc.cell(2, 2).text = "Copia certificada"
                    tbl_doc.cell(2, 3).text = "Del:"
                    tbl_doc.cell(2, 3).paragraphs[0].runs[0].bold = True
                    tbl_doc.cell(2, 4).text = doc_data.get("edo_cta_del", "01/01/202_")
                    tbl_doc.cell(2, 5).text = "Al:"
                    tbl_doc.cell(2, 5).paragraphs[0].runs[0].bold = True
                    tbl_doc.cell(2, 6).text = doc_data.get("edo_cta_al", "31/12/202_")
                    
                    # Fila 3: Observaciones
                    tbl_doc.cell(3, 0).text = "Observaciones"
                    c_o1 = tbl_doc.cell(3, 1)
                    c_o1.merge(tbl_doc.cell(3, 6))
                    c_o1.text = doc_data.get("edo_cta_obs", "")
                    
                    # Fila 4: Identificación oficial
                    tbl_doc.cell(4, 0).text = "Identificación oficial"
                    tbl_doc.cell(4, 1).text = doc_data.get("id_aplica", "Si")
                    tbl_doc.cell(4, 1).paragraphs[0].runs[0].bold = True
                    tbl_doc.cell(4, 2).text = "Copia simple"
                    
                    # Fila 5: Observaciones
                    tbl_doc.cell(5, 0).text = "Observaciones"
                    c_o2 = tbl_doc.cell(5, 1)
                    c_o2.merge(tbl_doc.cell(5, 6))
                    c_o2.text = doc_data.get("id_obs", "")
                    
                    # Fila 6: Contrato
                    tbl_doc.cell(6, 0).text = "Contrato de apertura"
                    tbl_doc.cell(6, 1).text = doc_data.get("contrato_aplica", "Si")
                    tbl_doc.cell(6, 1).paragraphs[0].runs[0].bold = True
                    tbl_doc.cell(6, 2).text = "Copia certificada"
                    
                    # Fila 7: Observaciones
                    tbl_doc.cell(7, 0).text = "Observaciones"
                    c_o3 = tbl_doc.cell(7, 1)
                    c_o3.merge(tbl_doc.cell(7, 6))
                    c_o3.text = doc_data.get("contrato_obs", "")
                    
                    # Fila 8: Comprobante
                    tbl_doc.cell(8, 0).text = "Comprobante de domicilio"
                    tbl_doc.cell(8, 1).text = doc_data.get("domicilio_aplica", "Si")
                    tbl_doc.cell(8, 1).paragraphs[0].runs[0].bold = True
                    tbl_doc.cell(8, 2).text = "Copia simple"
                    
                    # Fila 9: Observaciones
                    tbl_doc.cell(9, 0).text = "Observaciones"
                    c_o4 = tbl_doc.cell(9, 1)
                    c_o4.merge(tbl_doc.cell(9, 6))
                    c_o4.text = doc_data.get("domicilio_obs", "")
                    
                    # Fila 10: Firmas
                    tbl_doc.cell(10, 0).text = "Tarjeta de firmas"
                    tbl_doc.cell(10, 1).text = doc_data.get("firmas_aplica", "Si")
                    tbl_doc.cell(10, 1).paragraphs[0].runs[0].bold = True
                    tbl_doc.cell(10, 2).text = "Copia certificada"
                    
                    # Fila 11: Observaciones
                    tbl_doc.cell(11, 0).text = "Observaciones"
                    c_o5 = tbl_doc.cell(11, 1)
                    c_o5.merge(tbl_doc.cell(11, 6))
                    c_o5.text = doc_data.get("firmas_obs", "")
                    
                    for row in tbl_doc.rows:
                        row.height = Cm(0.6)
                        for cell in row.cells:
                            cell.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM # <-- BOTTOM
                            
                    doc.add_paragraph()
            # -------------------------------------------------------------------
            
        # Otras operaciones
        tbl_obs = doc.add_table(rows=2, cols=1)
        tbl_obs.style, tbl_obs.autofit = "Table Grid", False
        
        if es_hacendario: _remove_table_padding(tbl_obs)
        
        set_col_widths(tbl_obs, [Cm(18.75)])
        set_row_heights_and_align(tbl_obs, Cm(0.6))
        tbl_obs.cell(0, 0).text = "Otras operaciones/observaciones:"
        tbl_obs.cell(0, 0).paragraphs[0].runs[0].bold = True
        tbl_obs.cell(1, 0).text = variables.get("obs_adicionales", "")
        for _ in range(6): doc.add_paragraph() 


    # 7. FIRMA
    for linea in datos_firma:
        p_data = doc.add_paragraph(linea)
        p_data.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()
    doc.add_paragraph(f"{variables.get('variable_dof', '')}").alignment = WD_ALIGN_PARAGRAPH.LEFT

    # 8. GUARDAR ARCHIVO
    try:
        os.makedirs(dir_salida, exist_ok=True)
        carpeta_area = obtener_ruta_carpeta_area(folder=dir_salida, area=variables.get("area"))
        
        # Extraemos el expediente para usarlo en los nombres
        expediente = variables.get("expediente_corto", "SIN_EXPEDIENTE")
        
        if usa_folio_sugo and len(variables.get("variable_dof", "")) >= 15:
            nombre_archivo = f'{variables.get("variable_dof")}.docx'
        elif usa_folio_hacendario:
            # Aquí concatenamos BBVA- con el valor del expediente
            nombre_archivo = f'BBVA-{expediente}.docx'
        else:
            nombre_archivo = f'{expediente}.docx'

        ruta_completa = os.path.join(carpeta_area, nombre_archivo)
        configurar_idioma_espanol(doc, 'es-MX')
        doc.save(ruta_completa)
        return ruta_completa
    except Exception as e:
        print(f"Error crítico al guardar: {e}")
        return None

# ---------------------------------------------------------------------------
# INTERFACES PÚBLICAS 
# ---------------------------------------------------------------------------

_COORD_A = "A"
_ATENCION_A = "Atención Dr. Jorge Alfredo Ramírez Talamantes"

_COORD_B = "B"
_ATENCION_B = "Atención Mtro. Humberto Ríos Ruíz"

_COORD_C = "C"
_ATENCION_C = "Atención Mtra. Imelda Hernández Hernández"

_COORD_D = "D"
_ATENCION_D = "Atención Mtra. Cynthia Daniela Delgado García, Directora General de Atención a Autoridades"

_TXT_EJECUTAR = "En atención al oficio señalado al rubro, nos permitimos hacer de su conocimiento que se ha procedido a ejecutar la instrucción de la autoridad requirente respecto a la(s) persona(s) que abajo se indica(n):"
_TXT_LOCALIZO = "En atención al oficio señalado al rubro, nos permitimos hacer de su conocimiento que se localizó información a nombre de la(s) persona(s) que se señala(n):"

def generar_plantilla_amparos(variables: dict, dir_salida: str = "salida_documentos"):
    return _generar_documento_base(variables, dir_salida, _COORD_A, _ATENCION_A, True, _DATOS_FIRMA, False)

def generar_plantilla_general(variables: dict, dir_salida: str):
    return _generar_documento_base(variables, dir_salida, _COORD_A, _ATENCION_A, False, _DATOS_FIRMA, False, _TXT_EJECUTAR)

def generar_plantilla_amparos_judiciales(variables: dict, dir_salida: str = "salida_documentos"):
    return _generar_documento_base(variables, dir_salida, _COORD_B, _ATENCION_B, True, _DATOS_FIRMA, True)

def generar_plantilla_judicial(variables: dict, dir_salida: str):
    return _generar_documento_base(variables, dir_salida, _COORD_B, _ATENCION_B, False, _DATOS_FIRMA, True, _TXT_EJECUTAR)

def generar_plantilla_amparos_opis(variables: dict, dir_salida: str = "salida_documentos"):
    return _generar_documento_base(variables, dir_salida, _COORD_D, _ATENCION_D, True, _DATOS_FIRMA, False)

def generar_plantilla_opis(variables: dict, dir_salida: str):
    return _generar_documento_base(variables, dir_salida, _COORD_D, _ATENCION_D, False, _DATOS_FIRMA, False, _TXT_EJECUTAR)

def generar_plantilla_amparos_judiciales_especiales(variables: dict, dir_salida: str = "salida_documentos"):
    return _generar_documento_base(variables, dir_salida, _COORD_B, _ATENCION_B, True, _DATOS_FIRMA_ESPECIALES, True)

def generar_plantilla_judicial_especiales(variables: dict, dir_salida: str):
    return _generar_documento_base(variables, dir_salida, _COORD_B, _ATENCION_B, False, _DATOS_FIRMA_ESPECIALES, True, _TXT_LOCALIZO)

def generar_plantilla_amparos_opis_especiales(variables: dict, dir_salida: str = "salida_documentos"):
    return _generar_documento_base(variables, dir_salida, _COORD_D, _ATENCION_D, True, _DATOS_FIRMA_ESPECIALES, True)

def generar_plantilla_opis_especiales(variables: dict, dir_salida: str):
    return _generar_documento_base(variables, dir_salida, _COORD_D, _ATENCION_D, False, _DATOS_FIRMA_ESPECIALES, True, _TXT_LOCALIZO)

def generar_plantilla_hacendario(variables: dict, dir_salida: str):
    return _generar_documento_base(variables, dir_salida, _COORD_C, _ATENCION_C, False, _DATOS_FIRMA_HACENDARIO, False, _TXT_LOCALIZO, es_hacendario=True, incluir_tabla_doc=True, usa_folio_hacendario=True)

def generar_plantilla_hacendario_inf(variables: dict, dir_salida: str):
    return _generar_documento_base(variables, dir_salida, _COORD_C, _ATENCION_C, False, _DATOS_FIRMA_HACENDARIO, False, _TXT_LOCALIZO, es_hacendario=True, incluir_tabla_doc=False)

def generar_plantilla_judicial_especiales_negativas(variables: dict, dir_salida: str):
    return _generar_documento_base(variables, dir_salida, _COORD_B, _ATENCION_B, False, _DATOS_FIRMA_ESPECIALES, True, es_negativa=True)

def generar_plantilla_judicial_opis_negativas(variables: dict, dir_salida: str):
    return _generar_documento_base(variables, dir_salida, _COORD_D, _ATENCION_D, False, _DATOS_FIRMA_ESPECIALES, True, es_negativa=True)