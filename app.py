from flask import Flask, render_template, request, send_file, redirect, url_for, flash
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from datetime import datetime, timedelta
import calendar
import os
import secrets
from io import BytesIO
from num2words import num2words # Importado para convertir números a palabras

# Si está instalado python-dotenv, la configuración se lee también de un fichero .env
# (ver .env.example). Sin él, basta con definir las variables de entorno.
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass


def _entorno(nombre, por_defecto):
    """Valor de una variable de entorno, o el valor por defecto si falta o está vacía."""
    return os.environ.get(nombre, '').strip() or por_defecto


app = Flask(__name__)
# Clave para firmar la sesión (los avisos de los formularios). Se lee del entorno; si no
# hay ninguna, se crea una al azar en cada arranque, que basta para usarla en local.
app.config['SECRET_KEY'] = _entorno('SECRET_KEY', '') or secrets.token_hex(32)
app.config['WTF_CSRF_ENABLED'] = True

# Datos de la agencia mediadora que figuran en los contratos. Los valores por defecto son
# ficticios: los de verdad se ponen en variables de entorno (ver .env.example).
AGENCIA = {
    'nombre': _entorno('AGENCIA_NOMBRE', 'INMOBILIARIA EJEMPLO, S.L.'),
    'nif': _entorno('AGENCIA_NIF', 'B00000000'),
    'domicilio': _entorno('AGENCIA_DOMICILIO', 'Calle Ejemplo, 1, 00000 Ciudad Ejemplo'),
    'representante': _entorno('AGENCIA_REPRESENTANTE', 'D. NOMBRE APELLIDO APELLIDO'),
    'ciudad': _entorno('AGENCIA_CIUDAD', 'Ciudad Ejemplo'),
}

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio",
         "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]

def format_date_for_document(date_str):
    """Formatea una fecha AAAA-MM-DD como «1 de octubre de 2026», sin depender del idioma del sistema."""
    try:
        date_obj = datetime.strptime(date_str, '%Y-%m-%d')
    except (TypeError, ValueError):
        return date_str # Devolver original si el formato es incorrecto
    return f"{date_obj.day} de {MESES[date_obj.month - 1]} de {date_obj.year}"


def _sumar_meses(fecha, meses):
    """Suma meses a una fecha; si ese día no existe en el mes de llegada, usa el último."""
    total = fecha.month - 1 + meses
    anio, mes = fecha.year + total // 12, total % 12 + 1
    return fecha.replace(year=anio, month=mes, day=min(fecha.day, calendar.monthrange(anio, mes)[1]))


def _meses_y_dias(desde, hasta):
    """Meses completos y días sueltos que van de «desde» a «hasta» (sin contar «hasta»)."""
    meses = (hasta.year - desde.year) * 12 + hasta.month - desde.month
    if _sumar_meses(desde, meses) > hasta:
        meses -= 1
    return meses, (hasta - _sumar_meses(desde, meses)).days


def duracion_texto(inicio, fin):
    """Duración de un contrato entre dos fechas AAAA-MM-DD: «7 meses», «6 meses y 15 días»...

    Cuenta el último día (del 1 de octubre al 30 de abril, 7 meses), salvo que sin contarlo
    salgan meses justos (del 26 de noviembre al 26 de mayo, 6 meses). Devuelve None si las
    fechas no son válidas o el fin no es posterior al inicio.
    """
    try:
        desde = datetime.strptime(inicio, '%Y-%m-%d').date()
        hasta = datetime.strptime(fin, '%Y-%m-%d').date()
    except (TypeError, ValueError):
        return None
    if hasta <= desde:
        return None
    meses, dias = _meses_y_dias(desde, hasta + timedelta(days=1))
    if dias:
        sin_ultimo_dia = _meses_y_dias(desde, hasta)
        if sin_ultimo_dia[1] == 0:
            meses, dias = sin_ultimo_dia
    partes = []
    if meses:
        partes.append(f"{meses} {'mes' if meses == 1 else 'meses'}")
    if dias:
        partes.append(f"{dias} {'día' if dias == 1 else 'días'}")
    return ' y '.join(partes)


def add_horizontal_line(paragraph):
    """Añade una línea horizontal después de un párrafo."""
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    pPr.insert_element_before(pBdr,
        'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap',
        'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN',
        'w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind',
        'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc',
        'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap',
        'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr',
        'w:pPrChange'
    )
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6') # Grosor de la línea (1/8 de punto)
    bottom.set(qn('w:space'), '1') # Espacio desde el texto
    bottom.set(qn('w:color'), 'auto')
    pBdr.append(bottom)

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        doc_type = request.form.get('doc_type')
        if doc_type == 'propuesta':
            return redirect(url_for('propuesta'))
        elif doc_type == 'contrato':
            return redirect(url_for('contrato'))
    return render_template('index.html')

@app.route('/propuesta', methods=['GET', 'POST'])
def propuesta():
    if request.method == 'POST':
        form_data_from_request = request.form
        try:
            required_fields = [
                'arrendatario_nombre_tratamiento', 'arrendatario_documento_completo', 'arrendatario_nacionalidad',
                'oferta_valida_hasta_fecha',
                'arrendador_nombre_tratamiento', 'arrendador_documento_completo', 'arrendador_nacionalidad',
                'propiedad_direccion_completa', 'propiedad_cp', 'propiedad_provincia', 'propiedad_composicion',
                'precio_mensual', 
                'meses_adelantados_renta', # NUEVO CAMPO REQUERIDO
                'contrato_fecha_inicio', 'contrato_fecha_fin', 'tipo_uso_vivienda',
                'reserva_forma_pago',
                # 'condiciones_particulares_abono_total_antes_firma', # Eliminado, se calcula
                # 'importe_satisfecho_renta', # Eliminado, se deriva de meses_adelantados_renta
                'importe_satisfecho_fianza',
                'importe_satisfecho_honorarios',
                'suministros_luz_gas_cargo', 'suministros_agua_incluida',
                'jurisdiccion_ciudad', 'firma_lugar', 'firma_fecha_documento'
            ]
            if form_data_from_request.get('reserva_forma_pago') == 'bancario':
                if not form_data_from_request.get('reserva_cuenta_bancaria'):
                    required_fields.append('reserva_cuenta_bancaria')

            missing_fields = [field for field in required_fields if not form_data_from_request.get(field)]
            if missing_fields:
                if 'reserva_cuenta_bancaria' in missing_fields and form_data_from_request.get('reserva_forma_pago') != 'bancario':
                    missing_fields.remove('reserva_cuenta_bancaria')
                if missing_fields:
                    flash(f'Campos requeridos faltantes: {", ".join(missing_fields)}', 'danger')
                    return render_template('propuesta.html', form_data=form_data_from_request)

            try:
                precio_mensual_num = float(form_data_from_request['precio_mensual'])
                meses_adelantados_renta_num = int(form_data_from_request['meses_adelantados_renta'])
                importe_fianza_num = float(form_data_from_request['importe_satisfecho_fianza'])
                importe_honorarios_num = float(form_data_from_request['importe_satisfecho_honorarios'])

                # Cálculos: renta adelantada y total a abonar antes de la firma
                total_renta_adelantada_num = precio_mensual_num * meses_adelantados_renta_num
                # Punto 5: (precio_mensual * meses_adelantados_renta) + importe_fianza + importe_honorarios
                condiciones_abono_total_calculado_num = total_renta_adelantada_num + importe_fianza_num + importe_honorarios_num

            except ValueError as ve:
                flash(f'Error en la conversión de un valor numérico: {ve}. Asegúrate de que los campos de importes sean números válidos (ej: 1200.50 o 1200).', 'danger')
                return render_template('propuesta.html', form_data=form_data_from_request)

            doc = Document()
            section = doc.sections[0]
            section.left_margin, section.right_margin, section.top_margin, section.bottom_margin = Cm(2.5), Cm(2.5), Cm(2.5), Cm(2.5)
            style = doc.styles['Normal']
            font = style.font
            font.name = 'Arial'
            font.size = Pt(11)

            title_paragraph = doc.add_paragraph()
            title_run = title_paragraph.add_run('PROPUESTA DE ARRENDAMIENTO')
            title_run.font.name = 'Arial'
            title_run.font.size = Pt(14)
            title_run.bold = True
            title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            add_horizontal_line(title_paragraph)
            doc.add_paragraph()

            # Punto 1 (sin cambios)
            p1 = doc.add_paragraph()
            p1.add_run('1. ').bold = True
            p1.add_run(f"{form_data_from_request['arrendatario_nombre_tratamiento']}, mayor de edad con {form_data_from_request['arrendatario_documento_completo']}, con nacionalidad {form_data_from_request['arrendatario_nacionalidad']} y en su propio nombre y representación (en adelante la parte arrendataria), ofrece de forma irrevocable hasta el {format_date_for_document(form_data_from_request['oferta_valida_hasta_fecha'])}, desde la firma del presente documento, suscribir un contrato de arrendamiento identificado como sigue:")
            p1_arrendador = doc.add_paragraph(style='ListContinue')
            p1_arrendador.paragraph_format.left_indent = Cm(0.75)
            p1_arrendador.add_run(f"{form_data_from_request['arrendador_nombre_tratamiento']}, mayor de edad con {form_data_from_request['arrendador_documento_completo']} con nacionalidad {form_data_from_request['arrendador_nacionalidad']} y en su propio nombre y representación (en adelante la parte arrendadora), con pleno dominio sobre la propiedad sita en:")
            p1_direccion = doc.add_paragraph(style='ListContinue')
            p1_direccion.paragraph_format.left_indent = Cm(1.25)
            p1_direccion.add_run(f"{form_data_from_request['propiedad_direccion_completa']}, con código postal {form_data_from_request['propiedad_cp']}, de la provincia de {form_data_from_request['propiedad_provincia']}.")
            p1_composicion = doc.add_paragraph(style='ListContinue')
            p1_composicion.paragraph_format.left_indent = Cm(1.25)
            p1_composicion.add_run(f"Compuesto de: {form_data_from_request['propiedad_composicion']}.")
            doc.add_paragraph()

            # Punto 2 (Precio mensual) - Formato y num2words actualizado
            precio_letras = num2words(int(precio_mensual_num), lang='es').capitalize() + " euros"
            p2 = doc.add_paragraph()
            p2.add_run('2) ').bold = True
            p2.add_run(f"Precio mensual de: {precio_mensual_num:,.0f}€ ({precio_letras})")
            doc.add_paragraph()

            # Punto 3 (Duración y tipo) - Sin cambios lógicos
            p3 = doc.add_paragraph()
            p3.add_run('3) ').bold = True
            p3.add_run(f"Una duración del {format_date_for_document(form_data_from_request['contrato_fecha_inicio'])} hasta el {format_date_for_document(form_data_from_request['contrato_fecha_fin'])}.")
            tipo_vivienda_sel = form_data_from_request['tipo_uso_vivienda']
            p3_check_vivienda = doc.add_paragraph(f"({'x' if tipo_vivienda_sel == 'vivienda' else '.'}) vivienda.")
            p3_check_vivienda.paragraph_format.left_indent = Cm(1.25)
            p3_check_distinto = doc.add_paragraph(f"({'x' if tipo_vivienda_sel == 'distinto_vivienda' else '.'}) uso distinto a vivienda.")
            p3_check_distinto.paragraph_format.left_indent = Cm(1.25)
            doc.add_paragraph()

            # Punto 4 (Reserva) - Formato actualizado
            p4 = doc.add_paragraph()
            p4.add_run('4) ').bold = True
            p4.add_run(f"Entrega en un periodo previo a la firma de este documento, la cantidad de {importe_honorarios_num:,.0f}€ en concepto de reserva y cuyo importe contará a su vez como honorarios de agencia inmobiliaria. De no poderse justificar el pago en dicho periodo, la validez de este documento quedará totalmente anulada.")
            reserva_forma_pago_sel = form_data_from_request['reserva_forma_pago']
            p4_check_efectivo = doc.add_paragraph(f"({'x' if reserva_forma_pago_sel == 'efectivo' else '.'}) En efectivo.")
            p4_check_efectivo.paragraph_format.left_indent = Cm(1.25)
            cuenta_bancaria_text = f": {form_data_from_request.get('reserva_cuenta_bancaria', '')}" if reserva_forma_pago_sel == 'bancario' else ''
            p4_check_bancario = doc.add_paragraph(f"({'x' if reserva_forma_pago_sel == 'bancario' else '.'}) Mediante ingreso bancario a la cuenta{cuenta_bancaria_text}")
            p4_check_bancario.paragraph_format.left_indent = Cm(1.25)
            p4_renuncia = doc.add_paragraph("La renuncia de algunas de las partes a formalizar el Contrato de Arrendamiento después de la aceptación del Arrendador de la siguiente propuesta comportará: la perdida de las cantidades abonadas por el Arrendatario o en su caso devolverlas dobladas por el Arrendador al Arrendatario.")
            doc.add_paragraph()

            # Punto 5 (Condiciones particulares / Abono total) - Lógica y redacción actualizadas
            p5 = doc.add_paragraph()
            p5.add_run('5) ').bold = True
            p5.add_run(f"Condiciones particulares: el arrendatario se compromete a abonar la cantidad {condiciones_abono_total_calculado_num:,.0f}€ (correspondiente al total de rentas adelantadas, fianza y honorarios) antes de la fecha estipulada para la firma del contrato.")
            doc.add_paragraph()

            # Punto 6 (Importe satisfecho) - Lógica y redacción actualizadas
            mes_plural = "mes" if meses_adelantados_renta_num == 1 else "meses"
            p6 = doc.add_paragraph()
            p6.add_run('6) ').bold = True
            p6.add_run(f"El importe satisfecho total equivale a {total_renta_adelantada_num:,.0f}€ por {meses_adelantados_renta_num} {mes_plural} de renta + {importe_fianza_num:,.0f}€ de depósito en concepto de fianza + {importe_honorarios_num:,.0f}€ de honorarios de gestión inmobiliaria.")
            doc.add_paragraph()

            # Punto 7 (Suministros) - Sin cambios lógicos
            p7 = doc.add_paragraph()
            p7.add_run('7) ').bold = True
            agua_texto = "El suministro de agua estará incluido en el precio del alquiler siempre que se haga un uso doméstico."
            if form_data_from_request['suministros_agua_incluida'].lower() not in ['si', 'sí', 'true', '1', 'incluido']:
                agua_texto = "El suministro de agua correrá a cargo de la parte ARRENDATARIA."
            p7.add_run(f"Los suministros de luz y gas corren a cargo de la parte {form_data_from_request['suministros_luz_gas_cargo'].upper()}. {agua_texto}")
            doc.add_paragraph()

            # Punto 8 (Jurisdicción) - Sin cambios lógicos
            p8 = doc.add_paragraph()
            p8.add_run('8) ').bold = True
            p8.add_run(f"Para cualquier cuestión que pudiera suscitarse en la interpretación o cumplimiento del presente contrato, las partes se someten expresamente a los Juzgados y Tribunales de {form_data_from_request['jurisdiccion_ciudad']}.")
            doc.add_paragraph()

            # Punto 9 (Firma) - Sin cambios lógicos
            p9 = doc.add_paragraph()
            p9.add_run('9) ').bold = True
            p9.add_run(f"Y en prueba de conformidad, las partes firman el presente documento en {form_data_from_request['firma_lugar']}, a {format_date_for_document(form_data_from_request['firma_fecha_documento'])}.")
            doc.add_paragraph()
            doc.add_paragraph()

            # Tabla de firmas (sin cambios lógicos)
            table = doc.add_table(rows=1, cols=2)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            cell_arrendador = table.cell(0, 0)
            p_arrendador_firma = cell_arrendador.add_paragraph('Firma, de la parte arrendadora')
            p_arrendador_firma.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell_arrendador.add_paragraph()
            cell_arrendador.add_paragraph()
            p_arrendador_nombre = cell_arrendador.add_paragraph(f"Don/Doña: {form_data_from_request['arrendador_nombre_tratamiento']}")
            p_arrendador_nombre.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_arrendador_nif = cell_arrendador.add_paragraph(f"NIF: {form_data_from_request['arrendador_documento_completo']}")
            p_arrendador_nif.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell_arrendatario = table.cell(0, 1)
            p_arrendatario_firma = cell_arrendatario.add_paragraph('Firma, de la parte arrendataria')
            p_arrendatario_firma.alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell_arrendatario.add_paragraph()
            cell_arrendatario.add_paragraph()
            p_arrendatario_nombre = cell_arrendatario.add_paragraph(f"Don/Doña: {form_data_from_request['arrendatario_nombre_tratamiento']}")
            p_arrendatario_nombre.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_arrendatario_nif = cell_arrendatario.add_paragraph(f"NIF: {form_data_from_request['arrendatario_documento_completo']}")
            p_arrendatario_nif.alignment = WD_ALIGN_PARAGRAPH.CENTER

            file_stream = BytesIO()
            doc.save(file_stream)
            file_stream.seek(0)
            current_time = datetime.now().strftime("%Y%m%d_%H%M%S")
            sanitized_name = "".join(c if c.isalnum() else "_" for c in form_data_from_request.get('arrendatario_nombre_tratamiento', 'propuesta'))
            filename = f"propuesta_arrendamiento_{sanitized_name}_{current_time}.docx"

            return send_file(
                file_stream,
                as_attachment=True,
                download_name=filename,
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            )
        except KeyError as ke:
            flash(f'Error: Falta el campo requerido "{ke}" en el formulario.', 'danger')
            return render_template('propuesta.html', form_data=form_data_from_request)
        except ValueError as ve:
            flash(f'Error en la conversión de un valor numérico: {ve}. Asegúrate de que los campos de importes sean números válidos (ej: 1200.50 o 1200).', 'danger')
            return render_template('propuesta.html', form_data=form_data_from_request)
        except Exception as e:
            app.logger.error(f"Error al generar propuesta: {e}", exc_info=True)
            flash(f'Error interno al generar el documento. Por favor, revisa los datos o contacta al administrador.', 'danger')
            return render_template('propuesta.html', form_data=form_data_from_request)

    # Para solicitudes GET
    return render_template('propuesta.html', form_data={})






@app.route('/contrato', methods=['GET', 'POST'])
def contrato():
    if request.method == 'POST':
        try:
            # Validar los datos del formulario
            required_fields = ['fecha', 'cliente', 'dni_cliente', 'propietario', 'dni_propietario', 
                             'direccion', 'precio', 'tipo_contrato', 'fecha_inicio', 'fecha_fin', 
                             'deposito', 'comision_agencia', 'iban']
            
            for field in required_fields:
                if not request.form.get(field):
                    flash(f'El campo "{field.replace("_", " ").capitalize()}" es requerido.', 'danger')
                    return render_template('contrato.html', form_data=request.form)

            duracion = duracion_texto(request.form.get('fecha_inicio'), request.form.get('fecha_fin'))
            if not duracion:
                flash('La fecha de finalización debe ser posterior a la de inicio.', 'danger')
                return render_template('contrato.html', form_data=request.form)
            
            # Crear el documento
            doc = Document()
            
            # Configuración del documento
            section = doc.sections[0]
            section.left_margin = Inches(1.25)  # 1.25 pulgadas = 3.17 cm
            section.right_margin = Inches(1.25)
            
            # Estilo de párrafo
            style = doc.styles['Normal']
            font = style.font
            font.name = 'Arial'
            font.size = Pt(11)
            
            # Título
            title = doc.add_heading('CONTRATO DE ARRENDAMIENTO DE VIVIENDA', level=1)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            title.runs[0].font.bold = True
            
            # Fecha y lugar
            fecha_formateada = format_date_for_document(request.form.get('fecha'))
            lugar_fecha = doc.add_paragraph(f"En {AGENCIA['ciudad']}, a {fecha_formateada}")
            lugar_fecha.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            doc.add_paragraph('\n')
            
            # Partes del contrato
            doc.add_paragraph('REUNIDOS')
            doc.add_paragraph('\n')
            
            doc.add_paragraph('DE UNA PARTE:')
            doc.add_paragraph(f"D. {request.form.get('propietario')}, mayor de edad, con DNI {request.form.get('dni_propietario')}, con domicilio a efectos de notificaciones en {request.form.get('direccion')}, en adelante EL ARRENDADOR.")
            
            doc.add_paragraph('\n')
            doc.add_paragraph('DE OTRA PARTE:')
            doc.add_paragraph(f"D. {request.form.get('cliente')}, mayor de edad, con DNI {request.form.get('dni_cliente')}, con domicilio a efectos de notificaciones el de la vivienda objeto de este contrato, en adelante EL ARRENDATARIO.")
            
            doc.add_paragraph('\n')
            doc.add_paragraph('INTERVIENIENDO:')
            doc.add_paragraph(f"En calidad de agencia inmobiliaria, actuando en nombre y representación del arrendador, la agencia {AGENCIA['nombre']}, con CIF {AGENCIA['nif']} y domicilio en {AGENCIA['domicilio']}.")
            
            doc.add_paragraph('\n')
            doc.add_paragraph('EXPONEN')
            doc.add_paragraph('\n')
            
            doc.add_paragraph('PRIMERO.- Que EL ARRENDADOR es propietario de la vivienda situada en ' + request.form.get('direccion') + '.')
            
            doc.add_paragraph('\n')
            doc.add_paragraph('SEGUNDO.- Que EL ARRENDADOR tiene libre disposición sobre la vivienda y no existe limitación alguna que impida su arrendamiento.')
            
            doc.add_paragraph('\n')
            doc.add_paragraph('En su virtud, las partes acuerdan celebrar el presente CONTRATO DE ARRENDAMIENTO DE VIVIENDA, que se regirá por lo dispuesto en los artículos 1.541 y siguientes del Código Civil, por la Ley 29/1994, de 24 de noviembre, de Arrendamientos Urbanos, y por las siguientes cláusulas:')
            
            # Cláusulas del contrato
            clausulas = [
                f"PRIMERA.- OBJETO. El presente contrato tiene por objeto el arrendamiento de la vivienda situada en {request.form.get('direccion')}, con todos sus accesorios y anexos.",
                
                f"SEGUNDA.- DURACIÓN. El presente contrato tendrá una duración de {duracion}, comenzando el día {format_date_for_document(request.form.get('fecha_inicio'))} y finalizando el día {format_date_for_document(request.form.get('fecha_fin'))}.",
                
                f"TERCERA.- PRECIO. El precio del alquiler queda fijado en {request.form.get('precio')} euros mensuales, cantidad que se actualizará anualmente según el Índice de Precios al Consumo (IPC).",
                
                f"CUARTA.- FORMA DE PAGO. El pago se realizará por transferencia bancaria a la cuenta IBAN: {request.form.get('iban')} dentro de los cinco primeros días de cada mes natural.",
                
                f"QUINTA.- FIANZA. El arrendatario ha depositado la cantidad de {float(request.form.get('precio')) * float(request.form.get('deposito'))} euros, equivalentes a {request.form.get('deposito')} meses de renta, que serán devueltos al finalizar el contrato, previa verificación del estado de la vivienda.",
                
                f"SEXTA.- COMISIÓN. La comisión de la agencia asciende a {request.form.get('comision_agencia')} euros, que serán abonados por el arrendatario en el momento de la firma del presente contrato.",
                
                "SÉPTIMA.- DESTINO. La vivienda se destinará exclusivamente a domicilio habitual del arrendatario, quedando expresamente prohibida su cesión a terceros o su subarriendo total o parcial sin el consentimiento por escrito del arrendador.",
                
                "OCTAVA.- OBLIGACIONES DEL ARRENDATARIO. El arrendatario se compromete a realizar un uso adecuado de la vivienda, a realizar las pequeñas reparaciones que exija el desgaste por su uso normal, a permitir las visitas del arrendador con aviso previo, y a comunicar cualquier desperfecto o avería en el menor tiempo posible.",
                
                "NOVENA.- GASTOS E IMPUESTOS. Los gastos de suministros (agua, electricidad, gas, teléfono, etc.) correrán a cargo del arrendatario, así como el Impuesto sobre Bienes Inmuebles (IBI) si así lo establece la normativa vigente.",
                
                "DÉCIMA.- RESOLUCIÓN. El incumplimiento de cualquiera de las obligaciones establecidas en este contrato dará derecho a la parte perjudicada a resolver el mismo con los efectos previstos en la legislación vigente."
            ]
            
            for i, clausula in enumerate(clausulas):
                if i > 0:  # Añadir salto de página antes de cada cláusula después de la primera
                    doc.add_page_break()
                doc.add_paragraph(clausula)
                doc.add_paragraph()
            
            # Firma
            doc.add_paragraph('\n' * 3)
            firmas = doc.add_paragraph()
            firmas.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Firma arrendador
            p_arrendador = doc.add_paragraph()
            p_arrendador.add_run('EL ARRENDADOR').bold = True
            p_arrendador.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            p_firma_arrendador = doc.add_paragraph('\n\n\n__________________________')
            p_firma_arrendador.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Firma arrendatario
            p_arrendatario = doc.add_paragraph('\n\n')
            p_arrendatario.add_run('EL ARRENDATARIO').bold = True
            p_arrendatario.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            p_firma_arrendatario = doc.add_paragraph('\n\n\n__________________________')
            p_firma_arrendatario.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Guardar el documento en memoria
            file_stream = BytesIO()
            doc.save(file_stream)
            file_stream.seek(0)
            
            # Generar nombre de archivo sin caracteres especiales
            nombre_archivo = f"Contrato_Arrendamiento_{request.form.get('cliente', '')}.docx"
            nombre_archivo = "".join(c if c.isalnum() or c in ' _-' else '_' for c in nombre_archivo)
            
            return send_file(
                file_stream,
                as_attachment=True,
                download_name=nombre_archivo,
                mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            )
            
        except Exception as e:
            flash(f'Error al generar el documento: {str(e)}', 'danger')
            import traceback
            traceback.print_exc()
            return render_template('contrato.html', form_data=request.form)
    
    # Si es GET, mostrar el formulario vacío
    return render_template('contrato.html')

@app.route('/generar-contrato-arrendamiento', methods=['POST'])
def generar_contrato_arrendamiento():
    try:
        form_data = request.form
        
        # Validar campos requeridos
        required_fields = [
            'arrendatario_nombre_tratamiento', 'arrendatario_documento_completo', 'arrendatario_nacionalidad',
            'arrendatario_telefono', 'arrendatario_email',
            'arrendador_nombre_tratamiento', 'arrendador_documento_completo', 'arrendador_nacionalidad',
            'arrendador_telefono', 'arrendador_email',
            'propiedad_direccion_completa', 'propiedad_cp', 'propiedad_provincia', 'propiedad_composicion',
            'precio_mensual', 'meses_adelantados_renta', 'contrato_fecha_inicio', 'contrato_fecha_fin',
            'importe_satisfecho_fianza', 'importe_satisfecho_honorarios', 'firma_lugar', 'firma_fecha_documento'
        ]
        
        missing_fields = [field for field in required_fields if not form_data.get(field)]
        if missing_fields:
            flash(f'Campos requeridos faltantes: {", ".join(missing_fields)}', 'danger')
            return render_template('propuesta.html', form_data=form_data)

        plazo = duracion_texto(form_data['contrato_fecha_inicio'], form_data['contrato_fecha_fin'])
        if not plazo:
            flash('La fecha de fin del contrato debe ser posterior a la de inicio.', 'danger')
            return render_template('propuesta.html', form_data=form_data)
        
        # Crear el documento
        doc = Document()
        section = doc.sections[0]
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        
        # Estilo
        style = doc.styles['Normal']
        font = style.font
        font.name = 'Arial'
        font.size = Pt(11)
        
        # Título
        title = doc.add_heading('CONTRATO DE ARRENDAMIENTO DE TEMPORADA', level=1)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title.runs[0].font.bold = True
        doc.add_paragraph()
        
        # Fecha
        fecha_contrato = format_date_for_document(form_data['firma_fecha_documento'])
        fecha_parrafo = doc.add_paragraph(f'En {form_data["firma_lugar"]}, a {fecha_contrato}')
        fecha_parrafo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph()
        
        # REUNIDOS
        doc.add_paragraph('REUNIDOS')
        doc.add_paragraph('––')
        
        # Partes
        doc.add_paragraph('De una parte, ' + form_data['arrendador_nombre_tratamiento'] + 
                         ', mayor de edad, con ' + form_data['arrendador_documento_completo'] + 
                         ', con domicilio a efectos de notificaciones en ' + form_data['propiedad_direccion_completa'] + 
                         ' y teléfono ' + form_data['arrendador_telefono'] + 
                         ', en adelante PARTE ARRENDADORA.')
        doc.add_paragraph()
        
        doc.add_paragraph('Y de otra parte, ' + form_data['arrendatario_nombre_tratamiento'] + 
                         ', mayor de edad, con ' + form_data['arrendatario_documento_completo'] + 
                         ', con correo electrónico ' + form_data['arrendatario_email'] + 
                         ' y teléfono ' + form_data['arrendatario_telefono'] + 
                         ', en adelante PARTE ARRENDATARIA.')
        doc.add_paragraph()
        
        # MANIFIESTAN
        doc.add_paragraph('MANIFIESTAN')
        doc.add_paragraph()
        doc.add_paragraph('Que con el carácter que respectivamente intervienen, se reconocen mutua y plena capacidad de obrar y de obligarse para este contrato, asumiendo la responsabilidad que corresponda en función de la veracidad de sus manifestaciones, y, de mutuo acuerdo,')
        doc.add_paragraph()
        
        # EXPONEN
        doc.add_paragraph('EXPONEN')
        doc.add_paragraph()
        
        # Antecedente I
        doc.add_paragraph('I.- Que ' + form_data['arrendador_nombre_tratamiento'] + 
                         ', en adelante la parte arrendadora, arrienda la vivienda sita en ' + 
                         form_data['propiedad_direccion_completa'] + ' con código postal ' + 
                         form_data['propiedad_cp'] + '. Dicha vivienda consta de ' + 
                         form_data['propiedad_composicion'] + 
                         '. Todo ello con los muebles y enseres relacionados en el inventario que se acompaña como Anexo I del presente contrato.')
        doc.add_paragraph()
        
        # Antecedente II
        doc.add_paragraph('II.- Que ' + form_data['arrendatario_nombre_tratamiento'] + 
                         ', en adelante la parte arrendataria, está interesada en arrendar la vivienda descrita anteriormente con el fin de instalar en la misma su vivienda de temporada.')
        doc.add_paragraph()
        
        # Antecedente III
        doc.add_paragraph(f"III.- Como mediadora la {AGENCIA['nombre']} sita en {AGENCIA['domicilio']}, con NIF {AGENCIA['nif']}, cuyo Representante legal es {AGENCIA['representante']}.")
        doc.add_paragraph()
        
        # Antecedente IV
        doc.add_paragraph('IV.- Que estando, asimismo, la parte Arrendadora interesada en ceder en arrendamiento la mencionada vivienda, ambas partes lo vienen a realizar de conformidad con las siguientes')
        doc.add_paragraph()
        
        # CLAUSULAS
        doc.add_paragraph('CLÁUSULAS')
        doc.add_paragraph()
        
        # PRIMERA - OBJETO
        doc.add_paragraph('PRIMERA.- La parte arrendadora cede en arrendamiento la vivienda antes descrita en el antecedente I del presente contrato, para uso como vivienda de temporada.')
        doc.add_paragraph('Junto con la vivienda, se arrienda el mobiliario y enseres que figuran en el inventario que, como anexo, se adjunta al presente documento.')
        doc.add_paragraph('Ambas partes manifiestan que, tanto la vivienda como el mobiliario y enseres que en el anexo se relacionan se encuentran en perfecto estado para su uso.')
        doc.add_paragraph()
        
        # SEGUNDA - NORMATIVA APLICABLE
        doc.add_paragraph('SEGUNDA.- El presente contrato de arrendamiento de temporada es otorgado de conformidad con la Ley 29/1994 de 24 de noviembre, modificada por la Ley 4/2013 de 5 de junio, Real Decreto-ley 7/2019, de 1 de marzo, rigiéndose, de conformidad con lo dispuesto en el apartado 3 de su artículo 4, en primer lugar por lo expresamente pactado por las partes en el presente contrato.')
        doc.add_paragraph('En defecto de pacto expreso el presente contrato se regirá por lo dispuesto en el Título III de la referida Ley de Arrendamientos Urbanos, y supletoriamente, por las disposiciones del Código Civil.')
        doc.add_paragraph()
        
        # TERCERA - DOMICILIO
        doc.add_paragraph('TERCERA.- La parte ARRENDATARIA manifiesta tener su domicilio habitual en ' + 
                         form_data['propiedad_direccion_completa'] + 
                         ', manifestando que arrienda la finca por motivo de alquiler como vivienda de temporada.')
        doc.add_paragraph()
        
        # CUARTA - DURACIÓN
        doc.add_paragraph('DURACIÓN')
        doc.add_paragraph()
        doc.add_paragraph('CUARTA.- El arrendamiento se pacta por el plazo siguiente: ' + plazo + ', a contar desde el día ' + 
                         format_date_for_document(form_data['contrato_fecha_inicio']) + 
                         ' hasta el ' + format_date_for_document(form_data['contrato_fecha_fin']) + '.')
        doc.add_paragraph('Llegado el momento en el que ha transcurrido el plazo de duración del contrato y, en su caso, los periodos de prórroga correspondientes, la PARTE ARRENDATARIA pondrá a disposición de la PARTE ARRENDADORA la totalidad de la vivienda. Además, para ello, no será necesario el previo requerimiento expreso de la PARTE ARRENDADORA. Esto será de aplicación, salvo que las Partes en su momento, lleguen a un acuerdo para otorgar un nuevo contrato de arrendamiento, o proceder de forma distinta.')
        doc.add_paragraph()
        
        # QUINTA - RENTA
        doc.add_paragraph('RENTA')
        doc.add_paragraph()
        precio_letras = num2words(float(form_data['precio_mensual']), lang='es').upper() + ' EUROS (' + f"{float(form_data['precio_mensual']):.2f}€" + ')' 
        doc.add_paragraph('QUINTA.- Se pacta una renta de ' + precio_letras + ' mensuales.')
        
        fianza_letras = num2words(float(form_data['importe_satisfecho_fianza']), lang='es').upper() + ' EUROS (' + f"{float(form_data['importe_satisfecho_fianza']):.2f}€" + ')'
        doc.add_paragraph('Junto con el primer pago, la parte ARRENDATARIA se obliga al pago de ' + fianza_letras + 
                         ' en concepto de FIANZA o DEPÓSITO, para responder del cumplimiento por la parte arrendataria de sus obligaciones señaladas en el presente contrato, o de los posibles desperfectos que se produzcan en la vivienda y los muebles de esta. Dicha cantidad será devuelta, si hay lugar a ello, transcurrido antes de un mes desde la finalización del presente contrato. En todo caso, la resolución anticipada del contrato, sin perjuicio de las indemnizaciones que por daños y perjuicios serán procedentes, dará derecho al arrendador a retener la cantidad anteriormente señalada como fianza, como pago parcial y a cuenta de tal indemnización. En el supuesto, de que la parte arrendataria, abandone la vivienda antes de que termine el plazo pactado en este contrato, la parte arrendadora, podrá hacer uso de la fianza como indemnización total o parcial por el incumplimiento de este.')
        
        garantia_letras = num2words(float(form_data['importe_satisfecho_honorarios']), lang='es').upper() + ' EUROS (' + f"{float(form_data['importe_satisfecho_honorarios']):.2f}€" + ')'
        doc.add_paragraph('Además de la fianza, la parte arrendataria abonará a la firma de este contrato, ' + garantia_letras + 
                         ' en concepto de garantía adicional, que al igual que con la fianza, se devolverá al término del contrato si todos los pagos de la renta y los suministros están abonados.')
        
        doc.add_paragraph('Los pagos del depósito y garantía de pago deberán ser abonados no más tarde del ' + format_date_for_document(form_data['contrato_fecha_inicio']) + ', dando por resuelto este contrato y finalizado en caso de que dichas cantidades, así como cualquier otra pendiente, no queden efectuadas en fecha y modo indicados.')
        doc.add_paragraph('La obligación de pago de la renta subsistirá, aún resuelto el contrato, hasta que se devuelva la vivienda y sus instalaciones al arrendador o sus causahabientes en buen estado de uso')
        doc.add_paragraph()
        
        # SEXTA - GASTOS
        doc.add_paragraph('GASTOS')
        doc.add_paragraph()
        doc.add_paragraph('SEXTA.- Los gastos de suministros y consumo de agua, y electricidad corren a cargo de la parte arrendataria.')
        doc.add_paragraph('En el precio del alquiler o renta no va comprendido ningún otro servicio ni suministro (calefacción, teléfono, etc) debiendo en todo caso ser contratados por el inquilino y siendo de su cuenta y cargo el pago de cuantos gastos ocasionen.')
        doc.add_paragraph()
        
        # SÉPTIMA - OBRAS DE CONSERVACIÓN
        doc.add_paragraph('OBRAS DE CONSERVACIÓN')
        doc.add_paragraph()
        doc.add_paragraph('SÉPTIMA.- Serán de cargo y cuenta de la PARTE ARRENDATARIA todas aquellas obras que sean necesarias para la conservación de la vivienda, así como del mobiliario y enseres, en el estado en el que se alquilaron, siendo responsable de los posibles deterioros que pudieran originarse. Dicha responsabilidad alcanzará no sólo a los posibles deterioros causados por la persona de la parte ARRENDATARIA, sino también a los posibles perjuicios y deterioros que pudieran causar el resto de los ocupantes de la vivienda.')
        doc.add_paragraph('La PARTE ARRENDATARIA no podrá realizar, sin el consentimiento de la PARTE ARRENDADORA, expresado por escrito, obras que modifiquen la configuración de la vivienda. La realización por LA PARTE ARRENDATARIA de obras en la vivienda no consentidas por LA PARTE ARRENDADORA será considerada causa de resolución de pleno derecho del contrato.')
        doc.add_paragraph('LA PARTE ARRENDADORA entrega LA PARTE ARRENDATARIA en este acto la vivienda objeto del presente contrato, declarando ésta recibirla con todas sus instalaciones y servicios en perfecto estado de conservación y se obliga a devolverla en igual estado al terminar el arrendamiento por cualquier causa. LA PARTE ARRENDADORA recibe en este acto dos ejemplares de la llave de la vivienda, obligándose a conservarla y usarla adecuadamente y a abonar su importe en el supuesto de sustracción o extravío.')
        doc.add_paragraph()
        
        # OCTAVA - DERECHO DE ADQUISICIÓN PREFERENTE
        doc.add_paragraph('DERECHO DE ADQUISICIÓN PREFERENTE')
        doc.add_paragraph()
        doc.add_paragraph('OCTAVA.- LA PARTE ARRENDATARIA renuncia expresa y formalmente, durante la vigencia del presente contrato al derecho reconocido en el artículo 31 de la Ley 29/1994 de 24 de noviembre, modificada por la Ley 4/2013 de 5 de junio, Real Decreto-ley 7/2019, de 1 de marzo de Arrendamientos Urbanos, de adquisición preferente sobre la vivienda arrendada en caso de que se produzca su venta.')
        doc.add_paragraph()
        
        # NOVENA - CESIÓN Y SUBARRIENDO
        doc.add_paragraph('CESIÓN Y SUBARRIENDO')
        doc.add_paragraph()
        doc.add_paragraph('NOVENA.- Con referencia a lo dispuesto en el artículo 32 de la Ley de Arrendamientos Urbanos, la PARTE ARRENDATARIA no podrá subarrendar la finca ni ceder la finca arrendada, salvo que conste para ello, el consentimiento expreso y escrito del ARRENDADOR.')
        doc.add_paragraph('El incumplimiento de lo dispuesto en esta cláusula será causa válida para que el ARRENDADOR resuelva, de pleno derecho, el presente contrato de arrendamiento de temporada.')
        doc.add_paragraph('Las personas reflejadas en la siguiente lista quedan registradas como inquilinos de la vivienda. Dicha lista no puede ser modificada sin la autorización expresa del propietario:')
        doc.add_paragraph()
        doc.add_paragraph(form_data['arrendatario_nombre_tratamiento'] + ', mayor de edad con ' + form_data['arrendatario_documento_completo'])
        doc.add_paragraph()
        
        # DÉCIMA - FINALIZACIÓN DEL ARRENDAMIENTO
        doc.add_paragraph('FINALIZACIÓN DEL ARRENDAMIENTO')
        doc.add_paragraph()
        doc.add_paragraph('DÉCIMA.- Llegada la fecha de vencimiento del contrato, éste quedará resuelto de forma automática, sin que haya necesidad de preaviso ni denuncia por ninguna de las partes.')
        doc.add_paragraph('Llegado dicho vencimiento la PARTE ARRENDATARIA deberá entregar las llaves y la posesión de la vivienda a LA PARTE ARRENDADORA.')
        doc.add_paragraph()
        
        # UNDÉCIMA - RESOLUCIÓN DEL CONTRATO
        doc.add_paragraph('RESOLUCIÓN DEL CONTRATO')
        doc.add_paragraph()
        doc.add_paragraph('DUODÉCIMA.- Además de las causas de finalización del contrato de las cláusulas anteriores, serán causas en virtud de las cuales el ARRENDADOR estará facultado para resolver de pleno derecho el contrato de arrendamiento, el impago de la renta pactada, de la fianza y depósito o de cualquiera del resto de cantidades cuyo pago se ha pactado a su cargo.')
        doc.add_paragraph('El Arrendatario queda obligado a: ')
        doc.add_paragraph('• Respetar las Normas de Comunidad con que cuente el inmueble, así como las que se establezcan en el futuro sobre portería, conserjería, ascensores, alumbrado, limpiezas y demás servicios.')
        doc.add_paragraph('• No realizar actividades molestas, insalubres, nocivas, peligrosas o ilícitas y a observar en todo momento las Ordenanzas Estatales, autonómicas y municipales vigentes, o que se establezcan en el futuro.')
        doc.add_paragraph('• Una vez finalizado el presente contrato, la vivienda deberá quedar limpia y en buen estado de pintura, habiendo sido retirados todos los enseres personales, incluyendo alimentos, productos de limpieza, artículos personales, etc. En caso contrario, se descontará de la fianza hasta donde alcance, el servicio de pintura de las paredes y la limpieza en general de la vivienda.')
        doc.add_paragraph('• Queda totalmente prohibida la estancia y/o tenencia de mascotas en la vivienda.')
        doc.add_paragraph()
        
        doc.add_paragraph('DÉCIMOTERCERA.- Si el arrendatario, titular de este contrato, abandonara la vivienda por un plazo superior a 40 días, sin previa notificación a la parte arrendadora, ésta procederá al correspondiente desahucio por abandono de la vivienda.')
        doc.add_paragraph()
        
        doc.add_paragraph('DÉCIMOCUARTA.- Las partes se someten a la Jurisdicción y Tribunales de ' + (form_data.get('jurisdiccion_ciudad') or AGENCIA['ciudad']) + ', para cuantas incidencias puedan surgir en la interpretación o cumplimiento de este contrato, por ser este el lugar donde se encuentra sita la finca, de conformidad con lo establecido en la vigente Ley de Enjuiciamiento Civil.')
        doc.add_paragraph()
        
        doc.add_paragraph('DÉCIMOQUINTA.- A efectos de recibir cualquier notificación vinculada con los derechos y obligaciones reconocidos en este contrato se designa la dirección que consta en el encabezamiento del contrato para el arrendador, y el de la vivienda que es objeto de arrendamiento para el arrendatario.')
        doc.add_paragraph()
        
        doc.add_paragraph('Asimismo, y a fin de facilitar las comunicaciones entre las partes se designan las siguientes direcciones de correo electrónico, siempre que se garantice la autenticidad de la comunicación y de su contenido y quede constancia fehaciente de la emisión y recepción íntegras y del momento en que se hicieron.')
        doc.add_paragraph()
        
        doc.add_paragraph('Por la parte arrendataria:')
        doc.add_paragraph('- Mail: ' + form_data['arrendatario_email'])
        doc.add_paragraph('- Número de teléfono: ' + form_data['arrendatario_telefono'])
        doc.add_paragraph('Por la parte arrendadora:')
        doc.add_paragraph('- Mail: ' + form_data['arrendador_email'])
        doc.add_paragraph('- Número de teléfono: ' + form_data['arrendador_telefono'])
        doc.add_paragraph()
        
        doc.add_paragraph('DÉCIMOSEXTA.- Los comparecientes, de plena conformidad, firman y rubrican el presente documento en todas sus hojas, por duplicado ejemplar y a un sólo efecto, en la ciudad y fecha que figura en el encabezamiento.')
        doc.add_paragraph()
        
        # Datos del arrendador
        arrendador_nombre = form_data['arrendador_nombre_tratamiento']
        arrendador_doc = form_data['arrendador_documento_completo'].split(' ')[-1]
        arrendador_telefono = form_data['arrendador_telefono']
        arrendador_email = form_data['arrendador_email']
        
        # Datos del arrendatario
        arrendatario_nombre = form_data['arrendatario_nombre_tratamiento']
        arrendatario_doc = form_data['arrendatario_documento_completo'].split(' ')[-1]
        arrendatario_telefono = form_data['arrendatario_telefono']
        arrendatario_email = form_data['arrendatario_email']
        
        # Encabezado de firmas
        doc.add_paragraph('LA PARTE ARRENDADORA' + ' ' * 50 + 'LA PARTE ARRENDATARIA')
        doc.add_paragraph()
        doc.add_paragraph()
        
        # Firma arrendador (izquierda)
        p = doc.add_paragraph()
        p.add_run(arrendador_nombre).bold = True
        p.add_run('\nDNI/NIE: ' + arrendador_doc)
        p.add_run('\nTeléfono: ' + arrendador_telefono)
        p.add_run('\nEmail: ' + arrendador_email)
        
        # Firma arrendatario (derecha)
        p = doc.add_paragraph()
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.add_run(arrendatario_nombre).bold = True
        p.add_run('\nDNI/NIE: ' + arrendatario_doc)
        p.add_run('\nTeléfono: ' + arrendatario_telefono)
        p.add_run('\nEmail: ' + arrendatario_email)
        
        # Espacio para firmas
        doc.add_paragraph()
        doc.add_paragraph()
        doc.add_paragraph('____________________________')
        doc.add_paragraph('Firma del Arrendador')
        
        doc.add_paragraph()
        doc.add_paragraph()
        doc.add_paragraph('____________________________')
        doc.add_paragraph('Firma del Arrendatario')
        
        # Guardar el documento
        file_stream = BytesIO()
        doc.save(file_stream)
        file_stream.seek(0)
        
        # Nombre del archivo
        nombre_archivo = f"contrato_arrendamiento_{form_data['arrendatario_nombre_tratamiento'].replace(' ', '_')}.docx"
        
        return send_file(
            file_stream,
            as_attachment=True,
            download_name=nombre_archivo,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )
        
    except Exception as e:
        flash(f'Error al generar el contrato: {str(e)}', 'danger')
        return render_template('propuesta.html', form_data=form_data)

if __name__ == '__main__':
    # Dirección, puerto y modo depuración, desde el entorno (ver .env.example). Por defecto
    # solo atiende a este equipo y sin depurador; HOST=0.0.0.0 la abre a la red local.
    host = _entorno('HOST', '127.0.0.1')
    port = int(_entorno('PORT', '5000'))
    debug = _entorno('FLASK_DEBUG', '0').lower() in ('1', 'true', 'si', 'sí')
    app.run(host=host, port=port, debug=debug)
