from flask import Flask, render_template, request, send_file
import os
import zipfile
import xml.etree.ElementTree as ET
from io import BytesIO
from openpyxl import Workbook
import pandas as pd
from datetime import datetime
import traceback
import re
import re

app = Flask(__name__)

# Namespaces actualizados
namespaces_33 = {
    'cfdi': 'http://www.sat.gob.mx/cfd/3',
    'tfd': 'http://www.sat.gob.mx/TimbreFiscalDigital'
}

namespaces_40 = {
    'cfdi': 'http://www.sat.gob.mx/cfd/4',
    'tfd': 'http://www.sat.gob.mx/TimbreFiscalDigital',
    'nomina12': 'http://www.sat.gob.mx/nomina12'
}


def parse_xml(xml_content):
    """
    Parsea el contenido de un archivo XML para extraer el RFC y el Nombre del cliente.
    Intenta primero con la versión 4.0 y luego con la 3.3 si falla.
    """
    try:
        # print("🔧 Parsing XML (trying v4.0 first)...")
        root = ET.fromstring(xml_content)

        # Try parsing with version 4.0 namespaces first
        receptor = root.find('cfdi:Receptor', namespaces_40)
        if receptor is not None:
            rfc = receptor.get('Rfc')
            nombre = receptor.get('Nombre')
            # print(f"✅ v4.0 success: RFC={rfc}, Nombre={nombre}")
            return rfc, nombre

        # If 4.0 fails, try with version 3.3 namespaces
        # print("⚠️ v4.0 failed, trying v3.3...")
        receptor = root.find('cfdi:Receptor', namespaces_33)
        if receptor is not None:
            rfc = receptor.get('Rfc')
            nombre = receptor.get('Nombre')
            # print(f"✅ v3.3 success: RFC={rfc}, Nombre={nombre}")
            return rfc, nombre

        # print("❌ No <Receptor> found in XML.")
        return None, None

    except ET.ParseError as e:
        # print(f"❌ XML ParseError: {e}")
        # traceback.print_exc()
        return None, None
    except Exception as e:
        # print(f"❌ Unexpected error in parse_xml: {e}")
        # traceback.print_exc()
        return None, None


def extract_cfdi_data_from_zip(zip_ref):
    """
    Procesa un archivo ZIP, extrae datos de todos los archivos XML CFDI y devuelve un DataFrame.
    Incluye Puesto y Departamento desde nómina, y campos OC/SO/PO desde Addenda.
    """
    print("\n📂 Iniciando extracción de datos CFDI desde ZIP...")
    data_list = []

    for file_info in zip_ref.infolist():
        if file_info.filename.lower().endswith('.xml'):
            # print(f"\n📄 Procesando: {file_info.filename}")
            try:
                with zip_ref.open(file_info) as xml_file:
                    xml_content = xml_file.read()
                    try:
                        root = ET.fromstring(xml_content)
                    except ET.ParseError as e:
                        print(f"❌ XML inválido en {file_info.filename}: {e}")
                        continue

                    comprobante = root.attrib
                    version = comprobante.get('Version', '4.0')
                    # print(f"ℹ️ Versión del CFDI: {version}")
                    namespaces = namespaces_40 if version == '4.0' else namespaces_33

                    # === Datos generales del CFDI ===
                    folio = comprobante.get('Folio', '')
                    serie = comprobante.get('Serie', '')
                    fecha = comprobante.get('Fecha', '')
                    subtotal = comprobante.get('SubTotal', '')
                    total = comprobante.get('Total', '')
                    moneda = comprobante.get('Moneda', '')

                    try:
                        fecha_formateada = datetime.strptime(fecha.split('T')[0], '%Y-%m-%d').date()
                    except Exception as e:
                        # print(f"⚠️ Error al parsear fecha '{fecha}': {e}")
                        fecha_formateada = None

                    # Emisor
                    emisor = root.find('cfdi:Emisor', namespaces)
                    rfc_emisor = emisor.attrib.get('Rfc', '') if emisor is not None else ''
                    nombre_emisor = emisor.attrib.get('Nombre', '') if emisor is not None else ''

                    # Receptor
                    receptor = root.find('cfdi:Receptor', namespaces)
                    rfc_receptor = receptor.attrib.get('Rfc', '') if receptor is not None else ''
                    nombre_receptor = receptor.attrib.get('Nombre', '') if receptor is not None else ''

                    # Timbre fiscal
                    timbre = root.find('.//tfd:TimbreFiscalDigital', namespaces)
                    uuid = timbre.attrib.get('UUID', '') if timbre is not None else ''
                    folio_uuid = f"{folio}-{uuid}" if folio and uuid else ''

                    # Conceptos
                    conceptos = root.find('cfdi:Conceptos', namespaces)
                    detalles_conceptos = []
                    if conceptos is not None:
                        secuencia = 1
                        for concepto in conceptos.findall('cfdi:Concepto', namespaces):
                            descripcion = concepto.attrib.get('Descripcion', '')
                            cantidad = concepto.attrib.get('Cantidad', '0')
                            valor_unitario = concepto.attrib.get('ValorUnitario', '0')
                            importe = concepto.attrib.get('Importe', '0')
                            no_identificacion = concepto.attrib.get('NoIdentificacion', '')
                            unidad = concepto.attrib.get('Unidad', '')
                            detalles_conceptos.append({
                                'descripcion': descripcion,
                                'cantidad': cantidad,
                                'valor_unitario': valor_unitario,
                                'importe': importe,
                                'no_identificacion': no_identificacion,
                                'unidad': unidad,
                                'secuencia_partida': secuencia
                            })
                            secuencia += 1

                    # === Extraer oc1, SalesOrder, PurchaseOrder ===
                    oc1_value = ''
                    sales_order = ''
                    purchase_order = ''

                    # Búsqueda robusta: cualquier nodo con atributo 'oc1'
                    for elem in root.iter():
                        if 'oc1' in elem.attrib:
                            oc1_value = elem.get('oc1', '').strip()
                            # print(f"🔍 oc1 encontrado: '{oc1_value}'")
                            break

                    if oc1_value:
                        # Sales Order
                        so_match = re.search(r"Sales\s*Order[:\s]*([A-Za-z0-9\-]+)", oc1_value, re.IGNORECASE)
                        sales_order = so_match.group(1).strip() if so_match else ''

                        # Purchase Order (flexible spelling)
                        po_match = re.search(r"Pur\w{0,6}ase\s*Order[:\s]*([A-Za-z0-9\-]+)", oc1_value, re.IGNORECASE)
                        if po_match:
                            purchase_order = po_match.group(1).strip()
                        else:
                            # Fallback: último número con ≥4 dígitos
                            nums = re.findall(r"([0-9]{4,}[A-Za-z0-9\-]*)", oc1_value)
                            if nums:
                                purchase_order = nums[-1].strip()

                    # === Nómina: Puesto y Departamento ===
                    puesto = ''
                    departamento = ''
                    nomina_receptor = root.find('.//nomina12:Nomina/nomina12:Receptor', namespaces)
                    if nomina_receptor is not None:
                        puesto = nomina_receptor.get('Puesto', '')
                        departamento = nomina_receptor.get('Departamento', '')
                        # print(f"💼 Nómina: Puesto='{puesto}', Depto='{departamento}'")

                    # === Armar registro ===
                    data = {
                        'folioSerie': serie + folio,
                        'uuid': uuid,
                        'PurchaseOrder': purchase_order,
                        'fecha': fecha_formateada,
                        'conceptos': detalles_conceptos,
                        'folio': folio,
                        'serie': serie,
                        'rfc_receptor': rfc_receptor,
                        'folio_uuid': folio_uuid,
                        'nombre_receptor': nombre_receptor,
                        'subtotal': subtotal,
                        'total': total,
                        'moneda': moneda,
                        'rfc_emisor': rfc_emisor,
                        'nombre_emisor': nombre_emisor,
                        'ruta_archivo': file_info.filename,
                        'oc1': oc1_value,
                        'SalesOrder': sales_order,
                        'Puesto': puesto,
                        'Departamento': departamento
                    }

                    data_list.append(data)
                    # print(f"✅ Archivo procesado exitosamente: {file_info.filename}")

            except Exception as e:
                print(f"💥 ERROR FATAL al procesar {file_info.filename}: {e}")
                traceback.print_exc()

    print(f"\n📊 Total de XMLs procesados: {len(data_list)}")

    if not data_list:
        print("❌ Ningún XML válido encontrado en el ZIP.")
        return pd.DataFrame()

    # === Convertir a DataFrame ===
    try:
        df = pd.DataFrame(data_list)
        print(f"📈 DataFrame inicial: {df.shape[0]} filas, {df.shape[1]} columnas")

        df = df.explode('conceptos').reset_index(drop=True)
        print(f"🔧 Filas después de explode(conceptos): {len(df)}")

        def safe_get(d, key, default=''):
            return d.get(key, default) if isinstance(d, dict) else default

        def safe_float(val):
            try:
                return float(val) if val != '' else 0.0
            except (ValueError, TypeError):
                return 0.0

        df['descripcion'] = df['conceptos'].apply(lambda x: safe_get(x, 'descripcion'))
        df['cantidad'] = df['conceptos'].apply(lambda x: safe_float(safe_get(x, 'cantidad')))
        df['valor_unitario'] = df['conceptos'].apply(lambda x: safe_float(safe_get(x, 'valor_unitario')))
        df['importe_concepto'] = df['conceptos'].apply(lambda x: safe_float(safe_get(x, 'importe')))
        df['no_identificacion'] = df['conceptos'].apply(lambda x: safe_get(x, 'no_identificacion'))
        df['unidad'] = df['conceptos'].apply(lambda x: safe_get(x, 'unidad'))
        df['Secuencia_Partida'] = df['conceptos'].apply(lambda x: safe_get(x, 'secuencia_partida'))

        df = df.drop(columns=['conceptos'])

        df['subtotal'] = pd.to_numeric(df['subtotal'], errors='coerce').fillna(0)
        df['total'] = pd.to_numeric(df['total'], errors='coerce').fillna(0)

        print(f"✅ DataFrame final listo: {df.shape[0]} filas, {df.shape[1]} columnas")
        return df

    except Exception as e:
        print(f"💥 Error al construir el DataFrame: {e}")
        traceback.print_exc()
        return pd.DataFrame()


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        print("\n📥 ¡Nuevo archivo ZIP recibido!")
        zip_file = request.files["zip_file"]
        if not zip_file or not zip_file.filename.endswith(".zip"):
            print("❌ Archivo no válido: no es ZIP")
            return "Por favor, carga un archivo ZIP válido.", 400

        try:
            with zipfile.ZipFile(zip_file, 'r') as zip_ref:
                pdf_to_xml_map = {}

                # Primera pasada: mapear XML → (RFC, Nombre)
                print("\n🔍 Primera pasada: extrayendo RFC y Nombre de XMLs...")
                for file_info in zip_ref.infolist():
                    if file_info.filename.lower().endswith('.xml'):
                        with zip_ref.open(file_info) as xml_file:
                            rfc, nombre = parse_xml(xml_file.read())
                            if rfc and nombre:
                                # Prepara el nombre de la carpeta: elimina caracteres no válidos para una ruta
                                cleaned_nombre = re.sub(r'[\\/:*?"<>|]', '', nombre).strip()
                                base_name = os.path.splitext(os.path.basename(file_info.filename))[0]
                                pdf_to_xml_map[base_name] = (rfc, cleaned_nombre) # Usar nombre limpio para la ruta
                                print(f"📝 Mapeado: {base_name} → {rfc}_{cleaned_nombre}")

                # Crear ZIP organizado
                organized_zip = BytesIO()
                with zipfile.ZipFile(organized_zip, 'w', zipfile.ZIP_DEFLATED) as new_zip:
                    print("\n📁 Organizando archivos por cliente...")
                    for file_info in zip_ref.infolist():
                        base_name = os.path.splitext(os.path.basename(file_info.filename))[0]
                        if base_name in pdf_to_xml_map:
                            rfc, cleaned_nombre = pdf_to_xml_map[base_name]
                            
                            # === CAMBIO SOLICITADO AQUÍ ===
                            client_folder = f"{rfc}_{cleaned_nombre}" 
                            # ==============================
                            
                            with zip_ref.open(file_info) as source_file:
                                dest_path = os.path.join(client_folder, os.path.basename(file_info.filename))
                                new_zip.writestr(dest_path, source_file.read())
                                print(f"💾 Guardado: {dest_path}")

                    # Generar reporte_simple.xlsx
                    print("\n📊 Generando reporte_simple.xlsx...")
                    wb = Workbook()
                    ws = wb.active
                    ws.title = "Reporte"
                    ws.append(["Nombre del Archivo", "Nombre del Cliente", "RFC"])
                    for base_name, (rfc, nombre) in pdf_to_xml_map.items():
                         # En el reporte usamos el nombre original/limpio, no la concatenación.
                        ws.append([base_name, nombre, rfc]) 
                    excel_file = BytesIO()
                    wb.save(excel_file)
                    excel_file.seek(0)
                    new_zip.writestr("reporte_simple.xlsx", excel_file.getvalue())

                    # Generar datos_cfdi.xlsx
                    print("\n📊 Generando datos_cfdi.xlsx...")
                    df = extract_cfdi_data_from_zip(zip_ref)
                    if df.empty:
                        print("⚠️ DataFrame vacío: no se generará datos_cfdi.xlsx")
                        # Crear un Excel con mensaje
                        wb2 = Workbook()
                        ws2 = wb2.active
                        ws2.title = "Error"
                        ws2.append(["⚠️ No se encontraron XMLs válidos en el ZIP."])
                        cfdi_excel = BytesIO()
                        wb2.save(cfdi_excel)
                        cfdi_excel.seek(0)
                        new_zip.writestr("datos_cfdi.xlsx", cfdi_excel.getvalue())
                    else:
                        cfdi_excel = BytesIO()
                        df.to_excel(cfdi_excel, index=False, engine='openpyxl')
                        cfdi_excel.seek(0)
                        new_zip.writestr("datos_cfdi.xlsx", cfdi_excel.getvalue())
                        print("✅ datos_cfdi.xlsx generado con éxito.")

            # Enviar ZIP
            organized_zip.seek(0)
            print("\n📤 Enviando ZIP organizado al cliente...")
            return send_file(
                organized_zip,
                as_attachment=True,
                download_name="Facturas_Organizadas_files.zip",
                mimetype="application/zip"
            )

        except Exception as e:
            print(f"💥 Error general en /: {e}")
            traceback.print_exc()
            return f"Error interno al procesar el archivo: {str(e)}", 500

    return render_template("index.html")


if __name__ == "__main__":
    print("🚀 Iniciando servidor Flask en http://localhost:5000")
    print("💡 Sube un ZIP con archivos .xml para organizarlos.")
    app.run(debug=True, host="0.0.0.0", port=5000)