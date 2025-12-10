from flask import Flask, render_template, request, send_file
import os
import zipfile
import xml.etree.ElementTree as ET
from io import BytesIO
from openpyxl import Workbook
import re
import traceback

app = Flask(__name__)

# Namespaces
namespaces_33 = {
    'cfdi': 'http://www.sat.gob.mx/cfd/3',
    'tfd': 'http://www.sat.gob.mx/TimbreFiscalDigital'
}
namespaces_40 = {
    'cfdi': 'http://www.sat.gob.mx/cfd/4',
    'tfd': 'http://www.sat.gob.mx/TimbreFiscalDigital',
    'nomina12': 'http://www.sat.gob.mx/nomina12'
}

def parse_rfc_nombre(xml_content):
    """Extrae RFC y Nombre del receptor (v4.0 o v3.3)"""
    try:
        root = ET.fromstring(xml_content)
        # Intentar v4.0
        receptor = root.find('cfdi:Receptor', namespaces_40)
        if receptor is not None:
            return receptor.get('Rfc'), receptor.get('Nombre')
        # Intentar v3.3
        receptor = root.find('cfdi:Receptor', namespaces_33)
        if receptor is not None:
            return receptor.get('Rfc'), receptor.get('Nombre')
    except Exception:
        pass
    return None, None

def extract_all_data_and_map(zip_ref):
    """
    Una sola pasada: extrae todos los datos necesarios y genera:
    - pdf_to_xml_map (para organizar el ZIP)
    - lista de filas para datos_cfdi.xlsx
    """
    pdf_to_xml_map = {}
    cfdi_rows = []

    for file_info in zip_ref.infolist():
        if not file_info.filename.lower().endswith('.xml'):
            continue

        try:
            with zip_ref.open(file_info) as xml_file:
                xml_content = xml_file.read()
                root = ET.fromstring(xml_content)
        except Exception:
            continue

        # --- Extraer versión ---
        version = root.attrib.get('Version', '4.0')
        ns = namespaces_40 if version == '4.0' else namespaces_33

        # --- Emisor y Receptor ---
        emisor = root.find('cfdi:Emisor', ns)
        rfc_emisor = emisor.get('Rfc', '') if emisor is not None else ''
        nombre_emisor = emisor.get('Nombre', '') if emisor is not None else ''

        receptor = root.find('cfdi:Receptor', ns)
        rfc_receptor = receptor.get('Rfc', '') if receptor is not None else ''
        nombre_receptor = receptor.get('Nombre', '') if receptor is not None else ''

        if not (rfc_receptor and nombre_receptor):
            continue

        base_name = os.path.splitext(os.path.basename(file_info.filename))[0]
        cleaned_nombre = re.sub(r'[\\/:*?"<>|]', '', nombre_receptor).strip()
        client_folder = f"{rfc_receptor}_{cleaned_nombre}"
        pdf_to_xml_map[base_name] = (rfc_receptor, cleaned_nombre, client_folder)

        # --- UUID ---
        timbre = root.find('.//tfd:TimbreFiscalDigital', ns)
        uuid = timbre.get('UUID', '') if timbre is not None else ''

        # --- Addenda: oc1, SalesOrder, PurchaseOrder ---
        oc1_value = ''
        sales_order = ''
        purchase_order = ''
        for elem in root.iter():
            if 'oc1' in elem.attrib:
                oc1_value = elem.get('oc1', '').strip()
                break

        if oc1_value:
            so_match = re.search(r"Sales\s*Order[:\s]*([A-Za-z0-9\-]+)", oc1_value, re.IGNORECASE)
            sales_order = so_match.group(1).strip() if so_match else ''
            po_match = re.search(r"Pur\w{0,6}ase\s*Order[:\s]*([A-Za-z0-9\-]+)", oc1_value, re.IGNORECASE)
            if po_match:
                purchase_order = po_match.group(1).strip()
            else:
                nums = re.findall(r"([0-9]{4,}[A-Za-z0-9\-]*)", oc1_value)
                purchase_order = nums[-1].strip() if nums else ''

        # --- Nómina ---
        puesto = ''
        departamento = ''
        nomina_receptor = root.find('.//nomina12:Nomina/nomina12:Receptor', namespaces_40)
        if nomina_receptor is not None:
            puesto = nomina_receptor.get('Puesto', '')
            departamento = nomina_receptor.get('Departamento', '')

        # --- Conceptos (partidas) ---
        conceptos = root.find('cfdi:Conceptos', ns)
        if conceptos is not None:
            for idx, concepto in enumerate(conceptos.findall('cfdi:Concepto', ns), 1):
                row = [
                    base_name,
                    uuid,
                    purchase_order,
                    root.attrib.get('Fecha', '').split('T')[0] if 'T' in root.attrib.get('Fecha', '') else root.attrib.get('Fecha', ''),
                    concepto.get('Descripcion', ''),
                    concepto.get('Cantidad', '0'),
                    concepto.get('ValorUnitario', '0'),
                    concepto.get('Importe', '0'),
                    concepto.get('NoIdentificacion', ''),
                    concepto.get('Unidad', ''),
                    idx,
                    rfc_receptor,
                    nombre_receptor,
                    rfc_emisor,
                    nombre_emisor,
                    oc1_value,
                    sales_order,
                    puesto,
                    departamento
                ]
                cfdi_rows.append(row)

    return pdf_to_xml_map, cfdi_rows

@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        zip_file = request.files.get("zip_file")
        if not zip_file or not zip_file.filename.endswith(".zip"):
            return "Por favor, carga un archivo ZIP válido.", 400

        try:
            with zipfile.ZipFile(zip_file, 'r') as zip_ref:
                # Una sola pasada: extraer todo
                pdf_to_xml_map, cfdi_rows = extract_all_data_and_map(zip_ref)

                # Crear ZIP organizado
                organized_zip = BytesIO()
                with zipfile.ZipFile(organized_zip, 'w', zipfile.ZIP_DEFLATED) as new_zip:
                    # Escribir archivos originales en carpetas
                    for file_info in zip_ref.infolist():
                        base_name = os.path.splitext(os.path.basename(file_info.filename))[0]
                        if base_name in pdf_to_xml_map:
                            _, _, client_folder = pdf_to_xml_map[base_name]
                            dest_path = os.path.join(client_folder, os.path.basename(file_info.filename))
                            new_zip.writestr(dest_path, zip_ref.read(file_info))

                    # reporte_simple.xlsx
                    wb1 = Workbook()
                    ws1 = wb1.active
                    ws1.title = "Reporte"
                    ws1.append(["Nombre del Archivo", "Nombre del Cliente", "RFC"])
                    for base_name, (rfc, nombre, _) in pdf_to_xml_map.items():
                        ws1.append([base_name, nombre, rfc])
                    excel1 = BytesIO()
                    wb1.save(excel1)
                    new_zip.writestr("reporte_simple.xlsx", excel1.getvalue())

                    # datos_cfdi.xlsx (sin pandas)
                    wb2 = Workbook()
                    ws2 = wb2.active
                    ws2.title = "CFDI"
                    headers = [
                        "folioSerie", "uuid", "PurchaseOrder", "fecha", "descripcion", "cantidad",
                        "valor_unitario", "importe_concepto", "no_identificacion", "unidad",
                        "Secuencia_Partida", "rfc_receptor", "nombre_receptor", "rfc_emisor",
                        "nombre_emisor", "oc1", "SalesOrder", "Puesto", "Departamento"
                    ]
                    ws2.append(headers)
                    for row in cfdi_rows:
                        ws2.append(row)
                    excel2 = BytesIO()
                    wb2.save(excel2)
                    new_zip.writestr("datos_cfdi.xlsx", excel2.getvalue())

                organized_zip.seek(0)
                return send_file(
                    organized_zip,
                    as_attachment=True,
                    download_name="Facturas_Organizadas.zip",
                    mimetype="application/zip"
                )

        except Exception as e:
            traceback.print_exc()
            return f"Error al procesar el archivo: {str(e)}", 500

    return render_template("index.html")

if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)