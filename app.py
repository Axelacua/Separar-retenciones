from flask import Flask, request, render_template, send_file, jsonify
from pypdf import PdfReader, PdfWriter
import openpyxl
import zipfile
import re
import os
import io
import tempfile
import gc
import traceback

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 30 * 1024 * 1024


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/procesar', methods=['POST'])
def procesar():
    if 'pdf' not in request.files or 'excel' not in request.files:
        return jsonify({'error': 'Faltan archivos'}), 400

    pdf_file = request.files['pdf']
    excel_file = request.files['excel']

    if pdf_file.filename == '' or excel_file.filename == '':
        return jsonify({'error': 'Selecciona ambos archivos'}), 400

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = os.path.join(tmpdir, 'retenciones.pdf')
            excel_path = os.path.join(tmpdir, 'query.xlsx')
            pdf_file.save(pdf_path)
            excel_file.save(excel_path)

            # Liberar archivos del request
            del pdf_file, excel_file
            gc.collect()

            # Leer Excel con read_only para usar menos memoria
            wb = openpyxl.load_workbook(excel_path, read_only=True)
            ws = wb["Hoja1"] if "Hoja1" in wb.sheetnames else wb.active
            rows = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if len(row) < 3:
                    continue
                nombre, factura, observacion = row[0], row[1], row[2]
                if nombre and factura and observacion and str(factura).strip() != '#N/A':
                    rows.append({
                        'nombre': str(nombre).strip(),
                        'factura': str(factura).strip(),
                        'output_name': str(observacion).strip().upper()
                    })
            wb.close()
            del wb, ws
            gc.collect()

            if not rows:
                return jsonify({'error': 'El Excel no tiene datos validos'}), 400

            def normalize_factura(f):
                try:
                    f_float = float(str(f).strip())
                    if f_float == int(f_float):
                        f = str(int(f_float))
                    else:
                        f = str(f).strip()
                except (ValueError, TypeError):
                    f = str(f).strip()
                f = f.upper()
                f = re.sub(r'/\d+$', '', f)
                return f

            # Pre-compilar patrones de busqueda
            facturas = []
            generados = set()
            for row in rows:
                output_name = row['output_name'] + '.pdf'
                if output_name in generados:
                    continue
                factura_base = normalize_factura(row['factura'])
                pattern = re.compile(re.escape(factura_base), re.IGNORECASE)
                facturas.append({
                    'output_name': output_name,
                    'pattern': pattern,
                    'pages': []
                })
                generados.add(output_name)

            # Extraer texto pagina por pagina para no acumular todo en memoria
            reader = PdfReader(pdf_path)
            total_pages = len(reader.pages)

            for i in range(total_pages):
                try:
                    text = reader.pages[i].extract_text() or ''
                except Exception:
                    text = ''

                for factura in facturas:
                    if factura['pattern'].search(text):
                        factura['pages'].append(i)

                del text
                # Liberar memoria cada 50 paginas
                if i % 50 == 0:
                    gc.collect()

            # Generar ZIP escribiendo directamente a disco
            zip_path = os.path.join(tmpdir, 'retenciones.zip')

            with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
                for factura in facturas:
                    if not factura['pages']:
                        continue

                    writer = PdfWriter()
                    for idx in sorted(factura['pages']):
                        writer.add_page(reader.pages[idx])

                    # Escribir PDF a archivo temporal, no a memoria
                    pdf_tmp_path = os.path.join(tmpdir, 'tmp_page.pdf')
                    with open(pdf_tmp_path, 'wb') as f:
                        writer.write(f)
                    del writer
                    gc.collect()

                    zf.write(pdf_tmp_path, factura['output_name'])
                    os.remove(pdf_tmp_path)

            # Liberar el reader antes de enviar
            del reader
            gc.collect()

            return send_file(
                zip_path,
                mimetype='application/zip',
                as_attachment=True,
                download_name='retenciones.zip'
            )

    except Exception as e:
        tb = traceback.format_exc()
        print(tb)
        return jsonify({'error': str(e) or tb}), 500


if __name__ == '__main__':
    app.run(host='0.0.0.0', port=8080)
