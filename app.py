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
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024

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

            # Leer Excel
            wb = openpyxl.load_workbook(excel_path)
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
            del wb
            gc.collect()

            if not rows:
                return jsonify({'error': 'El Excel no tiene datos validos'}), 400

            # Extraer texto con pypdf (mucho mas liviano que pdfplumber)
            reader = PdfReader(pdf_path)
            page_texts = {}
            for i, page in enumerate(reader.pages):
                try:
                    page_texts[i] = page.extract_text() or ''
                except Exception:
                    page_texts[i] = ''
            gc.collect()

            def normalize_factura(f):
                # Si es un numero flotante (ej: 3400.0), convertir a entero primero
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

            def page_matches(text, factura_base):
                return bool(re.search(re.escape(factura_base), text, re.IGNORECASE))

            zip_path = os.path.join(tmpdir, 'retenciones.zip')
            generados = set()

            with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
                for row in rows:
                    factura_base = normalize_factura(row['factura'])
                    output_name = row['output_name'] + '.pdf'

                    if output_name in generados:
                        continue

                    matching_pages = [
                        idx for idx, text in page_texts.items()
                        if page_matches(text, factura_base)
                    ]

                    if matching_pages:
                        writer = PdfWriter()
                        for idx in sorted(matching_pages):
                            writer.add_page(reader.pages[idx])
                        pdf_out = io.BytesIO()
                        writer.write(pdf_out)
                        zf.writestr(output_name, pdf_out.getvalue())
                        generados.add(output_name)
                        pdf_out.close()
                        del writer
                        gc.collect()

            with open(zip_path, 'rb') as f:
                zip_data = f.read()

            return send_file(
                io.BytesIO(zip_data),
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
