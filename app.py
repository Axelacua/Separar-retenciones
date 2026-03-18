from flask import Flask, request, render_template, send_file, jsonify
from pypdf import PdfReader, PdfWriter
import pdfplumber
import openpyxl
import zipfile
import re
import os
import io
import tempfile

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB máximo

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
        return jsonify({'error': 'Seleccioná ambos archivos'}), 400

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = os.path.join(tmpdir, 'retenciones.pdf')
            excel_path = os.path.join(tmpdir, 'query.xlsx')
            pdf_file.save(pdf_path)
            excel_file.save(excel_path)

            # Leer Excel
            wb = openpyxl.load_workbook(excel_path)
            ws = wb.active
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

            if not rows:
                return jsonify({'error': 'El Excel no tiene datos válidos'}), 400

            # Leer páginas del PDF
            page_texts = {}
            with pdfplumber.open(pdf_path) as pdf:
                for i, page in enumerate(pdf.pages):
                    page_texts[i] = page.extract_text() or ''

            reader = PdfReader(pdf_path)

            def normalize_factura(f):
                f = str(f).strip().upper()
                f = re.sub(r'/\d+$', '', f)
                return f

            def page_matches(text, factura_base):
                return bool(re.search(re.escape(factura_base), text, re.IGNORECASE))

            zip_buffer = io.BytesIO()
            generados = []

            with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
                for row in rows:
                    factura_base = normalize_factura(row['factura'])
                    output_name = row['output_name'] + '.pdf'

                    if output_name in [g['archivo'] for g in generados]:
                        continue

                    matching_pages = [
                        idx for idx, text in page_texts.items()
                        if page_matches(text, factura_base)
                    ]

                    if matching_pages:
                        writer = PdfWriter()
                        for idx in sorted(matching_pages):
                            writer.add_page(reader.pages[idx])

                        pdf_bytes = io.BytesIO()
                        writer.write(pdf_bytes)
                        zf.writestr(output_name, pdf_bytes.getvalue())
                        generados.append({'nombre': row['nombre'], 'archivo': output_name})

            zip_buffer.seek(0)
            return send_file(
                zip_buffer,
                mimetype='application/zip',
                as_attachment=True,
                download_name='retenciones.zip'
            )

    except Exception as e:
        return jsonify({'error': f'Error procesando archivos: {str(e)}'}), 500

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=8080)
```

Y después en Railway → tu servicio → **Variables** → agregá:
- `PORT` = `8080`

Y en Railway → tu servicio → **Settings** → buscá **"Start Command"** y escribí ahí directamente:
```
gunicorn app:app --bind 0.0.0.0:8080
