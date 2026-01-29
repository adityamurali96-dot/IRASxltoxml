"""
Flask web application for IRAS CbC Excel to XML converter.
Provides a web interface for uploading Excel files and downloading converted XML.
"""

import os
import tempfile
from flask import Flask, request, render_template, send_file, jsonify
from werkzeug.utils import secure_filename
from cbc_xml_converter import convert_excel_to_xml

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size
app.config['UPLOAD_EXTENSIONS'] = ['.xlsx', '.xls']

def allowed_file(filename):
    """Check if the file has an allowed extension."""
    return '.' in filename and \
           '.' + filename.rsplit('.', 1)[1].lower() in app.config['UPLOAD_EXTENSIONS']


@app.route('/')
def index():
    """Render the main upload page."""
    return render_template('index.html')


@app.route('/health')
def health():
    """Health check endpoint for Railway."""
    return jsonify({'status': 'healthy'}), 200


@app.route('/convert', methods=['POST'])
def convert():
    """Handle file upload and conversion."""
    if 'file' not in request.files:
        return jsonify({'error': 'No file provided'}), 400

    file = request.files['file']

    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400

    if not allowed_file(file.filename):
        return jsonify({'error': 'Invalid file type. Please upload an Excel file (.xlsx or .xls)'}), 400

    try:
        # Save uploaded file to temp location
        filename = secure_filename(file.filename)
        with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_input:
            file.save(tmp_input.name)
            input_path = tmp_input.name

        # Create temp file for output
        with tempfile.NamedTemporaryFile(delete=False, suffix='.xml', mode='w') as tmp_output:
            output_path = tmp_output.name

        # Convert Excel to XML
        xml_content = convert_excel_to_xml(input_path, output_path)

        # Clean up input file
        os.unlink(input_path)

        # Generate output filename based on input
        output_filename = filename.rsplit('.', 1)[0] + '_CbC.xml'

        # Send the XML file as download
        response = send_file(
            output_path,
            mimetype='application/xml',
            as_attachment=True,
            download_name=output_filename
        )

        # Schedule cleanup of output file after response
        @response.call_on_close
        def cleanup():
            try:
                os.unlink(output_path)
            except:
                pass

        return response

    except Exception as e:
        # Clean up any temp files on error
        try:
            if 'input_path' in locals():
                os.unlink(input_path)
            if 'output_path' in locals():
                os.unlink(output_path)
        except:
            pass

        return jsonify({'error': str(e)}), 500


@app.route('/api/convert', methods=['POST'])
def api_convert():
    """API endpoint that returns XML content directly."""
    if 'file' not in request.files:
        return jsonify({'error': 'No file provided'}), 400

    file = request.files['file']

    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400

    if not allowed_file(file.filename):
        return jsonify({'error': 'Invalid file type. Please upload an Excel file (.xlsx or .xls)'}), 400

    try:
        # Save uploaded file to temp location
        with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_input:
            file.save(tmp_input.name)
            input_path = tmp_input.name

        # Convert Excel to XML (no output file, just get string)
        xml_content = convert_excel_to_xml(input_path)

        # Clean up input file
        os.unlink(input_path)

        return xml_content, 200, {'Content-Type': 'application/xml'}

    except Exception as e:
        try:
            if 'input_path' in locals():
                os.unlink(input_path)
        except:
            pass

        return jsonify({'error': str(e)}), 500


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
