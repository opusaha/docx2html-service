from flask import Flask, request, jsonify, send_file, render_template
from flask_cors import CORS
import os
from docx import Document
import html
import re
from werkzeug.utils import secure_filename
import uuid
import time
import logging
import base64

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

app = Flask(__name__)

# Enable CORS for all domains and methods (for development)
CORS(app, resources={
    r"/*": {
        "origins": "*",  # Allow all origins
        "methods": ["GET", "POST", "PUT", "DELETE", "OPTIONS", "HEAD"],
        "allow_headers": ["*"],  # Allow all headers
        "expose_headers": ["Content-Type", "Content-Length", "Authorization"],
        "supports_credentials": True,
        "max_age": 3600
    }
})

# Additional CORS headers for better compatibility
@app.after_request
def after_request(response):
    """Add CORS headers to every response"""
    response.headers.add('Access-Control-Allow-Origin', '*')
    response.headers.add('Access-Control-Allow-Headers', 'Content-Type,Authorization,X-Requested-With')
    response.headers.add('Access-Control-Allow-Methods', 'GET,PUT,POST,DELETE,OPTIONS,HEAD')
    response.headers.add('Access-Control-Allow-Credentials', 'true')
    return response

# Configuration
UPLOAD_FOLDER = 'uploads'
ALLOWED_EXTENSIONS = {'docx', 'doc'}
MAX_CONTENT_LENGTH = 16 * 1024 * 1024  # 16MB max file size

# Create uploads directory if it doesn't exist
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

def allowed_file(filename):
    """Check if file extension is allowed"""
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def clean_html(html_content):
    """Clean and format HTML content"""
    html_content = re.sub(r'\s+', ' ', html_content)
    html_content = html_content.strip()
    return html_content

def convert_docx_to_html(docx_path):
    """Convert DOCX file to HTML with basic formatting preservation"""
    try:
        if not os.path.exists(docx_path):
            raise Exception("Document file not found")
        
        if not os.access(docx_path, os.R_OK):
            raise Exception("Document file is not readable")
        
        logger.info(f"Loading document from: {docx_path}")
        
        try:
            doc = Document(docx_path)
            logger.info("Document loaded successfully")
        except Exception as doc_error:
            logger.error(f"Error loading document: {str(doc_error)}")
            raise Exception(f"Failed to load Word document: {str(doc_error)}")
        
        logger.info(f"Document has {len(doc.paragraphs)} paragraphs and {len(doc.tables)} tables")
        
        html_parts = []
        
        # Add basic HTML structure
        html_parts.append('<!DOCTYPE html>')
        html_parts.append('<html lang="en">')
        html_parts.append('<head>')
        html_parts.append('<meta charset="UTF-8">')
        html_parts.append('<meta name="viewport" content="width=device-width, initial-scale=1.0">')
        html_parts.append('<title>Converted Document</title>')
        html_parts.append('<style>')
        html_parts.append('body { font-family: "Times New Roman", Times, serif; line-height: 1.6; margin: 0; color: #000; background-color: #fff; }')
        html_parts.append('.document-container { max-width: 8.5in; margin: 0 auto; padding: 1in; background-color: #fff; min-height: 11in; }')
        html_parts.append('h1, h2, h3, h4, h5, h6 { color: #000; margin-top: 20px; margin-bottom: 10px; font-weight: bold; }')
        html_parts.append('h1 { font-size: 24px; }')
        html_parts.append('h2 { font-size: 20px; }')
        html_parts.append('h3 { font-size: 18px; }')
        html_parts.append('p { margin-bottom: 10px; }')
        html_parts.append('p.center { text-align: center; }')
        html_parts.append('p.right { text-align: right; }')
        html_parts.append('p.justify { text-align: justify; }')
        html_parts.append('table { border-collapse: collapse; margin: 20px 0; border: 1px solid #000; }')
        html_parts.append('th, td { border: 1px solid #000; padding: 8px; text-align: left; vertical-align: top; }')
        html_parts.append('th { background-color: #f2f2f2; font-weight: bold; }')
        html_parts.append('.bold { font-weight: bold; }')
        html_parts.append('.italic { font-style: italic; }')
        html_parts.append('.underline { text-decoration: underline; }')
        html_parts.append('</style>')
        html_parts.append('</head>')
        html_parts.append('<body>')
        html_parts.append('<div class="document-container">')
        
        # Add document title if available
        if hasattr(doc, 'core_properties') and doc.core_properties.title:
            html_parts.append(f'<h1>{html.escape(doc.core_properties.title)}</h1>')
        
        # Process paragraphs and tables in document order
        for element in doc.element.body:
            if element.tag.endswith('p'):  # Paragraph
                paragraph = doc.paragraphs[len([e for e in doc.element.body[:doc.element.body.index(element)] if e.tag.endswith('p')])]
                if not paragraph.text.strip():
                    continue
                    
                # Check paragraph alignment
                align_class = ''
                try:
                    from docx.enum.text import WD_ALIGN_PARAGRAPH
                    if paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER or paragraph.alignment == 1:
                        align_class = ' class="center"'
                    elif paragraph.alignment == WD_ALIGN_PARAGRAPH.RIGHT or paragraph.alignment == 2:
                        align_class = ' class="right"'
                    elif paragraph.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY or paragraph.alignment == 3:
                        align_class = ' class="justify"'
                except ImportError:
                    # Fallback to numeric values
                    if paragraph.alignment == 1:  # CENTER
                        align_class = ' class="center"'
                    elif paragraph.alignment == 2:  # RIGHT
                        align_class = ' class="right"'
                    elif paragraph.alignment == 3:  # JUSTIFY
                        align_class = ' class="justify"'
                
                # Check if this is a heading
                if paragraph.style.name.startswith('Heading'):
                    level = paragraph.style.name[-1] if paragraph.style.name[-1].isdigit() else '1'
                    html_parts.append(f'<h{level}>{html.escape(paragraph.text)}</h{level}>')
                else:
                    # Process runs for formatting
                    formatted_text = process_runs(paragraph.runs)
                    html_parts.append(f'<p{align_class}>{formatted_text}</p>')
                    
            elif element.tag.endswith('tbl'):  # Table
                # Find the corresponding table object
                table_index = len([e for e in doc.element.body[:doc.element.body.index(element)] if e.tag.endswith('tbl')])
                table = doc.tables[table_index]
                
                if not table.rows:
                    continue
                    
                html_parts.append('<table>')
                for row in table.rows:
                    html_parts.append('<tr>')
                    for cell in row.cells:
                        if cell.paragraphs:
                            cell_text = process_runs(cell.paragraphs[0].runs)
                            html_parts.append(f'<td>{cell_text}</td>')
                        else:
                            html_parts.append('<td></td>')
                    html_parts.append('</tr>')
                html_parts.append('</table>')
        
        html_parts.append('</div>')
        html_parts.append('</body>')
        html_parts.append('</html>')
        
        return clean_html('\n'.join(html_parts))
        
    except Exception as e:
        logger.error(f"Conversion failed: {str(e)}")
        raise Exception(f"Error converting document: {str(e)}")

def process_runs(runs):
    """Process text runs to preserve basic formatting"""
    try:
        formatted_parts = []
        
        if not runs:
            return ""
        
        for run in runs:
            try:
                if not hasattr(run, 'text'):
                    continue
                    
                text = html.escape(run.text)
                if not text.strip():
                    continue
                    
                # Apply basic formatting
                classes = []
                
                if hasattr(run, 'bold') and run.bold:
                    classes.append('bold')
                if hasattr(run, 'italic') and run.italic:
                    classes.append('italic')
                if hasattr(run, 'underline') and run.underline:
                    classes.append('underline')
                
                # Apply classes if any
                if classes:
                    class_str = f' class="{" ".join(classes)}"'
                    formatted_parts.append(f'<span{class_str}>{text}</span>')
                else:
                    formatted_parts.append(text)
                    
            except Exception as e:
                logger.warning(f"Error processing run: {str(e)}")
                if hasattr(run, 'text'):
                    formatted_parts.append(html.escape(run.text))
        
        return ''.join(formatted_parts)
    except Exception as e:
        logger.error(f"Error in process_runs: {str(e)}")
        return ""

@app.route('/', methods=['GET'])
def home():
    """Home page with file upload form"""
    return render_template('index.html')

@app.route('/<path:path>', methods=['OPTIONS'])
@app.route('/api/<path:path>', methods=['OPTIONS'])
def handle_options(path=None):
    """Handle preflight OPTIONS requests"""
    return '', 200

@app.route('/convert', methods=['POST'])
def convert_document():
    """Convert uploaded Word document to HTML"""
    try:
        if 'file' not in request.files:
            return jsonify({'error': 'No file uploaded'}), 400
        
        file = request.files['file']
        
        if file.filename == '':
            return jsonify({'error': 'No file selected'}), 400
        
        if not allowed_file(file.filename):
            return jsonify({'error': 'Invalid file type. Only .docx and .doc files are allowed'}), 400
        
        # Check file size
        file.seek(0, 2)
        file_size = file.tell()
        file.seek(0)
        
        if file_size > MAX_CONTENT_LENGTH:
            return jsonify({'error': f'File too large. Maximum size is {MAX_CONTENT_LENGTH // (1024*1024)}MB'}), 413
        
        if file_size == 0:
            return jsonify({'error': 'File is empty'}), 400
        
        # Generate unique filename
        filename = secure_filename(file.filename)
        unique_filename = f"{uuid.uuid4()}_{filename}"
        filepath = os.path.join(UPLOAD_FOLDER, unique_filename)
        
        try:
            file.save(filepath)
            
            start_time = time.time()
            logger.info(f"Starting conversion of {filename}")
            
            html_content = convert_docx_to_html(filepath)
            
            conversion_time = time.time() - start_time
            logger.info(f"Conversion completed for {filename} in {conversion_time:.2f} seconds")
            
            # Clean up uploaded file
            os.remove(filepath)
            
            return jsonify({
                'success': True,
                'html': html_content,
                'filename': filename,
                'message': 'Document converted successfully',
                'conversion_time': round(conversion_time, 2)
            })
            
        except Exception as e:
            if os.path.exists(filepath):
                os.remove(filepath)
            raise e
            
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e)
        }), 500

@app.route('/api/convert', methods=['POST'])
def api_convert_document():
    """API endpoint for converting Word documents to HTML - no authentication required"""
    try:
        # Check if file is uploaded via multipart/form-data
        if 'file' in request.files:
            file = request.files['file']
            
            if file.filename == '':
                return jsonify({'error': 'No file selected'}), 400
            
            if not allowed_file(file.filename):
                return jsonify({'error': 'Invalid file type. Only .docx and .doc files are allowed'}), 400
            
            # Check file size
            file.seek(0, 2)
            file_size = file.tell()
            file.seek(0)
            
            if file_size > MAX_CONTENT_LENGTH:
                return jsonify({'error': f'File too large. Maximum size is {MAX_CONTENT_LENGTH // (1024*1024)}MB'}), 413
            
            if file_size == 0:
                return jsonify({'error': 'File is empty'}), 400
            
            # Generate unique filename
            filename = secure_filename(file.filename)
            unique_filename = f"{uuid.uuid4()}_{filename}"
            filepath = os.path.join(UPLOAD_FOLDER, unique_filename)
            
            try:
                file.save(filepath)
                start_time = time.time()
                logger.info(f"API conversion starting for {filename}")
                
                html_content = convert_docx_to_html(filepath)
                
                conversion_time = time.time() - start_time
                logger.info(f"API conversion completed for {filename} in {conversion_time:.2f} seconds")
                
                # Clean up uploaded file
                os.remove(filepath)
                
                return jsonify({
                    'success': True,
                    'html': html_content,
                    'filename': filename,
                    'message': 'Document converted successfully',
                    'conversion_time': round(conversion_time, 2),
                    'file_size_bytes': file_size,
                    'file_size_mb': round(file_size / (1024*1024), 2)
                })
                
            except Exception as e:
                if os.path.exists(filepath):
                    os.remove(filepath)
                raise e
        
        # Check if file data is sent as base64 in JSON
        elif request.is_json and 'file_data' in request.json:
            try:
                file_data = request.json['file_data']
                filename = request.json.get('filename', 'document.docx')
                
                if not allowed_file(filename):
                    return jsonify({'error': 'Invalid file type. Only .docx and .doc files are allowed'}), 400
                
                # Decode base64 data
                try:
                    file_bytes = base64.b64decode(file_data)
                except Exception:
                    return jsonify({'error': 'Invalid base64 file data'}), 400
                
                file_size = len(file_bytes)
                
                if file_size > MAX_CONTENT_LENGTH:
                    return jsonify({'error': f'File too large. Maximum size is {MAX_CONTENT_LENGTH // (1024*1024)}MB'}), 413
                
                if file_size == 0:
                    return jsonify({'error': 'File is empty'}), 400
                
                # Generate unique filename
                unique_filename = f"{uuid.uuid4()}_{secure_filename(filename)}"
                filepath = os.path.join(UPLOAD_FOLDER, unique_filename)
                
                try:
                    with open(filepath, 'wb') as f:
                        f.write(file_bytes)
                    
                    start_time = time.time()
                    logger.info(f"API base64 conversion starting for {filename}")
                    
                    html_content = convert_docx_to_html(filepath)
                    
                    conversion_time = time.time() - start_time
                    logger.info(f"API base64 conversion completed for {filename} in {conversion_time:.2f} seconds")
                    
                    # Clean up uploaded file
                    os.remove(filepath)
                    
                    return jsonify({
                        'success': True,
                        'html': html_content,
                        'filename': filename,
                        'message': 'Document converted successfully',
                        'conversion_time': round(conversion_time, 2),
                        'file_size_bytes': file_size,
                        'file_size_mb': round(file_size / (1024*1024), 2)
                    })
                    
                except Exception as e:
                    if os.path.exists(filepath):
                        os.remove(filepath)
                    raise e
                    
            except Exception as e:
                return jsonify({
                    'success': False,
                    'error': f'Error processing base64 file data: {str(e)}'
                }), 500
        
        else:
            return jsonify({
                'success': False,
                'error': 'No file provided. Send file via multipart/form-data or base64 in JSON'
            }), 400
            
    except Exception as e:
        logger.error(f"API conversion failed: {str(e)}")
        return jsonify({
            'success': False,
            'error': str(e)
        }), 500

@app.route('/api/status', methods=['GET'])
def api_status():
    """API status endpoint - no authentication required"""
    return jsonify({
        'status': 'running',
        'service': 'DOCX to HTML Converter',
        'version': '1.0.0',
        'endpoints': {
            'convert': '/api/convert',
            'status': '/api/status',
            'cors-test': '/api/cors-test'
        },
        'supported_formats': list(ALLOWED_EXTENSIONS),
        'max_file_size_mb': MAX_CONTENT_LENGTH // (1024*1024),
        'cors_enabled': True,
        'timestamp': time.time()
    })

@app.route('/api/cors-test', methods=['GET', 'POST', 'OPTIONS'])
def cors_test():
    """Test endpoint to verify CORS is working"""
    if request.method == 'OPTIONS':
        return '', 200
    
    return jsonify({
        'success': True,
        'message': 'CORS is working properly!',
        'method': request.method,
        'origin': request.headers.get('Origin', 'No origin header'),
        'user_agent': request.headers.get('User-Agent', 'No user agent'),
        'timestamp': time.time()
    })

@app.errorhandler(413)
def too_large(e):
    """Handle file too large error"""
    return jsonify({'error': 'File too large. Maximum size is 16MB'}), 413

if __name__ == '__main__':
    app.config['MAX_CONTENT_LENGTH'] = MAX_CONTENT_LENGTH
    
    print("🚀 DOCX to HTML Converter Service Starting...")
    print("=" * 50)
    print("📝 Service Configuration:")
    print(f"   Upload folder: {UPLOAD_FOLDER}")
    print(f"   Max file size: {MAX_CONTENT_LENGTH // (1024*1024)}MB")
    print(f"   Allowed extensions: {', '.join(ALLOWED_EXTENSIONS)}")
    print("=" * 50)
    print("🌐 Available endpoints:")
    print("   GET  / - Home page with upload form")
    print("   POST /convert - Upload and convert Word document")
    print("   POST /api/convert - API endpoint for converting documents")
    print("   GET  /api/status - API status endpoint")
    print("=" * 50)
    print(f"🌐 Service will run on http://localhost:8000")
    print("=" * 50)
    
    try:
        app.run(host='0.0.0.0', port=8000, debug=True)
    except Exception as e:
        logger.error(f"Failed to start service: {str(e)}")
        print(f"❌ Failed to start service: {str(e)}")
