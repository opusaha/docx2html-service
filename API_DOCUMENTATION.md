# DOCX to HTML Converter API Documentation

## Overview
This API allows you to convert Microsoft Word documents (.docx, .doc) to HTML format without requiring authentication tokens. The service is designed to be easily integrated into other applications.

## Base URL
```
http://localhost:8000
```

## Endpoints

### 1. API Status Check
**GET** `/api/status`

Check if the service is running and get service information.

**Response:**
```json
{
  "status": "running",
  "service": "DOCX to HTML Converter",
  "version": "1.0.0",
  "endpoints": {
    "convert": "/api/convert",
    "status": "/api/status"
  },
  "supported_formats": ["docx", "doc"],
  "max_file_size_mb": 16,
  "timestamp": 1703123456.789
}
```

### 2. Convert Document
**POST** `/api/convert`

Convert a Word document to HTML. Supports two methods of file upload:

#### Method 1: Multipart Form Data
Send the file as `multipart/form-data` with the file field named `file`.

**cURL Example:**
```bash
curl -X POST http://localhost:8000/api/convert \
  -F "file=@document.docx"
```

**JavaScript Example:**
```javascript
const formData = new FormData();
formData.append('file', fileInput.files[0]);

fetch('http://localhost:8000/api/convert', {
  method: 'POST',
  body: formData
})
.then(response => response.json())
.then(data => console.log(data));
```

#### Method 2: Base64 JSON
Send the file as base64-encoded data in a JSON payload.

**cURL Example:**
```bash
curl -X POST http://localhost:8000/api/convert \
  -H "Content-Type: application/json" \
  -d '{
    "file_data": "base64_encoded_file_content_here",
    "filename": "document.docx"
  }'
```

**JavaScript Example:**
```javascript
// Convert file to base64
const reader = new FileReader();
reader.onload = function() {
  const base64Data = reader.result.split(',')[1]; // Remove data:application/...;base64, prefix
  
  fetch('http://localhost:8000/api/convert', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      file_data: base64Data,
      filename: file.name
    })
  })
  .then(response => response.json())
  .then(data => console.log(data));
};
reader.readAsDataURL(file);
```

## Response Format

### Success Response
```json
{
  "success": true,
  "html": "<!DOCTYPE html><html>...",
  "filename": "document.docx",
  "message": "Document converted successfully",
  "conversion_time": 1.23,
  "file_size_bytes": 1024000,
  "file_size_mb": 1.0
}
```

### Error Response
```json
{
  "success": false,
  "error": "Error message here"
}
```

## Error Codes

- **400** - Bad Request (no file, invalid file type, empty file)
- **413** - File too large (max 16MB)
- **500** - Internal server error

## File Requirements

- **Supported formats**: `.docx`, `.doc`
- **Maximum file size**: 16MB
- **File must not be empty**

## Integration Examples

### Python
```python
import requests

# Method 1: File upload
with open('document.docx', 'rb') as f:
    files = {'file': f}
    response = requests.post('http://localhost:8000/api/convert', files=files)
    result = response.json()
    if result['success']:
        print(result['html'])
    else:
        print(f"Error: {result['error']}")

# Method 2: Base64
import base64
with open('document.docx', 'rb') as f:
    file_data = base64.b64encode(f.read()).decode('utf-8')
    data = {
        'file_data': file_data,
        'filename': 'document.docx'
    }
    response = requests.post('http://localhost:8000/api/convert', json=data)
    result = response.json()
    if result['success']:
        print(result['html'])
    else:
        print(f"Error: {result['error']}")
```

### Node.js
```javascript
const fs = require('fs');
const axios = require('axios');

// Method 1: File upload
const formData = new FormData();
formData.append('file', fs.createReadStream('document.docx'));

axios.post('http://localhost:8000/api/convert', formData, {
  headers: formData.getHeaders()
})
.then(response => {
  if (response.data.success) {
    console.log(response.data.html);
  } else {
    console.log('Error:', response.data.error);
  }
})
.catch(error => console.error('Error:', error));

// Method 2: Base64
const fileBuffer = fs.readFileSync('document.docx');
const base64Data = fileBuffer.toString('base64');

axios.post('http://localhost:8000/api/convert', {
  file_data: base64Data,
  filename: 'document.docx'
})
.then(response => {
  if (response.data.success) {
    console.log(response.data.html);
  } else {
    console.log('Error:', response.data.error);
  }
})
.catch(error => console.error('Error:', error));
```

### PHP
```php
<?php
// Method 1: File upload
$file = new CURLFile('document.docx');
$data = array('file' => $file);

$ch = curl_init();
curl_setopt($ch, CURLOPT_URL, 'http://localhost:8000/api/convert');
curl_setopt($ch, CURLOPT_POST, true);
curl_setopt($ch, CURLOPT_POSTFIELDS, $data);
curl_setopt($ch, CURLOPT_RETURNTRANSFER, true);

$response = curl_exec($ch);
curl_close($ch);

$result = json_decode($response, true);
if ($result['success']) {
    echo $result['html'];
} else {
    echo "Error: " . $result['error'];
}

// Method 2: Base64
$fileData = base64_encode(file_get_contents('document.docx'));
$data = array(
    'file_data' => $fileData,
    'filename' => 'document.docx'
);

$ch = curl_init();
curl_setopt($ch, CURLOPT_URL, 'http://localhost:8000/api/convert');
curl_setopt($ch, CURLOPT_POST, true);
curl_setopt($ch, CURLOPT_POSTFIELDS, json_encode($data));
curl_setopt($ch, CURLOPT_HTTPHEADER, array('Content-Type: application/json'));
curl_setopt($ch, CURLOPT_RETURNTRANSFER, true);

$response = curl_exec($ch);
curl_close($ch);

$result = json_decode($response, true);
if ($result['success']) {
    echo $result['html'];
} else {
    echo "Error: " . $result['error'];
}
?>
```

## Notes

- No authentication is required
- Files are automatically cleaned up after conversion
- The service supports CORS for cross-origin requests
- All responses are in JSON format
- The HTML output includes CSS styling for better formatting

