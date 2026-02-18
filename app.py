"""
Concrete PM - Submittal Log Generator
Upload a spec PDF → Extract submittal requirements → Export to Excel
"""

from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
import fitz  # PyMuPDF
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
import re
import os
import tempfile
from datetime import datetime
from typing import List, Dict
import json

app = FastAPI(title="Concrete PM - Submittal Log Generator")

# Submittal type patterns
SUBMITTAL_TYPES = {
    "product data": ["product data", "manufacturer's data", "catalog cuts", "technical data"],
    "shop drawing": ["shop drawing", "shop drawings", "fabrication drawing"],
    "mix design": ["mix design", "concrete mix", "mixture proportion"],
    "report": ["report", "test report", "inspection report", "field report"],
    "certificate": ["certificate", "certification", "certified"],
    "sample": ["sample", "color sample", "mockup"],
    "plan": ["plan", "quality control plan", "placement plan", "curing plan", "cold weather plan", "hot weather plan"],
    "worksheet": ["worksheet", "carbon budget", "epd", "environmental product declaration"],
    "schedule": ["schedule", "delivery schedule", "pour schedule"],
    "delivery ticket": ["delivery ticket", "batch ticket", "delivery slip"]
}

# Timing patterns
TIMING_PATTERNS = [
    (r"prior to (?:start of |beginning of )?construction", "Prior to construction"),
    (r"before (?:start of |beginning of )?(?:concrete )?(?:work|construction|placement)", "Before construction"),
    (r"with (?:the )?first (?:concrete )?(?:mix design|delivery|placement)", "With first mix design"),
    (r"at (?:time of )?bid", "At bid"),
    (r"before (?:first )?(?:concrete )?placement", "Before first placement"),
    (r"(\d+) days? (?:prior|before)", r"\1 days before"),
    (r"concurrent(?:ly)? with", "Concurrent with mix design"),
    (r"within (\d+) days?", r"Within \1 days"),
    (r"upon (?:request|completion)", "Upon request/completion"),
]

def extract_text_from_pdf(pdf_bytes: bytes) -> str:
    """Extract text from PDF bytes."""
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    text = ""
    for page in doc:
        text += page.get_text()
    doc.close()
    return text

def find_section_number(text: str) -> str:
    """Find the spec section number (e.g., 03 30 00)."""
    patterns = [
        r"SECTION\s+(\d{2}\s*\d{2}\s*\d{2})",
        r"(\d{2}\s*\d{2}\s*\d{2})\s*[-–]\s*CAST",
        r"(\d{6})",
    ]
    for pattern in patterns:
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            return match.group(1).replace(" ", " ")
    return "Unknown"

def classify_submittal_type(text: str) -> str:
    """Classify the type of submittal."""
    text_lower = text.lower()
    for stype, patterns in SUBMITTAL_TYPES.items():
        for pattern in patterns:
            if pattern in text_lower:
                return stype.title()
    return "Product Data"

def extract_timing(text: str) -> str:
    """Extract timing requirements from text."""
    text_lower = text.lower()
    for pattern, result in TIMING_PATTERNS:
        match = re.search(pattern, text_lower)
        if match:
            if r"\1" in result:
                return re.sub(pattern, result, text_lower[match.start():match.end()])
            return result
    return "Prior to construction"

def extract_submittals(text: str) -> List[Dict]:
    """Extract submittal requirements from spec text."""
    submittals = []
    section_num = find_section_number(text)
    
    # Common submittal keywords and patterns
    submittal_patterns = [
        # Direct submittal mentions
        r"(?:submit|provide|furnish)(?:tal)?[:\s]+([^.]+(?:product data|shop drawing|mix design|certificate|report|sample|plan|worksheet|schedule|ticket)[^.]*)",
        
        # Numbered paragraph items that mention submittals
        r"(\d+\.[\d.]*)\s+([^:]+):\s*([^.]+(?:submit|provide|furnish)[^.]*)",
        
        # Items under SUBMITTALS section
        r"([A-Z][^:]+(?:Data|Drawing|Design|Report|Certificate|Plan|Worksheet|Schedule|Ticket|Sample|EPD)[s]?)[:\s]*([^.]*)",
        
        # Action items
        r"(?:Contractor shall |shall )(?:submit|provide|furnish)\s+([^.]+)",
    ]
    
    # Split text into paragraphs
    paragraphs = re.split(r'\n\s*\n|\n(?=\d+\.)', text)
    
    # Track found items to avoid duplicates
    found_items = set()
    
    for para in paragraphs:
        para = para.strip()
        if len(para) < 20:
            continue
            
        # Look for submittal indicators
        if any(keyword in para.lower() for keyword in ['submit', 'provide', 'furnish', 'product data', 'shop drawing', 'mix design', 'certificate', 'report']):
            
            # Try to extract paragraph reference
            para_ref_match = re.match(r'^(\d+\.[\d.]*|\d+\.\d+\.[A-Z]\.?\d*|\d+\.\d+)', para)
            para_ref = para_ref_match.group(1) if para_ref_match else ""
            
            # Extract the main item
            # Clean up the paragraph
            clean_para = re.sub(r'\s+', ' ', para)
            
            # Look for specific submittal items
            item_patterns = [
                r"(Mix Design[s]?)",
                r"(Product Data)",
                r"(Shop Drawing[s]?)",
                r"(Test Report[s]?)",
                r"(Certificate[s]? of Compliance)",
                r"(Quality Control Plan)",
                r"(Cold Weather (?:Protection )?Plan)",
                r"(Hot Weather (?:Protection )?Plan)",
                r"(Curing Plan)",
                r"(Placement Plan)",
                r"(Environmental Product Declaration[s]?|EPD[s]?)",
                r"(Carbon Budget Worksheet[s]?)",
                r"(Delivery Ticket[s]?|Batch Ticket[s]?)",
                r"(Strength (?:Test )?(?:Report[s]?|Curve[s]?))",
                r"(Material Certificate[s]?)",
                r"(Manufacturer[''']s (?:Data|Certificate|Instructions))",
                r"(Concrete (?:Mix|Mixture) (?:Design[s]?|Proportion[s]?))",
                r"(Reinforcing (?:Steel )?(?:Shop Drawing[s]?|Schedule[s]?))",
                r"(Mockup[s]?|Mock-up[s]?)",
                r"(Sample[s]?)",
                r"(Execution Plan)",
                r"(Pre-?(?:placement|pour) (?:Meeting|Conference|Checklist))",
                r"(Field Quality Control)",
                r"(Inspection Report[s]?)",
            ]
            
            for pattern in item_patterns:
                matches = re.finditer(pattern, clean_para, re.IGNORECASE)
                for match in matches:
                    item_name = match.group(1).strip()
                    
                    # Normalize the item name
                    item_key = item_name.lower()
                    if item_key in found_items:
                        continue
                    found_items.add(item_key)
                    
                    # Get context around the match for timing
                    start = max(0, match.start() - 100)
                    end = min(len(clean_para), match.end() + 200)
                    context = clean_para[start:end]
                    
                    submittal = {
                        "item_name": item_name,
                        "spec_reference": f"Section {section_num}, Para {para_ref}" if para_ref else f"Section {section_num}",
                        "type": classify_submittal_type(item_name),
                        "timing": extract_timing(context),
                        "submitted_date": "",
                        "approval_status": "",
                        "notes": ""
                    }
                    submittals.append(submittal)
    
    # If no submittals found, try a more aggressive search
    if len(submittals) < 3:
        # Look for SUBMITTALS section
        submittals_section = re.search(r'SUBMITTALS(.+?)(?=PART\s*\d|QUALITY|PRODUCTS|EXECUTION|\Z)', text, re.IGNORECASE | re.DOTALL)
        if submittals_section:
            section_text = submittals_section.group(1)
            lines = section_text.split('\n')
            for line in lines:
                line = line.strip()
                if len(line) > 10 and any(kw in line.lower() for kw in ['data', 'drawing', 'design', 'report', 'certificate', 'plan', 'sample', 'schedule', 'ticket', 'epd', 'worksheet']):
                    # Clean up the line
                    item_name = re.sub(r'^[\d.]+\s*', '', line)
                    item_name = re.sub(r':.*$', '', item_name)
                    item_name = item_name.strip()
                    
                    if len(item_name) > 5 and item_name.lower() not in found_items:
                        found_items.add(item_name.lower())
                        submittals.append({
                            "item_name": item_name,
                            "spec_reference": f"Section {section_num}",
                            "type": classify_submittal_type(item_name),
                            "timing": "Prior to construction",
                            "submitted_date": "",
                            "approval_status": "",
                            "notes": ""
                        })
    
    return submittals

def create_excel(submittals: List[Dict], section_num: str) -> str:
    """Create Excel file from submittals."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Submittal Log"
    
    # Styles
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell_alignment = Alignment(vertical="top", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Headers
    headers = ["Item #", "Submittal Item", "Spec Reference", "Type", "Required Timing", "Submitted Date", "Approval Status", "Notes"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    
    # Data rows
    for row, submittal in enumerate(submittals, 2):
        ws.cell(row=row, column=1, value=row-1).border = thin_border
        ws.cell(row=row, column=2, value=submittal["item_name"]).border = thin_border
        ws.cell(row=row, column=3, value=submittal["spec_reference"]).border = thin_border
        ws.cell(row=row, column=4, value=submittal["type"]).border = thin_border
        ws.cell(row=row, column=5, value=submittal["timing"]).border = thin_border
        ws.cell(row=row, column=6, value=submittal["submitted_date"]).border = thin_border
        ws.cell(row=row, column=7, value=submittal["approval_status"]).border = thin_border
        ws.cell(row=row, column=8, value=submittal["notes"]).border = thin_border
        
        for col in range(1, 9):
            ws.cell(row=row, column=col).alignment = cell_alignment
    
    # Column widths
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 35
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 20
    ws.column_dimensions['F'].width = 15
    ws.column_dimensions['G'].width = 15
    ws.column_dimensions['H'].width = 30
    
    # Freeze header row
    ws.freeze_panes = 'A2'
    
    # Save to temp file
    temp_dir = tempfile.gettempdir()
    filename = f"Submittal_Log_{section_num.replace(' ', '')}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    filepath = os.path.join(temp_dir, filename)
    wb.save(filepath)
    
    return filepath

# HTML Frontend
HTML_PAGE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Concrete PM - Submittal Log Generator</title>
    <style>
        * {
            box-sizing: border-box;
            margin: 0;
            padding: 0;
        }
        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Oxygen, Ubuntu, sans-serif;
            background: #f5f5f5;
            min-height: 100vh;
            padding: 20px;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
        }
        header {
            background: linear-gradient(135deg, #1e3a5f 0%, #2d5a87 100%);
            color: white;
            padding: 30px;
            border-radius: 10px;
            margin-bottom: 30px;
            box-shadow: 0 4px 6px rgba(0,0,0,0.1);
        }
        h1 {
            font-size: 2rem;
            margin-bottom: 10px;
        }
        .subtitle {
            opacity: 0.9;
            font-size: 1.1rem;
        }
        .upload-section {
            background: white;
            padding: 40px;
            border-radius: 10px;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
            margin-bottom: 30px;
        }
        .drop-zone {
            border: 3px dashed #ccc;
            border-radius: 10px;
            padding: 60px;
            text-align: center;
            cursor: pointer;
            transition: all 0.3s ease;
        }
        .drop-zone:hover, .drop-zone.dragover {
            border-color: #2d5a87;
            background: #f0f7ff;
        }
        .drop-zone h3 {
            color: #333;
            margin-bottom: 10px;
        }
        .drop-zone p {
            color: #666;
        }
        #fileInput {
            display: none;
        }
        .btn {
            background: #2d5a87;
            color: white;
            border: none;
            padding: 12px 30px;
            font-size: 1rem;
            border-radius: 5px;
            cursor: pointer;
            margin-top: 20px;
            transition: background 0.3s;
        }
        .btn:hover {
            background: #1e3a5f;
        }
        .btn:disabled {
            background: #ccc;
            cursor: not-allowed;
        }
        .results {
            background: white;
            padding: 30px;
            border-radius: 10px;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
            display: none;
        }
        .results.show {
            display: block;
        }
        .results h2 {
            margin-bottom: 20px;
            color: #1e3a5f;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            margin-bottom: 20px;
        }
        th, td {
            padding: 12px;
            text-align: left;
            border-bottom: 1px solid #eee;
        }
        th {
            background: #f8f9fa;
            font-weight: 600;
            color: #333;
        }
        tr:hover {
            background: #f8f9fa;
        }
        .status-badge {
            display: inline-block;
            padding: 4px 12px;
            border-radius: 20px;
            font-size: 0.85rem;
            background: #e3f2fd;
            color: #1976d2;
        }
        .loading {
            text-align: center;
            padding: 40px;
            display: none;
        }
        .loading.show {
            display: block;
        }
        .spinner {
            border: 4px solid #f3f3f3;
            border-top: 4px solid #2d5a87;
            border-radius: 50%;
            width: 40px;
            height: 40px;
            animation: spin 1s linear infinite;
            margin: 0 auto 20px;
        }
        @keyframes spin {
            0% { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }
        .export-btn {
            background: #28a745;
        }
        .export-btn:hover {
            background: #218838;
        }
        .file-name {
            margin-top: 15px;
            color: #28a745;
            font-weight: 500;
        }
    </style>
</head>
<body>
    <div class="container">
        <header>
            <h1>⚡ Concrete PM</h1>
            <p class="subtitle">Submittal Log Generator — Upload a spec, get a submittal log</p>
        </header>
        
        <div class="upload-section">
            <div class="drop-zone" id="dropZone">
                <h3>📄 Drop your spec PDF here</h3>
                <p>or click to browse</p>
                <input type="file" id="fileInput" accept=".pdf">
                <div class="file-name" id="fileName"></div>
            </div>
            <center>
                <button class="btn" id="processBtn" disabled>Process Spec</button>
            </center>
        </div>
        
        <div class="loading" id="loading">
            <div class="spinner"></div>
            <p>Analyzing spec and extracting submittal requirements...</p>
        </div>
        
        <div class="results" id="results">
            <h2>📋 Extracted Submittal Requirements</h2>
            <p id="summaryText"></p>
            <table id="submittalTable">
                <thead>
                    <tr>
                        <th>#</th>
                        <th>Submittal Item</th>
                        <th>Spec Reference</th>
                        <th>Type</th>
                        <th>Required Timing</th>
                    </tr>
                </thead>
                <tbody id="tableBody">
                </tbody>
            </table>
            <button class="btn export-btn" id="exportBtn">📥 Export to Excel</button>
        </div>
    </div>
    
    <script>
        const dropZone = document.getElementById('dropZone');
        const fileInput = document.getElementById('fileInput');
        const processBtn = document.getElementById('processBtn');
        const loading = document.getElementById('loading');
        const results = document.getElementById('results');
        const tableBody = document.getElementById('tableBody');
        const fileName = document.getElementById('fileName');
        const exportBtn = document.getElementById('exportBtn');
        const summaryText = document.getElementById('summaryText');
        
        let currentFile = null;
        let downloadUrl = null;
        
        dropZone.addEventListener('click', () => fileInput.click());
        
        dropZone.addEventListener('dragover', (e) => {
            e.preventDefault();
            dropZone.classList.add('dragover');
        });
        
        dropZone.addEventListener('dragleave', () => {
            dropZone.classList.remove('dragover');
        });
        
        dropZone.addEventListener('drop', (e) => {
            e.preventDefault();
            dropZone.classList.remove('dragover');
            const files = e.dataTransfer.files;
            if (files.length && files[0].type === 'application/pdf') {
                handleFile(files[0]);
            }
        });
        
        fileInput.addEventListener('change', (e) => {
            if (e.target.files.length) {
                handleFile(e.target.files[0]);
            }
        });
        
        function handleFile(file) {
            currentFile = file;
            fileName.textContent = '✓ ' + file.name;
            processBtn.disabled = false;
        }
        
        processBtn.addEventListener('click', async () => {
            if (!currentFile) return;
            
            loading.classList.add('show');
            results.classList.remove('show');
            processBtn.disabled = true;
            
            const formData = new FormData();
            formData.append('file', currentFile);
            
            try {
                const response = await fetch('/api/process', {
                    method: 'POST',
                    body: formData
                });
                
                const data = await response.json();
                
                if (data.error) {
                    alert('Error: ' + data.error);
                    return;
                }
                
                // Populate table
                tableBody.innerHTML = '';
                data.submittals.forEach((item, index) => {
                    const row = document.createElement('tr');
                    row.innerHTML = `
                        <td>${index + 1}</td>
                        <td>${item.item_name}</td>
                        <td>${item.spec_reference}</td>
                        <td><span class="status-badge">${item.type}</span></td>
                        <td>${item.timing}</td>
                    `;
                    tableBody.appendChild(row);
                });
                
                summaryText.textContent = `Found ${data.submittals.length} submittal requirements in ${data.section}`;
                downloadUrl = data.download_url;
                
                results.classList.add('show');
                
            } catch (error) {
                alert('Error processing file: ' + error.message);
            } finally {
                loading.classList.remove('show');
                processBtn.disabled = false;
            }
        });
        
        exportBtn.addEventListener('click', () => {
            if (downloadUrl) {
                window.location.href = downloadUrl;
            }
        });
    </script>
</body>
</html>
"""

@app.get("/", response_class=HTMLResponse)
async def home():
    return HTML_PAGE

@app.post("/api/process")
async def process_spec(file: UploadFile = File(...)):
    """Process uploaded spec PDF and extract submittals."""
    if not file.filename.endswith('.pdf'):
        raise HTTPException(status_code=400, detail="Please upload a PDF file")
    
    # Read PDF
    pdf_bytes = await file.read()
    
    # Extract text
    text = extract_text_from_pdf(pdf_bytes)
    
    if len(text) < 100:
        raise HTTPException(status_code=400, detail="Could not extract text from PDF")
    
    # Find section number
    section_num = find_section_number(text)
    
    # Extract submittals
    submittals = extract_submittals(text)
    
    if not submittals:
        return {
            "error": None,
            "section": section_num,
            "submittals": [],
            "download_url": None,
            "message": "No submittal requirements found. The spec may use non-standard formatting."
        }
    
    # Create Excel file
    excel_path = create_excel(submittals, section_num)
    excel_filename = os.path.basename(excel_path)
    
    # Store for download
    app.state.last_excel = excel_path
    
    return {
        "error": None,
        "section": section_num,
        "submittals": submittals,
        "download_url": f"/api/download/{excel_filename}"
    }

@app.get("/api/download/{filename}")
async def download_excel(filename: str):
    """Download the generated Excel file."""
    if hasattr(app.state, 'last_excel') and os.path.exists(app.state.last_excel):
        return FileResponse(
            app.state.last_excel,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=filename
        )
    raise HTTPException(status_code=404, detail="File not found")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
