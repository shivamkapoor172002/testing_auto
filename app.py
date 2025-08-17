from flask import Flask, render_template, request, jsonify, send_file
from flask_cors import CORS
import pandas as pd
import os
import mimetypes
import pytesseract
from PIL import Image
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch, mm
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
import tempfile
from datetime import datetime
from pathlib import Path

app = Flask(__name__)
CORS(app)

# ========================
# DYNAMIC CONFIGURATION
# ========================
class Config:
    def __init__(self):
        # Get base directory (where app.py is located)
        self.BASE_DIR = Path(__file__).resolve().parent
        
        # Environment-based configuration
        self.ENV = os.getenv('FLASK_ENV', 'development')
        self.HOST = os.getenv('FLASK_HOST', '0.0.0.0')
        self.PORT = int(os.getenv('FLASK_PORT', 5000))
        self.DEBUG = self.ENV == 'development'
        
        # Excel file paths (multiple fallback options)
        self.EXCEL_PATHS = [
            os.getenv('EXCEL_PATH'),  # Environment variable first
            self.BASE_DIR / "data" / "insurance_data.xlsx",  # Relative to app
            self.BASE_DIR / "2230003124P110639009_MERGED.xlsx",  # Current directory
            self.BASE_DIR / "frontend" / "2230003124P110639009_MERGED.xlsx",  # Frontend folder
        ]
        
        # Document storage paths
        self.DOCUMENT_PATHS = [
            self.BASE_DIR / "documents",
            self.BASE_DIR / "frontend",
            self.BASE_DIR / "static" / "documents",
        ]
        
        # Find the actual Excel file
        self.EXCEL_PATH = self.find_excel_file()
        
        # Create necessary directories
        self.ensure_directories()
    
    def find_excel_file(self):
        """Find the Excel file from multiple possible locations"""
        for path in self.EXCEL_PATHS:
            if path and os.path.exists(path):
                print(f"✅ Found Excel file: {path}")
                return str(path)
        
        print("⚠️ No Excel file found in expected locations:")
        for path in self.EXCEL_PATHS:
            if path:
                print(f"   - {path}")
        return None
    
    def ensure_directories(self):
        """Create necessary directories if they don't exist"""
        directories = [
            self.BASE_DIR / "templates",
            self.BASE_DIR / "static",
            self.BASE_DIR / "data",
            self.BASE_DIR / "documents",
            self.BASE_DIR / "temp",
        ]
        
        for directory in directories:
            directory.mkdir(exist_ok=True)

# Initialize configuration
config = Config()

class InsuranceDataManager:
    def __init__(self, excel_path):
        self.excel_path = excel_path
        self.df = None
        self.base_dir = config.BASE_DIR
        self.load_data()

    def normalize_columns(self, df):
        """Normalize all column names to lowercase and underscores"""
        df.columns = (
            df.columns.str.strip()
                      .str.lower()
                      .str.replace(r"[ .()/]", "_", regex=True)
        )
        return df

    def load_data(self):
        """Load Excel/CSV with dtype fixes & normalize column names"""
        if not self.excel_path:
            print("❌ No Excel file path provided")
            self.df = pd.DataFrame()
            return
            
        try:
            dtype_dict = {
                'policy_policy_no': str,
                'document_policy_no': str,
                'document_claim_no': str,
                'policy_insured': str,
                'policy_vechile_no': str,
                'policy_eng_no': str,
                'policy_ch_no': str,
                'fuel': str
            }

            try:
                self.df = pd.read_excel(self.excel_path, dtype=dtype_dict)
                print("✅ Excel file loaded")
            except Exception as e:
                print(f"Excel read failed: {e}, trying CSV...")
                self.df = pd.read_csv(self.excel_path, dtype=dtype_dict)
                print("✅ CSV file loaded")

            self.df = self.normalize_columns(self.df)
            self.df = self.df.fillna("")

            print(f"📊 Loaded {len(self.df)} rows with {len(self.df.columns)} columns")
            print(f"Sample columns: {list(self.df.columns)[:10]}")

        except Exception as e:
            print(f"❌ Error loading file: {e}")
            self.df = pd.DataFrame()

    def search_by_policy_number(self, policy_number):
        """Search for policy details and related documents"""
        if self.df.empty:
            return None

        if "policy_policy_no" not in self.df.columns:
            print("❌ Column 'policy_policy_no' not found in data")
            return None

        print(f"🔍 Searching for policy: {policy_number}")
        policy_number = policy_number.strip()

        filtered = self.df[self.df["policy_policy_no"] == policy_number]

        if filtered.empty:
            filtered = self.df[self.df["policy_policy_no"].str.upper() == policy_number.upper()]

        if filtered.empty:
            filtered = self.df[self.df["policy_policy_no"].str.contains(policy_number, na=False, case=False)]

        if filtered.empty:
            print("❌ No policy found")
            return None

        policy_info = filtered.iloc[0].to_dict()

        # Add fuel field if missing
        if "fuel" not in policy_info or not policy_info["fuel"]:
            doc_path = str(policy_info.get("document_file_path", ""))
            if doc_path and os.path.exists(doc_path):
                policy_info["fuel"] = extract_fuel_from_image(doc_path)
            else:
                policy_info["fuel"] = "Not Available"

        documents = []
        for _, row in filtered.iterrows():
            if row.get("document_document_name", ""):
                # Normalize document paths
                file_path = str(row.get("document_file_path", ""))
                normalized_path = self.normalize_document_path(file_path)
                
                documents.append({
                    "document_name": str(row.get("document_document_name", "")),
                    "document_type": str(row.get("document_document_type", "")),
                    "file_size": str(row.get("document_size", "")),
                    "modified_date": str(row.get("document_modified_date", "")),
                    "file_path": normalized_path,
                    "mime_type": str(row.get("document_mime_type", "")),
                    "claim_no": str(row.get("document_claim_no", ""))
                })

        return {"policy_info": policy_info, "documents": documents}
    
    def normalize_document_path(self, original_path):
        """Normalize document paths for different environments"""
        if not original_path:
            return ""
        
        # Convert to Path object for better handling
        path = Path(original_path)
        
        # If absolute path exists, return it
        if path.is_absolute() and path.exists():
            return str(path)
        
        # Try to find the file in known document directories
        filename = path.name
        for doc_dir in config.DOCUMENT_PATHS:
            potential_path = doc_dir / filename
            if potential_path.exists():
                return str(potential_path)
        
        # Try relative to base directory
        relative_path = self.base_dir / original_path
        if relative_path.exists():
            return str(relative_path)
        
        # Return original path as fallback
        return original_path


# ========================
# ENHANCED PDF GENERATION
# ========================
def generate_claim_pdf(form_data):
    """Generate enhanced PDF from form data with proper formatting and WORKING checkboxes"""
    try:
        # Create temporary file in temp directory
        temp_dir = config.BASE_DIR / "temp"
        temp_dir.mkdir(exist_ok=True)
        
        temp_file = tempfile.NamedTemporaryFile(
            delete=False, 
            suffix='.pdf',
            dir=str(temp_dir)
        )
        temp_file.close()
        
        # Create PDF document
        doc = SimpleDocTemplate(
            temp_file.name,
            pagesize=A4,
            topMargin=15*mm,
            bottomMargin=15*mm,
            leftMargin=20*mm,
            rightMargin=20*mm
        )
        
        # Build content
        story = []
        styles = getSampleStyleSheet()
        
        # Custom styles with proper formatting
        title_style = ParagraphStyle(
            'CustomTitle',
            parent=styles['Heading1'],
            fontSize=14,
            alignment=TA_CENTER,
            spaceAfter=6,
            fontName='Helvetica-Bold'
        )
        
        subtitle_style = ParagraphStyle(
            'CustomSubtitle',
            parent=styles['Normal'],
            fontSize=9,
            alignment=TA_CENTER,
            spaceAfter=6,
            fontName='Helvetica'
        )
        
        normal_style = ParagraphStyle(
            'CustomNormal',
            parent=styles['Normal'],
            fontSize=8,
            spaceBefore=2,
            spaceAfter=2,
            fontName='Helvetica'
        )
        
        bold_style = ParagraphStyle(
            'CustomBold',
            parent=styles['Normal'],
            fontSize=8,
            spaceBefore=2,
            spaceAfter=2,
            fontName='Helvetica-Bold'
        )
        
        # Header
        story.append(Paragraph('UNITED INDIA INSURANCE COMPANY LTD.', title_style))
        story.append(Paragraph('DIVISIONAL OFFICE<br/>C.T.O. 3rd, 34, 35, 36/44B, GROUND FLOOR,<br/>VIPUL TRADE CENTRE, SECTOR-48,<br/>SOHNA ROAD, GURUGRAM-122001', subtitle_style))
        
        # Claim number
        claim_text = f'CLAIM NO.: {form_data.get("claim_no", "")}'
        story.append(Paragraph(claim_text, bold_style))
        story.append(Paragraph('CLAIM NOTE / CHECKLIST', title_style))
        story.append(Spacer(1, 8))
        
        # Form details in table format
        def clean_value(value):
            """Clean and format values for PDF"""
            if value is None or value == "":
                return ""
            return str(value).strip()
        
        form_details = [
            ['DATE AND TIME OF ACCIDENT:', clean_value(form_data.get('accident_date', '')), 'PINCODE:', clean_value(form_data.get('pincode', ''))],
            ['TYPE OF POLICY:', clean_value(form_data.get('policy_type', '')), 'MAKE & MODEL:', clean_value(form_data.get('make_model', ''))],
            ['POLICY NO:', clean_value(form_data.get('policy_no', '')), 'WEF:', clean_value(form_data.get('wef_own', ''))],
            ['PREVIOUS POLICY NO:', clean_value(form_data.get('prev_policy', '')), 'WEF:', clean_value(form_data.get('wef_liability', ''))],
            ['INSURED:', clean_value(form_data.get('insured', '')), '', ''],
            ['VEHICLE NO:', clean_value(form_data.get('vehicle_no', '')), '', ''],
            ['ENG NO:', clean_value(form_data.get('eng_no', '')), '', ''],
            ['HP DEP:', clean_value(form_data.get('hp_dep', '')), 'CH.NO:', clean_value(form_data.get('ch_no', ''))],
            ['FIR NO:', clean_value(form_data.get('fir_no', '')), 'DT:', clean_value(form_data.get('fir_dt', ''))],
            ['IDV:', clean_value(form_data.get('idv', '')), 'EXCESS:', clean_value(form_data.get('excess', ''))],
            ['PAYMENT TO:', clean_value(form_data.get('payment_to', '')), '', '']
        ]
        
        # Create table with proper styling
        form_table = Table(form_details, colWidths=[35*mm, 35*mm, 25*mm, 35*mm])
        form_table.setStyle(TableStyle([
            ('FONTSIZE', (0, 0), (-1, -1), 8),
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
            ('LEFTPADDING', (0, 0), (-1, -1), 2),
            ('RIGHTPADDING', (0, 0), (-1, -1), 2),
            ('TOPPADDING', (0, 0), (-1, -1), 1),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 1),
            ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
            ('FONTNAME', (2, 0), (2, -1), 'Helvetica-Bold'),
        ]))
        
        story.append(form_table)
        story.append(Spacer(1, 8))
        
        # Horizontal line
        line_table = Table([['_' * 100]], colWidths=[170*mm])
        line_table.setStyle(TableStyle([
            ('FONTSIZE', (0, 0), (-1, -1), 8),
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica')
        ]))
        story.append(line_table)
        story.append(Spacer(1, 6))
        
        # Create three-column layout for checklist and forms
        left_content = []
        middle_content = []
        right_content = []
        
        # Checkbox symbols for PDF
        def get_checkbox_symbol(item_key, checklist_data):
            """Get checkbox symbol for PDF"""
            status = checklist_data.get(item_key, 'checked')
            if status == 'cross':
                return '[✗]'
            else:
                return '[✓]'
        
        checklist_data = form_data.get('checklist_items', {})
        checklist_items = [
            ('claim-intimation', 'Claim Intimation'),
            ('claim-form', 'Claim Form (Signed)'),
            ('estimate-rs', 'Estimate R & S'),
            ('date', 'DATE:'),
            ('suppl-estimate', 'Suppl Estimate'),
            ('rc-copy', 'RC Copy (Verified by surveyor)'),
            ('dl-copy', 'DL Copy (Verified by surveyor)'),
            ('policy-copy', 'Policy Copy'),
            ('previous-ins-policy', 'Previous Ins. Policy'),
            ('64vb-compliance', '64VB Compliance'),
            ('ncb-confirmation', 'NCB Confirmation'),
            ('spot-report', 'Spot Report'),
            ('final-survey-report', 'Final Survey Report'),
            ('break-transfer-cng', 'Break/Transfer/CNG Endorsement'),
            ('pre-inspection', 'Pre Inspection Report'),
            ('previous-claim', 'Previous Claim'),
            ('final-bills', 'Final Bills/Invoice'),
            ('satisfaction-voucher', 'Satisfaction Voucher'),
            ('discharge-voucher', 'Discharge Voucher'),
            ('payment-receipt', 'Payment Receipt'),
            ('id-proof', 'ID PROOF OF INSURED'),
            ('bank-details', 'Payment to Insured/Dealer'),
            ('ac-no', 'A/c No.'),
            ('ifsc-no', 'IFSC No.')
        ]
        
        for item_key, item_text in checklist_items:
            symbol = get_checkbox_symbol(item_key, checklist_data)
            left_content.append([f'{symbol} {item_text}'])
        
        # Payment section
        payment_title = Paragraph('Payment To', ParagraphStyle('PaymentTitle', fontSize=9, fontName='Helvetica-Bold', alignment=TA_CENTER))
        
        middle_content = [
            [payment_title],
            [f'Tax Invoice No.: {clean_value(form_data.get("tax_invoice_no", "_______"))} Amount: {clean_value(form_data.get("invoice_amount", "_______"))}'],
            [f'Date: {clean_value(form_data.get("invoice_date", "_______"))}'],
            [f'Dealer GST No: {clean_value(form_data.get("dealer_gst", "_______"))}'],
            [f'Surveyor: {clean_value(form_data.get("surveyor_name", "_______"))} DOA: {clean_value(form_data.get("doa", "_______"))}'],
            [f'Loss Assessed: {clean_value(form_data.get("loss_assessed", "_______"))} RE-INSP: {clean_value(form_data.get("re_insp", "_______"))}']
        ]
        
        # Assessment section
        assessment_title = Paragraph('Assessment', ParagraphStyle('AssessmentTitle', fontSize=9, fontName='Helvetica-Bold', alignment=TA_CENTER))
        
        right_content = [
            [assessment_title],
            [f'PART+GST @28%: {clean_value(form_data.get("part_gst_28", "_______"))}'],
            [f'PART+GST @18%: {clean_value(form_data.get("part_gst_18", "_______"))}'],
            [f'LABOUR+GST @18%: {clean_value(form_data.get("labour_gst_18", "_______"))}'],
            [''],
            [f'TOTAL: {clean_value(form_data.get("assessment_total", "_______"))}'],
            [f'LESS EXCESS: {clean_value(form_data.get("less_excess", "_______"))}'],
            [f'LESS SALVAGE: {clean_value(form_data.get("less_salvage", "_______"))}'],
            [f'CLAIM PAYABLE: {clean_value(form_data.get("claim_payable", "_______"))}'],
            [''],
            ['Signature: _________________']
        ]
        
        # Create tables for each section
        checklist_table = Table(left_content, colWidths=[50*mm])
        checklist_table.setStyle(TableStyle([
            ('FONTSIZE', (0, 0), (-1, -1), 7),
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
            ('LEFTPADDING', (0, 0), (-1, -1), 1),
            ('RIGHTPADDING', (0, 0), (-1, -1), 1),
            ('TOPPADDING', (0, 0), (-1, -1), 0.5),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 0.5),
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ]))
        
        payment_table = Table(middle_content, colWidths=[60*mm])
        payment_table.setStyle(TableStyle([
            ('FONTSIZE', (0, 0), (-1, -1), 7),
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
            ('BOX', (0, 0), (-1, -1), 1, colors.black),
            ('LEFTPADDING', (0, 0), (-1, -1), 3),
            ('RIGHTPADDING', (0, 0), (-1, -1), 3),
            ('TOPPADDING', (0, 0), (-1, -1), 2),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
            ('FONTNAME', (0, 0), (0, 0), 'Helvetica-Bold'),
        ]))
        
        assessment_table = Table(right_content, colWidths=[60*mm])
        assessment_table.setStyle(TableStyle([
            ('FONTSIZE', (0, 0), (-1, -1), 7),
            ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
            ('BOX', (0, 0), (-1, -1), 1, colors.black),
            ('LEFTPADDING', (0, 0), (-1, -1), 3),
            ('RIGHTPADDING', (0, 0), (-1, -1), 3),
            ('TOPPADDING', (0, 0), (-1, -1), 2),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
            ('FONTNAME', (0, 0), (0, 0), 'Helvetica-Bold'),
            ('FONTNAME', (0, 8), (0, 8), 'Helvetica-Bold'),
        ]))
        
        # Combine all sections
        main_content = Table([[checklist_table, payment_table, assessment_table]], 
                            colWidths=[50*mm, 60*mm, 60*mm])
        main_content.setStyle(TableStyle([
            ('VALIGN', (0, 0), (-1, -1), 'TOP'),
        ]))
        
        story.append(main_content)
        
        # Build PDF
        doc.build(story)
        
        print(f"✅ PDF generated successfully: {temp_file.name}")
        return temp_file.name
        
    except Exception as e:
        print(f"❌ Error generating PDF: {e}")
        import traceback
        traceback.print_exc()
        return None


# ========================
# OCR HELPER
# ========================
def extract_fuel_from_image(image_path):
    """Extract fuel type from RC Book image using OCR"""
    try:
        text = pytesseract.image_to_string(Image.open(image_path))
        for line in text.splitlines():
            if "fuel" in line.lower():
                return line.split(":")[-1].strip()
        return "Not found"
    except Exception as e:
        print(f"⚠️ OCR failed: {e}")
        return "Error extracting fuel"


# ========================
# INITIALIZE
# ========================
data_manager = InsuranceDataManager(config.EXCEL_PATH)


# ========================
# ROUTES
# ========================
@app.route("/")
def index():
    """Serve the dynamic HTML template"""
    # Get current host and port for dynamic API URL
    host = request.host
    api_base_url = f"{request.scheme}://{host}/api"
    
    return render_template("index.html", api_base_url=api_base_url)


@app.route("/api/search", methods=["POST"])
def search_policy():
    data = request.json
    policy_number = data.get("policy_number", "").strip()

    if not policy_number:
        return jsonify({"error": "Policy number is required"}), 400

    result = data_manager.search_by_policy_number(policy_number)

    if result is None:
        available_policies = []
        if not data_manager.df.empty and "policy_policy_no" in data_manager.df.columns:
            available_policies = data_manager.df["policy_policy_no"].unique()[:10].tolist()

        return jsonify({
            "error": "Policy not found",
            "searched_for": policy_number,
            "debug_info": {
                "total_records": len(data_manager.df),
                "sample_policy_numbers": available_policies
            }
        }), 404

    return jsonify(result)


@app.route("/api/generate-pdf", methods=["POST"])
def generate_pdf():
    try:
        form_data = request.json
        
        if not form_data:
            return jsonify({"error": "No form data provided"}), 400
        
        print("📝 Received form data for PDF generation:")
        print(f"   - Basic fields: {len([k for k in form_data.keys() if not k.startswith('checklist')])}")
        
        checklist_items = form_data.get('checklist_items', {})
        print(f"   - Checklist items: {len(checklist_items)}")
        
        # Generate PDF
        pdf_path = generate_claim_pdf(form_data)
        
        if pdf_path and os.path.exists(pdf_path):
            filename = f"claim_form_{form_data.get('policy_no', 'unknown')}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
            print(f"✅ PDF generated successfully: {filename}")
            
            return send_file(
                pdf_path,
                as_attachment=True,
                download_name=filename,
                mimetype='application/pdf'
            )
        else:
            return jsonify({"error": "Failed to generate PDF"}), 500
            
    except Exception as e:
        print(f"❌ Error in generate_pdf: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({"error": f"Error generating PDF: {str(e)}"}), 500


@app.route("/api/debug")
def debug_data():
    if data_manager.df.empty:
        return jsonify({"error": "No data loaded"})

    debug_info = {
        "total_records": len(data_manager.df),
        "columns": list(data_manager.df.columns),
        "sample_data": data_manager.df.head(2).to_dict("records"),
        "unique_policy_numbers": (
            data_manager.df["policy_policy_no"].unique().tolist()
            if "policy_policy_no" in data_manager.df.columns else []
        ),
        "config_info": {
            "excel_path": config.EXCEL_PATH,
            "base_dir": str(config.BASE_DIR),
            "environment": config.ENV
        }
    }
    return jsonify(debug_info)


@app.route("/api/document/<path:filename>")
def serve_document(filename):
    try:
        # Decode path
        file_path = filename.replace("||", os.sep)
        
        # Convert to absolute path
        if not os.path.isabs(file_path):
            file_path = config.BASE_DIR / file_path
        else:
            file_path = Path(file_path)

        print(f"📂 Serving document: {file_path}")

        if not file_path.exists():
            # Try alternative paths
            filename_only = file_path.name
            for doc_dir in config.DOCUMENT_PATHS:
                alt_path = doc_dir / filename_only
                if alt_path.exists():
                    file_path = alt_path
                    break
            else:
                return jsonify({"error": "File not found", "path": str(file_path)}), 404

        mime_type = mimetypes.guess_type(str(file_path))[0]
        return send_file(str(file_path), mimetype=mime_type, as_attachment=False)

    except Exception as e:
        return jsonify({"error": f"Error serving file: {str(e)}"}), 500


@app.route("/api/save-form", methods=["POST"])
def save_form_data():
    """Save form data to a file or database"""
    try:
        form_data = request.json
        
        # Save to a JSON file for persistence
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        save_path = config.BASE_DIR / "data" / f"form_data_{timestamp}.json"
        
        import json
        with open(save_path, 'w') as f:
            json.dump(form_data, f, indent=2)
        
        print(f"📋 Form data saved to: {save_path}")
        
        return jsonify({
            "message": "Form data saved successfully", 
            "timestamp": datetime.now().isoformat(),
            "file": str(save_path)
        })
        
    except Exception as e:
        print(f"❌ Error saving form data: {e}")
        return jsonify({"error": f"Error saving form data: {str(e)}"}), 500


@app.route("/api/health")
def health_check():
    """Health check endpoint for deployment monitoring"""
    return jsonify({
        "status": "healthy",
        "timestamp": datetime.now().isoformat(),
        "environment": config.ENV,
        "data_loaded": not data_manager.df.empty,
        "records_count": len(data_manager.df) if not data_manager.df.empty else 0
    })


# ========================
# ERROR HANDLERS
# ========================
@app.errorhandler(404)
def not_found(error):
    return jsonify({"error": "Endpoint not found"}), 404

@app.errorhandler(500)
def internal_error(error):
    return jsonify({"error": "Internal server error"}), 500


# ========================
# MAIN
# ========================
if __name__ == "__main__":
    print("🚀 Starting Dynamic Flask Insurance App...")
    print(f"📁 Base directory: {config.BASE_DIR}")
    print(f"📊 Excel path: {config.EXCEL_PATH}")
    print(f"🌍 Environment: {config.ENV}")
    print(f"🖥️ Host: {config.HOST}:{config.PORT}")

    if data_manager.df.empty:
        print("⚠️ WARNING: Data not loaded! Check Excel file path.")
    else:
        print(f"✅ Data ready: {len(data_manager.df)} records")

    print("🎯 Features:")
    print("   - ✅ Dynamic path resolution")
    print("   - ✅ Environment-based configuration")
    print("   - ✅ Multiple Excel file locations")
    print("   - ✅ Document path normalization")
    print("   - ✅ Health check endpoint")
    print("   - ✅ Auto-directory creation")
    print("   - ✅ Cross-platform compatibility")

    app.run(debug=config.DEBUG, host=config.HOST, port=config.PORT)