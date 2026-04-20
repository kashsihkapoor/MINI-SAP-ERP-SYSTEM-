from flask import Flask, render_template, send_file, redirect, url_for, request
import subprocess, os, json

app = Flask(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REPORTS_DIR = os.path.join(BASE_DIR, 'reports')
os.makedirs(REPORTS_DIR, exist_ok=True)

COMPANY = "Kashish Enterprises Pvt. Ltd."

# ── Static data (replaces a DB for this demo) ──────────────────────────────
ORG_DATA = {
    "company": COMPANY,
    "fi": {
        "title": "Financial Accounting (FI)",
        "modules": [
            {"code": "FI-GL", "name": "General Ledger Accounting",
             "desc": "Chart of accounts, fiscal year, posting periods, document types."},
            {"code": "FI-AP", "name": "Accounts Payable",
             "desc": "Vendor master, payment terms, automatic payment programme."},
            {"code": "FI-AR", "name": "Accounts Receivable",
             "desc": "Customer master, dunning, incoming payments."},
            {"code": "FI-AA", "name": "Asset Accounting",
             "desc": "Asset classes, depreciation areas, acquisition & retirement."},
            {"code": "FI-CO", "name": "Controlling (CO)",
             "desc": "Cost centre accounting, profit centre, internal orders."},
        ]
    },
    "mm": {
        "title": "Materials Management (MM)",
        "modules": [
            {"code": "MM-ORG", "name": "Organisation Structure",
             "desc": "Plant, storage location, purchase organisation, purchase group."},
            {"code": "MM-PR", "name": "Purchasing",
             "desc": "Purchase requisition, RFQ, purchase order, outline agreements."},
            {"code": "MM-IM", "name": "Inventory Management",
             "desc": "Goods receipt, goods issue, stock transfer, physical inventory."},
            {"code": "MM-IV", "name": "Invoice Verification",
             "desc": "Three-way match, MIRO, evaluated receipt settlement."},
            {"code": "MM-MRP", "name": "Material Requirements Planning",
             "desc": "MRP types, lot sizing, planned orders, scheduling."},
        ]
    },
    "sd": {
        "title": "Sales & Distribution (SD)",
        "modules": [
            {"code": "SD-ORG", "name": "Organisation Structure",
             "desc": "Sales organisation, distribution channel, division, sales area."},
            {"code": "SD-MD", "name": "Master Data",
             "desc": "Customer master, material master, customer-material info records."},
            {"code": "SD-OTC", "name": "Order-to-Cash",
             "desc": "Inquiry, quotation, sales order, delivery, billing document."},
            {"code": "SD-PR", "name": "Pricing",
             "desc": "Condition technique, pricing procedure, taxes & surcharges."},
            {"code": "SD-CR", "name": "Credit Management",
             "desc": "Credit control area, credit limit, automatic credit check."},
        ]
    }
}

STEPS = [
    ("1", "Enterprise Structure", [
        "Define Company & Company Code",
        "Assign Company Code to Company",
        "Define Plant, Storage Locations",
        "Define Sales Organisation, Distribution Channel, Division",
        "Assign Sales Organisation to Company Code",
    ]),
    ("2", "FI Customization", [
        "Create Chart of Accounts (INT)",
        "Define Fiscal Year Variant (K4 – Apr–Mar)",
        "Set Posting Period Variants",
        "Define Document Number Ranges",
        "Configure G/L Account Groups & Retained Earnings Account",
        "Set up Vendor & Customer Account Groups",
        "Configure Asset Classes & Depreciation Keys",
        "Activate Cost Centre & Profit Centre Accounting",
    ]),
    ("3", "MM Customization", [
        "Define Purchase Organisation & Purchase Groups",
        "Set Material Types & Number Ranges",
        "Configure Valuation Class & Account Determination (OBYC)",
        "Define Movement Types",
        "Set MRP Controller & Lot Size Procedures",
        "Configure Vendor Evaluation",
        "Set Invoice Verification Tolerances",
    ]),
    ("4", "SD Customization", [
        "Define Sales Area (Org + Channel + Division)",
        "Set Sales Document Types (OR, QT, IN)",
        "Configure Item Categories & Schedule Line Categories",
        "Define Pricing Procedure (RVAA01 variant)",
        "Configure Shipping Points & Routes",
        "Set Billing Document Types & Account Keys",
        "Configure Credit Control Area",
    ]),
    ("5", "Integration & Testing", [
        "FI-MM Integration: GR/IR account, stock account assignment",
        "FI-SD Integration: Revenue & receivables account determination",
        "Run Procurement Cycle (PR → PO → GR → IV → Payment)",
        "Run OTC Cycle (Inquiry → SO → Delivery → Billing → Receipt)",
        "Execute Month-End & Year-End Closing",
        "Validate Reports: Balance Sheet, P&L, Stock Ledger, Sales Summary",
    ]),
]

# ── Routes ──────────────────────────────────────────────────────────────────
@app.route('/')
def index():
    return render_template('index.html', company=COMPANY, org=ORG_DATA, steps=STEPS)

@app.route('/module/<area>')
def module_detail(area):
    data = ORG_DATA.get(area)
    if not data:
        return redirect(url_for('index'))
    return render_template('module.html', company=COMPANY, area=area.upper(), data=data)

@app.route('/steps')
def steps_page():
    return render_template('steps.html', company=COMPANY, steps=STEPS)

@app.route('/generate_report')
def generate_report():
    out_path = os.path.join(REPORTS_DIR, 'Kashish_Blueprint_Report.docx')
    script = os.path.join(BASE_DIR, 'generate_report.js')
    result = subprocess.run(['node', script, out_path], capture_output=True, text=True)
    if result.returncode != 0:
        return f"<h2>Error generating report:</h2><pre>{result.stderr}</pre>", 500
    return send_file(out_path, as_attachment=True,
                     download_name='Kashish_Blueprint_Report.docx')

if __name__ == '__main__':
    app.run(debug=True)
