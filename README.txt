==========================================================
  KASHISH ENTERPRISES PVT. LTD. – SAP Blueprint Web App
==========================================================

HOW TO RUN (Windows CMD / Mac Terminal)
-----------------------------------------

STEP 1 – Install Python (if not already installed)
    Download from: https://www.python.org/downloads/
    Make sure to check "Add Python to PATH" during install.

STEP 2 – Install Node.js (needed for DOCX report generation)
    Download from: https://nodejs.org/en/download  (LTS version)

STEP 3 – Open CMD (Command Prompt) and go to this folder
    cd path\to\kashish_project

    Example:
    cd C:\Users\YourName\Downloads\kashish_project

STEP 4 – Install Python dependencies
    pip install -r requirements.txt

STEP 5 – Install Node.js dependency (docx library)
    npm install

STEP 6 – Run the web application
    python app.py

STEP 7 – Open your browser and go to:
    http://127.0.0.1:5000

==========================================================
  FEATURES
==========================================================
  Home Page     –  Company overview, org structure cards
  FI Page       –  Financial Accounting module details
  MM Page       –  Materials Management module details
  SD Page       –  Sales & Distribution module details
  Steps Page    –  All 5 phases of customization steps
  Download      –  Click "Download Report" to get the
                   full .docx Blueprint Project Report

==========================================================
  FILES IN THIS PROJECT
==========================================================
  app.py              –  Flask web application (main)
  generate_report.js  –  Node.js script to create .docx
  requirements.txt    –  Python packages needed
  package.json        –  Node.js packages needed
  templates/          –  HTML page templates
    index.html        –  Home page
    module.html       –  FI / MM / SD detail page
    steps.html        –  Customization steps page
  static/
    style.css         –  Stylesheet for all pages
  reports/            –  Generated .docx files saved here

==========================================================
  Company: Kashish Enterprises Pvt. Ltd.
  Project: SAP ERP Blueprint – FI, MM & SD
==========================================================
