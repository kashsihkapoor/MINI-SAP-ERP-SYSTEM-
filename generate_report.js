// generate_report.js  –  Run: node generate_report.js <output_path>
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  VerticalAlign, LevelFormat, PageNumber, PageBreak, Header, Footer
} = require('docx');
const fs = require('fs');

const outPath = process.argv[2] || 'Kashish_Blueprint_Report.docx';

// ── Helpers ──────────────────────────────────────────────────────────────
const BLUE  = "1E5799";
const LBLUE = "D0E4F7";
const GOLD  = "F59E0B";
const WHITE = "FFFFFF";
const TEXT  = "1A2332";

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
const noBorder = { style: BorderStyle.NIL, size: 0, color: "FFFFFF" };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

function h(text, level, opts = {}) {
  return new Paragraph({
    heading: level,
    spacing: { before: 240, after: 120 },
    ...opts,
    children: [new TextRun({ text, bold: true, color: TEXT })]
  });
}

function p(text, opts = {}) {
  return new Paragraph({
    spacing: { after: 100 },
    children: [new TextRun({ text, size: 22, color: TEXT })],
    ...opts
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { after: 60 },
    children: [new TextRun({ text, size: 22, color: TEXT })]
  });
}

function numbered(text) {
  return new Paragraph({
    numbering: { reference: "numbers", level: 0 },
    spacing: { after: 80 },
    children: [new TextRun({ text, size: 22, color: TEXT })]
  });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

function sectionTitle(text) {
  return new Paragraph({
    spacing: { before: 320, after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: BLUE, space: 4 } },
    children: [new TextRun({ text, bold: true, size: 30, color: BLUE })]
  });
}

function makeCell(text, isHeader = false, width = 3120, shade = null) {
  return new TableCell({
    borders,
    width: { size: width, type: WidthType.DXA },
    shading: shade ? { fill: shade, type: ShadingType.CLEAR } : undefined,
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      children: [new TextRun({ text, bold: isHeader, size: isHeader ? 20 : 20, color: isHeader ? WHITE : TEXT })]
    })]
  });
}

function makeRow(cells, isHeader = false) {
  return new TableRow({
    tableHeader: isHeader,
    children: cells
  });
}

// ── Company Profile Table ─────────────────────────────────────────────────
function companyTable() {
  const rows = [
    ["Company Name", "Kashish Enterprises Pvt. Ltd."],
    ["Industry", "Manufacturing & Trading"],
    ["Headquarters", "New Delhi, India"],
    ["ERP Platform", "SAP S/4 HANA (Simulated Environment)"],
    ["Company Code", "KEPL"],
    ["Fiscal Year", "April – March (K4 Variant)"],
    ["Currency", "INR (Indian Rupee)"],
    ["Chart of Accounts", "INT – International Chart of Accounts"],
    ["Language", "EN (English)"],
    ["Country", "India (IN)"],
  ];
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [3000, 6360],
    rows: [
      makeRow([
        makeCell("Field", true, 3000, BLUE),
        makeCell("Value", true, 6360, BLUE)
      ], true),
      ...rows.map(([f, v], i) =>
        makeRow([
          makeCell(f, false, 3000, i % 2 === 0 ? "EEF4FB" : WHITE),
          makeCell(v, false, 6360, i % 2 === 0 ? "EEF4FB" : WHITE)
        ])
      )
    ]
  });
}

// ── Module Table ─────────────────────────────────────────────────────────
function moduleTable(modules) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [1600, 2800, 4960],
    rows: [
      makeRow([
        makeCell("Code", true, 1600, BLUE),
        makeCell("Module Name", true, 2800, BLUE),
        makeCell("Description", true, 4960, BLUE)
      ], true),
      ...modules.map((m, i) =>
        makeRow([
          makeCell(m.code, false, 1600, i % 2 === 0 ? LBLUE : WHITE),
          makeCell(m.name, false, 2800, i % 2 === 0 ? LBLUE : WHITE),
          makeCell(m.desc, false, 4960, i % 2 === 0 ? LBLUE : WHITE)
        ])
      )
    ]
  });
}

// ── Steps Table ──────────────────────────────────────────────────────────
function stepsTable(phase, title, tasks) {
  const rows = tasks.map((t, i) =>
    makeRow([
      makeCell(String(i + 1), false, 600, i % 2 === 0 ? "FFF7E0" : WHITE),
      makeCell(t, false, 8760, i % 2 === 0 ? "FFF7E0" : WHITE)
    ])
  );
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [600, 8760],
    rows: [
      makeRow([
        makeCell(`Phase ${phase}: ${title}`, true, 9360, BLUE)
      ], true),
      ...rows
    ]
  });
}

// ── DOCUMENT ─────────────────────────────────────────────────────────────
const FI_MODULES = [
  { code: "FI-GL", name: "General Ledger Accounting", desc: "Chart of accounts, fiscal year variant, posting period, document types, number ranges." },
  { code: "FI-AP", name: "Accounts Payable", desc: "Vendor master data, payment terms, automatic payment programme (F110), down payments." },
  { code: "FI-AR", name: "Accounts Receivable", desc: "Customer master data, dunning procedure, incoming payments, credit management." },
  { code: "FI-AA", name: "Asset Accounting", desc: "Asset classes, depreciation areas (straight-line & WDV), acquisition, retirement & transfer." },
  { code: "FI-CO", name: "Controlling (CO)", desc: "Cost centre accounting, profit centre, internal orders, CO-PA for profitability analysis." },
];

const MM_MODULES = [
  { code: "MM-ORG", name: "Organisation Structure", desc: "Plant KEPL01 (Delhi), storage locations, purchase organisation KEPO, purchase groups." },
  { code: "MM-PR",  name: "Purchasing", desc: "Purchase requisition (ME51N), RFQ (ME41), purchase order (ME21N), outline agreements." },
  { code: "MM-IM",  name: "Inventory Management", desc: "GR (MIGO), GI, STO, physical inventory (MI01–MI07), batch management." },
  { code: "MM-IV",  name: "Invoice Verification", desc: "Three-way match, MIRO, GR-based IV, ERS (evaluated receipt settlement), tolerances." },
  { code: "MM-MRP", name: "Material Requirements Planning", desc: "MRP types (PD/VB), lot sizing (EX/FX), planned orders, scheduling agreements." },
];

const SD_MODULES = [
  { code: "SD-ORG", name: "Organisation Structure", desc: "Sales org KESO, distribution channel 10 (Wholesale) & 20 (Retail), division 01 (Products)." },
  { code: "SD-MD",  name: "Master Data", desc: "Customer master (XD01), material master, pricing conditions, customer-material info records." },
  { code: "SD-OTC", name: "Order-to-Cash (OTC)", desc: "Inquiry (IN) → Quotation (QT) → Sales Order (OR) → Delivery (LF) → Billing (F2)." },
  { code: "SD-PR",  name: "Pricing", desc: "Condition technique, pricing procedure RVAA01, condition types (PR00, K007, MWST)." },
  { code: "SD-CR",  name: "Credit Management", desc: "Credit control area KECC, credit limit, automatic credit check (simple & extended)." },
];

const STEPS_DATA = [
  ["1", "Enterprise Structure", [
    "Define Company (KEPL) and Company Code (KEPL) in SAP IMG",
    "Assign Company Code to Company in Financial Accounting settings",
    "Define Plant KEPL01 (New Delhi – Manufacturing) and KEPL02 (Mumbai – Distribution)",
    "Define Storage Locations: RM01 (Raw Material), FG01 (Finished Goods), SP01 (Spare Parts)",
    "Define Purchase Organisation KEPO and assign to Company Code KEPL",
    "Define Sales Organisation KESO, Distribution Channels (10, 20) and Division (01)",
    "Assign Sales Organisation KESO to Company Code KEPL and Plant KEPL01",
    "Create Sales Areas: KESO-10-01 (Wholesale Products) and KESO-20-01 (Retail Products)",
  ]],
  ["2", "FI Customization", [
    "Create Chart of Accounts INT and assign to Company Code KEPL",
    "Define Fiscal Year Variant K4 (April–March, 12 periods) and assign to Company Code",
    "Set Posting Period Variant KEPL and define open/close posting periods",
    "Define Document Number Ranges for SA (G/L posting), KR (Vendor Invoice), DR (Customer Invoice)",
    "Configure G/L Account Groups: Assets (1000-1999), Liabilities (2000-2999), Revenue (4000-4999)",
    "Define Retained Earnings Account and Financial Statement Version for KEPL",
    "Create Vendor Account Groups: VENL (Local) and VENF (Foreign) with field status",
    "Create Customer Account Groups: CUSL (Local) and CUSF (Foreign)",
    "Configure Automatic Account Determination (OBYC) for GBB, BSX, WRX transaction keys",
    "Define Asset Classes (1000-Building, 2000-Plant & Machinery, 3000-IT Equipment)",
    "Set up Depreciation Areas: 01 (Book – SLM), 15 (Tax – WDV, Companies Act 2013)",
    "Activate Cost Centre Accounting and create Cost Centre hierarchy for KEPL",
    "Define Profit Centres and assign to Company Code for segment reporting",
  ]],
  ["3", "MM Customization", [
    "Define Purchase Organisation KEPO and Purchase Groups (PG01–Raw, PG02–Spares, PG03–Capital)",
    "Set Material Types: ROH (Raw), HALB (Semi-finished), FERT (Finished), VERP (Packing)",
    "Define Number Ranges for Material Types and Purchasing documents",
    "Configure Valuation Class and Account Category Reference for Material Types",
    "Set up Account Determination (OBYC): BSX (Stock), GBB-VBR (Consumption), WRX (GR/IR)",
    "Define Movement Types: 101 (GR PO), 201 (GI Cost Centre), 301 (STO), 601 (GI Delivery)",
    "Configure MRP Controller KEPL01-K01 and define MRP Parameters",
    "Set Lot Sizing Procedures: EX (Lot for Lot), FX (Fixed Lot), MB (Min/Max)",
    "Configure Vendor Evaluation Criteria: Price, Quality, Delivery, Service",
    "Define Invoice Verification Tolerances: PP (Price Variance 3%), BD (Blank Document)",
    "Set up Three-Way Match: PO quantity, GR quantity, Invoice quantity reconciliation",
  ]],
  ["4", "SD Customization", [
    "Define Sales Area KESO-10-01 and KESO-20-01 for Wholesale and Retail",
    "Configure Sales Document Types: IN (Inquiry), QT (Quotation), OR (Standard Order), RE (Returns)",
    "Define Item Categories: TAN (Standard), TAB (Individual PO), TANN (Free of Charge)",
    "Set Schedule Line Categories: CP (MRP), CN (No MRP) and assign to Item Categories",
    "Define Pricing Procedure KEPRIC (based on RVAA01) with condition types PR00, K007, MWST",
    "Configure Condition Types: PR00 (Base Price), K007 (Customer Discount), FREIGHT (Freight)",
    "Set Shipping Point KESH and assign to Plant KEPL01; define Routes for major cities",
    "Configure Delivery Document Types: LF (Outbound Delivery), LR (Returns Delivery)",
    "Define Billing Document Types: F2 (Invoice), G2 (Credit Memo), L2 (Debit Memo), RE (Returns)",
    "Configure Revenue Account Determination (VKOA): Assign G/L 400000 to Revenue key ERL",
    "Set Credit Control Area KECC with currency INR and assign to Company Code KEPL",
    "Configure Automatic Credit Check: Simple Credit Check at Order, Delivery and PGI level",
  ]],
  ["5", "Integration & Testing", [
    "FI-MM: Validate GR posting creates stock account (BSX) and GR/IR clearing (WRX) entries",
    "FI-MM: Validate MIRO creates vendor liability and clears GR/IR account",
    "FI-SD: Validate PGI creates COGS entry (GBB-VAX) and reduces inventory",
    "FI-SD: Validate Billing creates customer receivable (DR) and revenue (CR 400000)",
    "End-to-End Procurement: PR (ME51N) → PO (ME21N) → GR (MIGO) → IV (MIRO) → Payment (F110)",
    "End-to-End OTC: Inquiry → Quotation → Sales Order → Delivery (VL01N) → Billing (VF01) → Receipt",
    "Execute Month-End Closing: depreciation run (AFAB), GR/IR clearing, cost allocation cycles",
    "Execute Year-End Closing: carry forward balances (F.16), close fiscal year (OBH2)",
    "Validate Key Reports: Balance Sheet (F.01), P&L (F.02), Stock Ledger (MB52), Sales Summary (VA05)",
    "Obtain sign-off from FI, MM and SD business process owners before go-live",
  ]],
];

const doc = new Document({
  numbering: {
    config: [
      { reference: "bullets",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "numbers",
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    ]
  },
  styles: {
    default: {
      document: { run: { font: "Arial", size: 22, color: TEXT } }
    },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: BLUE },
        paragraph: { spacing: { before: 360, after: 200 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: BLUE },
        paragraph: { spacing: { before: 280, after: 160 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: TEXT },
        paragraph: { spacing: { before: 200, after: 120 }, outlineLevel: 2 } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1080, bottom: 1440, left: 1080 }
      }
    },
    headers: {
      default: new Header({
        children: [
          new Paragraph({
            border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: BLUE, space: 4 } },
            children: [
              new TextRun({ text: "Kashish Enterprises Pvt. Ltd.", bold: true, size: 20, color: BLUE }),
              new TextRun({ text: "   |   SAP ERP Blueprint Project Report", size: 18, color: "5A7194" }),
            ]
          })
        ]
      })
    },
    footers: {
      default: new Footer({
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            border: { top: { style: BorderStyle.SINGLE, size: 4, color: BLUE, space: 4 } },
            children: [
              new TextRun({ text: "Page ", size: 18, color: "5A7194" }),
              new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "5A7194" }),
              new TextRun({ text: " of ", size: 18, color: "5A7194" }),
              new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 18, color: "5A7194" }),
              new TextRun({ text: "   |   Confidential & Internal Use Only", size: 18, color: "5A7194" }),
            ]
          })
        ]
      })
    },
    children: [
      // ── COVER PAGE ──────────────────────────────────────────────────────
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 1440, after: 240 },
        children: [new TextRun({ text: "KASHISH ENTERPRISES PVT. LTD.", bold: true, size: 52, color: BLUE, font: "Arial" })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 120 },
        children: [new TextRun({ text: "SAP ERP Implementation", size: 36, color: "5A7194", font: "Arial" })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 480 },
        children: [new TextRun({ text: "Blueprint & Customization Project Report", bold: true, size: 40, color: GOLD, font: "Arial" })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 120 },
        children: [new TextRun({ text: "Functional Areas: FI | MM | SD", size: 26, color: TEXT })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [new TextRun({ text: "Prepared by: SAP Implementation Team", size: 22, color: "5A7194" })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [new TextRun({ text: "Date: April 2025", size: 22, color: "5A7194" })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 80 },
        children: [new TextRun({ text: "Version: 1.0  |  Classification: Internal / Confidential", size: 22, color: "5A7194" })]
      }),
      pageBreak(),

      // ── 1. EXECUTIVE SUMMARY ────────────────────────────────────────────
      h("1. Executive Summary", HeadingLevel.HEADING_1),
      p("This document presents the SAP ERP Blueprint and Customization Project Report for Kashish Enterprises Pvt. Ltd. (KEPL), a fictitious manufacturing and trading conglomerate headquartered in New Delhi, India. The report defines the complete enterprise structure, sub-organisational units, and configuration steps required to implement the Financial Accounting (FI), Materials Management (MM), and Sales & Distribution (SD) functional areas in SAP S/4 HANA."),
      p("The blueprint serves as the foundational reference document for all SAP consultants, business process owners, and project stakeholders involved in the implementation project."),

      // ── 2. COMPANY PROFILE ──────────────────────────────────────────────
      pageBreak(),
      h("2. Company Profile", HeadingLevel.HEADING_1),
      p("Kashish Enterprises Pvt. Ltd. (KEPL) is a diversified manufacturing and trading company operating across India. The company produces industrial equipment, consumer goods, and provides trading services through a network of wholesale and retail distribution channels."),
      new Paragraph({ spacing: { after: 200 } }),
      companyTable(),
      new Paragraph({ spacing: { after: 200 } }),

      h("2.1 Organisational Hierarchy", HeadingLevel.HEADING_2),
      p("The SAP enterprise structure for KEPL is designed as follows:"),
      bullet("Client 100: KEPL Production Instance"),
      bullet("Company: KEPL (Kashish Enterprises Pvt. Ltd.)"),
      bullet("Company Code: KEPL (Assigned to Company KEPL)"),
      bullet("Plants: KEPL01 (New Delhi – Manufacturing), KEPL02 (Mumbai – Distribution)"),
      bullet("Storage Locations: RM01 (Raw Material), FG01 (Finished Goods), SP01 (Spare Parts)"),
      bullet("Purchase Organisation: KEPO (Central Purchasing)"),
      bullet("Sales Organisation: KESO with Distribution Channels 10 & 20 and Division 01"),

      // ── 3. FI ────────────────────────────────────────────────────────────
      pageBreak(),
      h("3. Financial Accounting (FI) – Functional Area", HeadingLevel.HEADING_1),
      p("The Financial Accounting module in SAP provides real-time financial data for external reporting (balance sheet, profit & loss, tax returns). For Kashish Enterprises, FI is configured to comply with Indian accounting standards (Ind AS) and the Companies Act, 2013."),
      new Paragraph({ spacing: { after: 200 } }),
      moduleTable(FI_MODULES),
      new Paragraph({ spacing: { after: 200 } }),

      h("3.1 Key FI Configuration Highlights", HeadingLevel.HEADING_2),
      bullet("Chart of Accounts: INT (International) – with accounts structured for Indian GAAP"),
      bullet("Fiscal Year: April–March (K4 variant) aligned with Indian Income Tax Act"),
      bullet("Depreciation: Straight Line Method (SLM) as book depreciation; Written Down Value (WDV) per Companies Act Schedule II for tax"),
      bullet("GST: Configured as tax procedure TAXIN with CGST, SGST, IGST condition types"),
      bullet("Payment Terms: Net 30, Net 45, 2/10 Net 30 (early payment discount 2% in 10 days)"),
      bullet("Automatic Payment Programme (APP): F110 configured for weekly vendor payment runs"),

      // ── 4. MM ────────────────────────────────────────────────────────────
      pageBreak(),
      h("4. Materials Management (MM) – Functional Area", HeadingLevel.HEADING_1),
      p("The Materials Management module handles all procurement and inventory activities for Kashish Enterprises. MM is tightly integrated with FI for automatic account postings and with SD for availability checks and goods issue during sales order fulfilment."),
      new Paragraph({ spacing: { after: 200 } }),
      moduleTable(MM_MODULES),
      new Paragraph({ spacing: { after: 200 } }),

      h("4.1 Key MM Configuration Highlights", HeadingLevel.HEADING_2),
      bullet("Material Master Views: Basic Data 1&2, Purchasing, MRP 1-4, Accounting 1&2, Sales"),
      bullet("Valuation: Moving Average Price (MAP) for ROH/HALB; Standard Price for FERT"),
      bullet("Procurement Types: Standard PO, Framework Order, Contracts, Scheduling Agreements"),
      bullet("GR-Based Invoice Verification: Active for all POs to ensure three-way match"),
      bullet("Physical Inventory: Annual count procedure using MI01 (create), MI04 (enter), MI07 (post)"),
      bullet("Vendor Evaluation: Automated scoring on price level, price history, quality, and delivery"),

      // ── 5. SD ────────────────────────────────────────────────────────────
      pageBreak(),
      h("5. Sales & Distribution (SD) – Functional Area", HeadingLevel.HEADING_1),
      p("The Sales & Distribution module manages all customer-facing business processes from initial inquiry to final payment collection. SD is integrated with MM (availability check, goods issue) and FI (revenue posting, accounts receivable)."),
      new Paragraph({ spacing: { after: 200 } }),
      moduleTable(SD_MODULES),
      new Paragraph({ spacing: { after: 200 } }),

      h("5.1 Key SD Configuration Highlights", HeadingLevel.HEADING_2),
      bullet("Sales Document Flow: Inquiry (IN) → Quotation (QT) → Order (OR) → Delivery (LF) → Invoice (F2)"),
      bullet("Availability Check: Rule 01 (daily requirements) with replenishment lead time"),
      bullet("Transfer of Requirements: Active at schedule line category level to MRP"),
      bullet("Copy Control: Configured for all document-to-document copying with data transfer routines"),
      bullet("Output Determination: Order confirmation, delivery note, invoice via smartforms/PDF"),
      bullet("Returns Process: RE order type → LR return delivery → RE credit memo → FI reversal"),

      // ── 6. CUSTOMIZATION STEPS ──────────────────────────────────────────
      pageBreak(),
      h("6. Customization Steps", HeadingLevel.HEADING_1),
      p("The following table presents the phased customization roadmap for Kashish Enterprises across all three functional areas. Each phase builds upon the previous to ensure correct system configuration and integration."),
      new Paragraph({ spacing: { after: 200 } }),

      ...STEPS_DATA.flatMap(([num, title, tasks]) => [
        new Paragraph({ spacing: { after: 120 } }),
        stepsTable(num, title, tasks),
        new Paragraph({ spacing: { after: 240 } }),
      ]),

      // ── 7. INTEGRATION ARCHITECTURE ─────────────────────────────────────
      pageBreak(),
      h("7. Integration Architecture", HeadingLevel.HEADING_1),
      p("SAP integration between FI, MM, and SD ensures seamless data flow and eliminates manual entries. The key integration touch points for Kashish Enterprises are:"),
      new Paragraph({ spacing: { after: 120 } }),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2200, 2600, 2560, 2000],
        rows: [
          makeRow([
            makeCell("Integration Point", true, 2200, BLUE),
            makeCell("Trigger Event", true, 2600, BLUE),
            makeCell("Accounting Entry", true, 2560, BLUE),
            makeCell("T-Code", true, 2000, BLUE),
          ], true),
          makeRow([
            makeCell("MM → FI (GR)", false, 2200, LBLUE),
            makeCell("Goods Receipt against PO", false, 2600, LBLUE),
            makeCell("Stock A/c Dr / GR-IR Cr", false, 2560, LBLUE),
            makeCell("MIGO (101)", false, 2000, LBLUE),
          ]),
          makeRow([
            makeCell("MM → FI (MIRO)", false, 2200),
            makeCell("Vendor Invoice Posting", false, 2600),
            makeCell("GR-IR Dr / Vendor Cr", false, 2560),
            makeCell("MIRO", false, 2000),
          ]),
          makeRow([
            makeCell("SD → MM (PGI)", false, 2200, LBLUE),
            makeCell("Post Goods Issue", false, 2600, LBLUE),
            makeCell("COGS Dr / Stock Cr", false, 2560, LBLUE),
            makeCell("VL02N / PGI", false, 2000, LBLUE),
          ]),
          makeRow([
            makeCell("SD → FI (Billing)", false, 2200),
            makeCell("Customer Invoice Creation", false, 2600),
            makeCell("Customer Dr / Revenue Cr", false, 2560),
            makeCell("VF01", false, 2000),
          ]),
          makeRow([
            makeCell("FI → MM (Payment)", false, 2200, LBLUE),
            makeCell("Automatic Payment Run", false, 2600, LBLUE),
            makeCell("Vendor Dr / Bank Cr", false, 2560, LBLUE),
            makeCell("F110", false, 2000, LBLUE),
          ]),
        ]
      }),

      // ── 8. TESTING & SIGN-OFF ────────────────────────────────────────────
      pageBreak(),
      h("8. Testing Strategy & Sign-Off", HeadingLevel.HEADING_1),
      h("8.1 Unit Testing", HeadingLevel.HEADING_2),
      p("Each configuration object is tested individually. Consultants document test results in a unit test log against defined test cases covering positive, negative, and boundary conditions."),

      h("8.2 Integration Testing", HeadingLevel.HEADING_2),
      p("Full business process cycles (Procure-to-Pay and Order-to-Cash) are executed in the Quality Assurance (QAS) client. Financial postings are validated by the FI team after each integration test."),

      h("8.3 User Acceptance Testing (UAT)", HeadingLevel.HEADING_2),
      p("Business process owners and key users execute UAT scenarios in the QAS client. Any defects are logged in the defect tracker and resolved before sign-off."),

      h("8.4 Sign-Off Procedure", HeadingLevel.HEADING_2),
      bullet("FI Process Owner: Signs off on financial configuration and reporting"),
      bullet("MM Process Owner: Signs off on procurement and inventory configuration"),
      bullet("SD Process Owner: Signs off on sales and distribution configuration"),
      bullet("Project Manager: Final sign-off authorising transport to Production client"),

      // ── 9. CONCLUSION ────────────────────────────────────────────────────
      pageBreak(),
      h("9. Conclusion", HeadingLevel.HEADING_1),
      p("This Blueprint Document establishes the complete organisational structure and SAP customization framework for Kashish Enterprises Pvt. Ltd. The phased approach covering Enterprise Structure setup, FI configuration, MM configuration, SD configuration, and integration testing ensures that the SAP implementation is systematic, traceable, and aligned with business requirements."),
      p("Adherence to the steps outlined in this document will result in a fully functional SAP S/4 HANA environment enabling Kashish Enterprises to manage its financial accounting, procurement, inventory, and sales distribution operations on a single integrated platform."),
      new Paragraph({
        spacing: { before: 400, after: 80 },
        children: [new TextRun({ text: "Document Prepared By:", bold: true, size: 22 })]
      }),
      p("SAP Implementation Team – Kashish Enterprises Pvt. Ltd."),
      p("Date: April 2025 | Version: 1.0 | Status: Final"),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync(outPath, buffer);
  console.log('Report generated:', outPath);
}).catch(err => {
  console.error('Error:', err);
  process.exit(1);
});
