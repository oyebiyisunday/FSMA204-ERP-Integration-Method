// Builds FSMA204_ERP_SAP_Field_Mapping_Method_v<VERSION>.docx and FSMA204_KDE_SAP_Mapping.csv from the text below.
// Usage (from this folder): npm ci && node build_guide.js
// Then, for the PDF: see README.md (LibreOffice headless conversion).
// Requires Node.js 18 or later and the "docx" npm package pinned in package.json.
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, Header, Footer,
  AlignmentType, HeadingLevel, LevelFormat, WidthType, BorderStyle, ShadingType,
  PageNumber, TableLayoutType, VerticalAlign,
} = require("docx");

const VERSION = "1.1";
const TITLE = "Mapping ERP Data to FSMA 204 Traceability Events";
const SUBTITLE = "A Vendor-Neutral Method with Illustrative SAP Field Mappings";
const AUTHOR = "Sunday Michael Oyebiyi";
const ORCID = "https://orcid.org/0009-0000-1747-4710";
const DATE = "December 2026";
const OUT = path.join(__dirname, `FSMA204_ERP_SAP_Field_Mapping_Method_v${VERSION}.docx`);

const FONT = "Times New Roman";
const BODY = 22;      // 11 pt
const SMALL = 18;     // 9 pt, tables
const TEXT_W = 9360;  // 6.5 in between 1 in margins

// ---------- inline text: **bold**, *italic* ----------
function runs(text, opts = {}) {
  const out = [];
  const re = /(\*\*[^*]+\*\*|\*[^*]+\*)/g;
  let last = 0, m;
  while ((m = re.exec(text)) !== null) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...opts }));
    const t = m[0];
    if (t.startsWith("**")) out.push(new TextRun({ text: t.slice(2, -2), bold: true, ...opts }));
    else out.push(new TextRun({ text: t.slice(1, -1), italics: true, ...opts }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...opts }));
  return out;
}

const P = (text, o = {}) => new Paragraph({
  alignment: o.align ?? AlignmentType.JUSTIFIED,
  spacing: { after: o.after ?? 120, line: 276 },
  keepNext: o.keepNext, indent: o.indent,
  children: runs(text, o.run),
});
const H1 = (text) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] });
const H2 = (text) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] });
const BUL = (text) => new Paragraph({
  numbering: { reference: "bullets", level: 0 }, alignment: AlignmentType.JUSTIFIED,
  spacing: { after: 80, line: 276 }, children: runs(text),
});
const NUM = (ref, text) => new Paragraph({
  numbering: { reference: ref, level: 0 }, alignment: AlignmentType.LEFT,
  spacing: { after: 80, line: 252 }, children: runs(text, { size: 20 }),
});
const CAPTION = (label, text) => new Paragraph({
  keepNext: true, spacing: { before: 200, after: 80 },
  children: [new TextRun({ text: label + ". ", bold: true, size: 20 }), new TextRun({ text, size: 20 })],
});

// ---------- tables: horizontal rules only ----------
const RULE = (sz) => ({ style: BorderStyle.SINGLE, size: sz, color: "000000" });
const THIN = { style: BorderStyle.SINGLE, size: 2, color: "BFBFBF" };
const NONE = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };

function table(widths, header, rows, o = {}) {
  const size = o.size ?? SMALL;
  const total = widths.reduce((a, b) => a + b, 0);
  if (total !== TEXT_W) throw new Error(`table widths sum ${total}`);
  const cell = (text, w, isHead, isLastRow) => new TableCell({
    width: { size: w, type: WidthType.DXA },
    margins: { top: 50, bottom: 50, left: 80, right: 80 },
    verticalAlign: VerticalAlign.TOP,
    shading: isHead ? { type: ShadingType.CLEAR, color: "auto", fill: "EDEDED" } : undefined,
    borders: {
      top: isHead ? RULE(12) : NONE,
      left: NONE,
      bottom: isHead ? RULE(6) : isLastRow ? RULE(12) : THIN,
      right: NONE,
    },
    children: [new Paragraph({
      alignment: AlignmentType.LEFT, spacing: { after: 0, line: 240 },
      children: runs(text, { size, bold: isHead || undefined }),
    })],
  });
  return new Table({
    width: { size: TEXT_W, type: WidthType.DXA },
    columnWidths: widths,
    layout: TableLayoutType.FIXED,
    rows: [
      new TableRow({ tableHeader: true, cantSplit: true, children: header.map((h, i) => cell(h, widths[i], true, false)) }),
      ...rows.map((r, ri) => new TableRow({
        cantSplit: true,
        height: o.rowHeight ? { value: o.rowHeight, rule: "atLeast" } : undefined,
        children: r.map((c, i) => cell(c, widths[i], false, ri === rows.length - 1)),
      })),
    ],
  });
}
const GAP = () => new Paragraph({ spacing: { after: 120 }, children: [] });

// ---------- content ----------
const body = [];
const add = (...x) => body.push(...x);

// Title block
add(
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 120 },
    children: [new TextRun({ text: TITLE, bold: true, size: 32 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 },
    children: [new TextRun({ text: SUBTITLE, italics: true, size: 24 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 },
    children: [new TextRun({ text: AUTHOR, size: 24 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 40 },
    children: [new TextRun({ text: `ORCID: ${ORCID}`, size: 20 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "000000", space: 8 } },
    children: [new TextRun({ text: `Version ${VERSION}  ·  ${DATE}  ·  Licensed under CC BY 4.0`, size: 18 })] }),
);

// Summary
add(
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 80 },
    children: [new TextRun({ text: "Summary", bold: true, size: BODY })] }),
  P("The U.S. Food and Drug Administration’s Food Traceability Rule (21 CFR Part 1, Subpart S) requires persons who manufacture, process, pack or hold foods on the Food Traceability List to keep Key Data Elements (KDEs) for applicable Critical Tracking Events (CTEs). When FDA makes certain requests concerning an outbreak, recall or other public-health threat, the records must be provided in an electronic sortable spreadsheet within 24 hours or another time FDA has agreed, subject to the rule’s exceptions. Manufacturers often already hold much of this information in an enterprise resource planning (ERP) system, but it is spread across modules and seldom linked lot by lot. This guide presents a vendor-neutral, repeatable workflow that maps each applicable KDE to a candidate source-system field, a normalization rule and check, and an evidence status. It gives candidate SAP ECC and SAP S/4HANA tables and fields for receiving, transformation and shipping, rules for reversals, returns, batch splits, internal transfers and repacking, a register of common gaps with practical fixes, data-quality checks, a spreadsheet layout and a fully synthetic worked example. The SAP fields are illustrative candidates, not a tested connector specification; each firm must verify them against its own release and configuration. The result is a practical mapping aid, not a compliance determination.",
    { indent: { left: 432, right: 432 } }),
  P("**Keywords:** food traceability; FSMA 204; Food Traceability Rule; key data elements; critical tracking events; ERP; SAP; lot genealogy; recall; data quality",
    { indent: { left: 432, right: 432 }, after: 200, align: AlignmentType.LEFT }),
  new Table({
    width: { size: TEXT_W, type: WidthType.DXA }, columnWidths: [TEXT_W], layout: TableLayoutType.FIXED,
    rows: [new TableRow({ children: [new TableCell({
      width: { size: TEXT_W, type: WidthType.DXA },
      margins: { top: 100, bottom: 100, left: 160, right: 160 },
      shading: { type: ShadingType.CLEAR, color: "auto", fill: "F2F2F2" },
      borders: { top: { style: BorderStyle.SINGLE, size: 4, color: "808080" }, left: { style: BorderStyle.SINGLE, size: 4, color: "808080" }, bottom: { style: BorderStyle.SINGLE, size: 4, color: "808080" }, right: { style: BorderStyle.SINGLE, size: 4, color: "808080" } },
      children: [new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 0, line: 252 },
        children: runs("**Important notice.** This guide describes a data-engineering method. It is not legal advice, FDA guidance or a compliance certification. Firms must determine their own coverage, exemptions, applicable CTEs and KDEs, and current deadlines from the rule and FDA materials. SAP, SAP ECC and SAP S/4HANA are trademarks of SAP SE; they are named only as examples, and this guide is not affiliated with or endorsed by SAP SE. The SAP fields listed are candidate locations that must be validated against the firm’s release, configuration and extensions. Example company names, products, lot codes and quantities are fictional.", { size: 20 }) })],
    })] })],
  }),
  GAP(),
);

// 1 Introduction
add(
  H1("1. Introduction"),
  H2("1.1 Regulatory requirements"),
  P("FDA published the Food Traceability Rule on 21 November 2022 [1], implementing section 204 of the FDA Food Safety Modernization Act [4]. The rule, codified at 21 CFR Part 1, Subpart S [2], applies to persons who manufacture, process, pack or hold foods on FDA’s Food Traceability List (FTL), subject to full and partial exemptions. The list includes, among others, cheeses other than hard cheeses, shell eggs, nut butters, fresh herbs, leafy greens (including fresh-cut), melons, peppers, sprouts, tomatoes, tropical tree fruits, fresh-cut fruits and vegetables, finfish, crustaceans, molluscan shellfish and ready-to-eat deli salads. Each firm must assess its own foods, activities and exemptions against the current rule."),
  P("The rule is organized around three concepts:", { keepNext: true }),
  BUL("**Traceability lot code (TLC):** the code that identifies a specific lot of a listed food. A TLC is assigned when a raw agricultural commodity is initially packed, when a food from a fishing vessel is first received on land, or when a food is transformed (§ 1.1320). A receiver must also assign one when it receives a listed food without a TLC from a person to whom the rule does not apply, unless the receiver is a retail food establishment or restaurant (§ 1.1345(b)). Otherwise, parties downstream record and pass on the code they received and must not create a new one."),
  BUL("**Critical Tracking Events (CTEs):** the supply-chain events for which records are required: harvesting, cooling, initial packing, first land-based receiving, shipping, receiving and transformation (§§ 1.1325–1.1350). Transformation includes manufacturing or processing a food and changing a food (for example by commingling, repacking or relabeling) or its packaging or packing, when the output is a food on the FTL. Shipping and receiving include intracompany shipments between locations of the same firm at different street addresses (§ 1.1310)."),
  BUL("**Key Data Elements (KDEs):** the specific data that must be kept for each CTE, such as the TLC, the product description, the quantity and unit of measure, the location descriptions of the parties involved, the event date and the reference document. A *location description* is the business name, phone number, physical location address (or geographic coordinates), and city, State and ZIP code for domestic locations, with comparable information including country for foreign locations. A *product description* includes the product name (with the brand name, commodity and variety where applicable), packaging size and packaging style (§ 1.1310)."),
  P("Firms must also establish and maintain a traceability plan (§ 1.1315(a)), keep the previous plan for two years after updating it (§ 1.1315(b)), and keep required records for two years from the date they were created or obtained (§ 1.1455(d)). Records kept in the ordinary course of business may be used if they contain the required information, and may be supplemented as necessary (§ 1.1455(f)); the information need not be kept in a single set of records, provided the traceability plan indicates the format and location of the records (§ 1.1455(g); § 1.1315(a)(1)). These two provisions are the premise of this guide. All required records must be made available to FDA within 24 hours of a request, or within a reasonable time to which FDA has agreed (§ 1.1455(c)(1)). When FDA requests information to address an outbreak, a recall or another threat to public health, information kept under §§ 1.1325–1.1350 generally must be provided as an electronic sortable spreadsheet within the same time, subject to the exceptions in § 1.1455(c)(3)(iii)–(iv)."),
  P("**Compliance status (check before relying on it).** The original compliance date was 20 January 2026. In August 2025 FDA proposed extending it by 30 months to 20 July 2028 [7]. Separately, the Continuing Appropriations, Agriculture, Legislative Branch, Military Construction and Veterans Affairs, and Extensions Act, 2026 [6] directed FDA not to enforce the rule before that date, and FDA has stated that it intends to comply with that directive [3]. The directive limits enforcement; it does not by itself amend the regulation. In June 2026 FDA also held a public meeting and released a discussion paper on possible additional flexibilities for the rule’s lot-level tracking requirement [3]. Any flexibility FDA adopts could change how lot-level KDEs must be kept. This guide reflects the sources archived with it; check FDA’s current webpage and the eCFR before relying on any date or requirement."),
  H2("1.2 Why ERP data alone is not sufficient"),
  P("An ERP system may already hold records relevant to many KDEs, such as purchase receipts, production orders and outbound deliveries, but where those data sit and how complete they are differ from firm to firm. Three kinds of issue are worth investigating. They are prompts for a mapping exercise, not findings from a survey of manufacturers.", { keepNext: true }),
  BUL("**Scattered data.** The KDEs for a single event may sit in several modules: the receiving date in inventory management, the supplier address in the vendor master, the supplier’s lot code in a batch attribute and the bill of lading number in a free-text field."),
  BUL("**Missing elements.** The supplier’s TLC, the TLC source and complete location contact details may not be captured at all. Whether they are, and how often, varies by firm."),
  BUL("**Broken genealogy.** Lot links break where materials are backflushed without batch numbers, mixed in bulk storage, reworked, or moved between sites without a batch-managed transfer."),
  P("Having an ERP system does not show that its records support a complete, retrievable and sortable response; each firm should test this for itself. A separate traceability application may help, but this method starts with a documented field map and gap assessment rather than assuming a particular product or architecture."),
  H2("1.3 Scope of this guide"),
  P("This guide provides (i) a nine-step workflow for turning existing ERP records into FSMA 204 records, with an evidence-status scale for each mapping (Section 2); (ii) candidate SAP ECC and S/4HANA source fields, normalization rules and checks for every KDE of the receiving, transformation and shipping CTEs (Section 3); (iii) a register of common gaps with fixes (Section 4); (iv) procedures for extracting and linking records, including rules for reversals, returns, batch splits, internal transfers and repacking (Section 5), and for validating them (Section 6); (v) a layout and rehearsal routine for the sortable spreadsheet (Section 7); and (vi) a fully synthetic worked example (Section 8). Section 9 gives an implementation roadmap and Section 10 sets out its limitations. The method is vendor-neutral: SAP serves only as a widely deployed example, and the same steps apply to other ERP systems."),
);

// 2 Method overview
add(
  H1("2. Method overview"),
  P("Table 1 summarizes the nine steps. Steps 1 to 4 establish what must be captured and where; steps 5 to 7 build and check the data; steps 8 and 9 produce and rehearse the response to FDA.", { keepNext: true }),
  CAPTION("Table 1", "The nine steps of the method"),
  table([1500, 5060, 2800], ["Step", "Activity", "Output"], [
    ["1. Scope", "Identify which purchased, produced and shipped materials are on, or contain, Food Traceability List foods, and flag them in the material master.", "FTL material list; FTL flag on each material"],
    ["2. Locations", "Build one location reference list covering the firm’s own sites, suppliers’ ship-from locations and customers’ ship-to locations, each with the elements of a location description.", "Location reference table"],
    ["3. Map", "For each CTE the firm performs, map every required KDE to its source field (Section 3).", "KDE-to-field mapping"],
    ["4. Close gaps", "Decide how each missing KDE will be captured from now on (Section 4).", "Gap register; process and configuration changes"],
    ["5. Extract", "Build saved, repeatable extracts for receiving, transformation and shipping events, filtered to FTL materials.", "One record set per CTE"],
    ["6. Link", "Link records by TLC: receiving lots to the production lots that used them, and production lots to the shipments that carried them.", "Forward and backward lot genealogy"],
    ["7. Validate", "Run the data-quality checks in Section 6 and fix exceptions at the source.", "Exception report; corrected master data"],
    ["8. Produce", "Generate the sortable spreadsheet for any product and date range (Section 7).", "Sortable spreadsheet"],
    ["9. Rehearse", "Run a timed mock request at least quarterly and record how long it took.", "Drill log; improvements"],
  ]),
  GAP(),
  P("**Evidence status.** For each mapping, record how far it has been proved, using four levels: **E0 – candidate**, named but not yet checked in the firm’s system (every mapping in Tables 2 to 4 is at E0); **E1 – field confirmed**, the table and field exist with the expected meaning in the firm’s data dictionary; **E2 – data confirmed**, the field is populated correctly for a sample of FTL records; **E3 – tested**, a timed mock request has been answered from the extract and checked against source documents. Each mapping also has a field type: standard SAP field, configuration-dependent, or custom. Appendix A gives a worksheet for recording both."),
);

// 3 Mapping
// Each row: [Required KDE, Candidate SAP source (field type), Normalization and check, Notes and common gaps].
// The same rows are written to FSMA204_KDE_SAP_Mapping.csv (see end of file).
const MAP_HEAD = ["Required KDE", "Candidate SAP source (field type)", "Normalization and check", "Notes and common gaps"];
const MAP_W = [1700, 2620, 2420, 2620];
const RECEIVING = [
  ["Traceability lot code", "Vendor batch (LICHA) on the batch master (MCH1/MCHA) and the material document (MSEG/MATDOC), linked to the internal batch (CHARG). Standard field; capture depends on configuration.", "Keep exactly as on the supplier’s label or ASN, including leading zeros; trim spaces only. Check: present for every FTL receipt; not truncated (LICHA is 15 characters in standard releases; confirm in SE11).", "Make it mandatory for FTL materials. One internal batch should carry one supplier TLC (Section 5.1). For suppliers not subject to the rule, see the § 1.1345(b) note below."],
  ["Quantity and unit of measure", "Goods receipt quantity and unit (MSEG/MATDOC: ERFMG/ERFME in the unit of entry, or MENGE/MEINS in the base unit). Standard.", "Convert to one reporting unit per material. Check: net of reversals (Section 5.1); greater than zero.", "Use units FDA can understand, such as cases or pounds."],
  ["Product description", "Material description (MAKT-MAKTX) plus pack size and pack style from material master or classification data; brand, commodity and variety where applicable. Standard fields; content depends on configuration.", "Compose one text: name, brand, commodity, variety, pack size, pack style. Check: every applicable part present.", "§ 1.1310 defines product description to include packaging size and packaging style; a short material text often lacks them. Keep the supplier’s description too if it differs."],
  ["Location description of the immediate previous source (other than a transporter)", "Vendor master address (LFA1; in S/4HANA the business partner address in ADRC) or the ship-from partner on the inbound delivery. Standard; partner use depends on configuration.", "Map to an ID in the location reference table. Check: complete location description (§ 1.1310).", "Confirm it is the actual ship-from location, not the vendor’s ordering address or the carrier."],
  ["Location description where received", "Receiving plant (MSEG/MATDOC-WERKS) and its address through T001W-ADRNR (central address tables ADRC and ADR2). Standard.", "Map to an ID in the location reference table. Check: complete location description.", "T001W itself holds no telephone number, and storage locations have no address of their own."],
  ["Date received", "Goods receipt posting date (MKPF/MATDOC-BUDAT), or document date (BLDAT) if that is used for the physical receipt date. Standard.", "ISO date (YYYY-MM-DD) in the local date of the receiving location. Check: date order (Table 7).", "The posting date can differ from the physical receipt date. Define which one is used in the traceability plan."],
  ["TLC source or TLC source reference", "No standard field; store in a batch classification characteristic or a custom field. Custom.", "Store a location reference ID, or a TLC source reference such as the FDA Food Facility Registration Number or a web address. Check: present for every FTL receipt.", "Common gap. Agree the format with suppliers."],
  ["Reference document type and number", "Purchase order (MSEG/MATDOC-EBELN); delivery note (MKPF/MATDOC-XBLNR); bill of lading at goods receipt (MKPF-FRBNR; confirm the MATDOC equivalent). Standard.", "Store type and number in separate columns. Check: both present.", "Use the dedicated bill-of-lading field rather than free text."],
];
const TRANSFORMATION = [
  ["For each input lot: TLC, product description, quantity and unit used", "Goods issues to the production or process order (movement type 261) with batch, order number (AUFNR) and quantity; batch where-used data (CHVW, transaction MB56; confirm availability in S/4HANA). Standard.", "One row per input lot. Check: every FTL input has a batch; reversals (262) netted.", "Backflushing without batch determination breaks the link. Require batch-managed issue for FTL inputs."],
  ["New traceability lot code", "Batch of the output at goods receipt from the order (movement type 101). Standard.", "Check: unique across materials (duplicate-TLC check, Table 7).", "This is where the firm assigns a TLC (§ 1.1320(a))."],
  ["Location description for the transformation (TLC source)", "Producing plant (WERKS) and its address through T001W-ADRNR. Standard.", "Map to an ID in the location reference table. Check: complete location description.", "This location is the TLC source for every lot the firm creates. Record the TLC source reference as well, if one is used."],
  ["Date transformation completed", "Posting date of the output goods receipt, or the order’s actual finish date. Standard.", "ISO local date; one documented definition.", "Document the definition in the traceability plan."],
  ["Product description; quantity and unit of the new food", "As for receiving (MAKT plus pack size and pack style); goods receipt quantity and unit. Standard.", "As for receiving.", "—"],
  ["Reference document type and number", "Production or process order number (AUFNR). Standard.", "Type and number in separate columns.", "—"],
];
const SHIPPING = [
  ["Traceability lot code", "Batch on the outbound delivery item (LIPS-CHARG); for lots passed through unchanged, the supplier TLC (LICHA) of that batch. Standard.", "Take batches from batch-split sub-items, not the main item (Section 5.1). Check: TLC equals the TLC received or assigned.", "Ship the supplier’s TLC for pass-through lots; do not create a new TLC when only shipping (§ 1.1320(b))."],
  ["Quantity and unit of measure", "Delivery quantity and unit (LIPS-LFIMG, VRKME). Standard.", "Convert to the reporting unit; net of goods-issue reversals.", "—"],
  ["Product description", "Delivery item text (LIPS-ARKTX) or MAKT, plus pack size and pack style. Standard.", "As for receiving.", "—"],
  ["Location description of the immediate subsequent recipient (other than a transporter)", "Ship-to party on the delivery (LIKP-KUNNR) and its address (KNA1; in S/4HANA the business partner address in ADRC). Standard.", "Map to an ID in the location reference table. Check: complete location description.", "Use the receiving location, not the carrier or the sold-to party. Telephone numbers are often missing."],
  ["Location description of the location shipped from", "Shipping plant (LIPS-WERKS) and its address through T001W-ADRNR; shipping point (LIKP-VSTEL) for internal reference only. Standard.", "Map to an ID in the location reference table.", "—"],
  ["Date shipped", "Actual goods issue date (LIKP-WADAT_IST). Standard.", "ISO local date. Check: date order (Table 7).", "Use the actual date, not the planned date."],
  ["TLC source or TLC source reference", "The firm’s own plant for lots it transformed; carried forward from receiving for lots passed through. Derived.", "Check: present for every shipped FTL lot.", "Requires the receiving gap in Table 2 to be closed."],
  ["Reference document type and number", "Delivery number (LIKP-VBELN); bill of lading (LIKP-BOLNR) or shipment document. Standard.", "Type and number in separate columns.", "—"],
];

add(
  H1("3. Mapping the Key Data Elements"),
  P("Tables 2 to 4 give, for each KDE of the receiving, transformation and shipping CTEs, a candidate SAP ECC and S/4HANA source with its field type (standard field, configuration-dependent or custom), a normalization rule and check, and notes on common gaps. These events are common in manufacturing, but each firm must identify every CTE that applies to its foods and its role. Every mapping in these tables is at evidence status E0 (Section 2): the field names are a starting point and have not been verified against a live SAP instance or a certified connector. Release, configuration and extensions can change both whether a field is available and what it means. Before relying on a mapping, confirm each table and field in the firm’s own data dictionary (for example, transaction SE11). The same rows are provided as a CSV file with this guide."),
  H2("3.1 Receiving (21 CFR 1.1345)"),
  CAPTION("Table 2", "Receiving KDEs (§ 1.1345(a)) and candidate SAP sources"),
  table(MAP_W, MAP_HEAD, RECEIVING),
  GAP(),
  P("**Receiving from a person to whom the rule does not apply (§ 1.1345(b)).** The record set differs. The receiver assigns a TLC if none has been assigned (unless it is a retail food establishment or restaurant), records the location where it received the food as the TLC source (and, if applicable, the TLC source reference), and keeps the other elements in § 1.1345(b). Flag such suppliers in the vendor master so that the extract applies the right rule."),
  H2("3.2 Transformation (21 CFR 1.1350)"),
  CAPTION("Table 3", "Transformation KDEs (§ 1.1350(a)) and candidate SAP sources"),
  table(MAP_W, MAP_HEAD, TRANSFORMATION),
  GAP(),
  P("Transformation also covers commingling, repacking and relabeling when the output is a listed food (§ 1.1310); Section 5.1 explains how to recognize these in SAP. If a firm transforms a raw agricultural commodity on the FTL that was not initially packed before the transformation, it must also keep the initial-packing records in § 1.1330 (§ 1.1350(b)); those are outside the scope of Table 3."),
  H2("3.3 Shipping (21 CFR 1.1340)"),
  CAPTION("Table 4", "Shipping KDEs (§ 1.1340(a)) and candidate SAP sources"),
  table(MAP_W, MAP_HEAD, SHIPPING),
  GAP(),
  H2("3.4 Internal transfers and information sent downstream"),
  P("Under § 1.1310, shipping and receiving include intracompany shipments from one location at a particular street address of a firm to another location at a different street address of the same firm. A stock transfer between such sites therefore needs a shipping record at the sending site and a receiving record at the receiving site, and the TLC does not change (Section 5.1). When a firm ships, it must also send the immediate subsequent recipient (other than a transporter) the information in § 1.1340(a)(1)–(7), that is, every shipping KDE except the reference document (§ 1.1340(b)). The integration should therefore include an outbound document, such as a bill of lading or an advance ship notice, that carries these elements."),
);

// 4 Gaps
add(
  H1("4. Managing likely mapping gaps"),
  P("Table 5 lists gaps that commonly appear when the mapping in Section 3 is applied, with practical fixes. Each gap should be entered in the gap register with an owner and a target date.", { keepNext: true }),
  CAPTION("Table 5", "Common gaps and practical fixes"),
  table([2200, 3080, 4080], ["Gap", "Why it matters", "Practical fix"], [
    ["Supplier TLC not recorded", "Without it, a trace stops at the receiving dock.", "Make the vendor batch field mandatory for FTL materials at goods receipt; scan it from the case label where possible."],
    ["TLC source not recorded", "It is a required KDE for receiving and shipping.", "Ask suppliers to include it on the bill of lading or advance ship notice; store it as a batch characteristic."],
    ["Location descriptions incomplete", "Each location description needs a business name, phone number, physical address (or geographic coordinates), and city, State and ZIP code, or the foreign equivalent with country (§ 1.1310).", "Maintain a single location reference table; consider GS1 Global Location Numbers as identifiers [5]."],
    ["Supplier TLC longer than the field", "A truncated TLC no longer matches the supplier’s records.", "Compare supplier TLC lengths with the field length (LICHA is 15 characters in standard releases); if needed, store the full TLC in a classification characteristic or custom field."],
    ["Batch numbers not unique across materials", "If batches are unique only per material or plant, the same number can identify lots of different products.", "Check the batch level (material, plant or client). Use client-level batch numbers, or form the TLC from a prefix plus the batch number, and test uniqueness."],
    ["Product descriptions without pack size or style", "The product description KDE is incomplete (§ 1.1310).", "Add pack size and pack style to the material master or a classification characteristic and include them in the extract."],
    ["FTL materials not identified", "Extracts pick up the wrong materials or miss some.", "Add an FTL flag (a classification characteristic or material group) and review it whenever a material is created."],
    ["Backflushing or bulk mixing", "Input lots cannot be tied to output lots.", "Require batch determination for FTL inputs; for silos and tanks, define a documented time-window rule linking input lots to output lots."],
    ["Rework", "Rework creates loops in the genealogy.", "Treat rework as a transformation with its own reference document."],
    ["Inconsistent units of measure", "Quantities do not reconcile across events.", "Standardize on one reporting unit per material and convert in the extract."],
    ["Reference documents in free text", "Document numbers cannot be found quickly.", "Use dedicated fields for document numbers and record the document type."],
  ]),
  GAP(),
);

// 5 Extract and link
add(
  H1("5. Extracting and linking records"),
  P("Build one saved extract per CTE, each filtered to FTL materials and parameterized by product and date range. Each extract returns one row per event per lot, with the KDE columns from Section 3. The extracts are then linked in two directions:", { keepNext: true }),
  BUL("**Trace back (one step back).** Start from a finished-goods lot. Find its production order, then the input lots issued to that order (movement type 261 or the batch where-used list), then the goods receipts that brought those input lots in, with their supplier TLCs and TLC sources."),
  BUL("**Trace forward (one step forward).** Start from an ingredient lot. Find the production orders that consumed it, the output lots they produced and the deliveries that shipped those output lots, with ship-to locations and dates."),
  P("The rule requires each firm to keep records of its own events; it does not require any firm to hold the whole supply chain. Linking a firm’s own receiving, transformation and shipping records is what allows it to answer FDA’s questions about which lots came in, which went out and to whom."),
  H2("5.1 Event-handling rules"),
  P("A plain extract of goods movements can produce wrong records: reversed postings that look like real events, delivery quantities counted twice, or transfers and repacks that never appear as CTEs. Table 6 gives rules for these cases. The SAP signals are examples; confirm the movement types and fields used in the firm’s own system.", { keepNext: true }),
  CAPTION("Table 6", "Event-handling rules"),
  table([1900, 3300, 4160], ["Situation", "SAP signal (examples)", "Rule"], [
    ["Reversals and cancellations", "Reversal movement types such as 102 (goods receipt), 262 (goods issue to an order) and 602 (goods issue for a delivery); the reversal document points to the original (MSEG/MATDOC-SMBLN).", "Net each reversal against the document it reverses before producing records. Do not report a reversed event as if it happened. Keep both documents in the audit trail."],
    ["Partial receipts and split shipments", "Several goods receipts against one purchase order; several deliveries for one order or lot.", "Each physical receipt or shipment is its own event record: one row per event per lot."],
    ["Batch split in deliveries", "A delivery main item without a batch and batch sub-items that point to it (LIPS-UECHA).", "Take TLC and quantity from the batch sub-items; leave out the main item’s total so the quantity is not counted twice."],
    ["Several supplier lots in one internal batch, or one supplier lot in several batches", "The batch master holds one vendor batch value (LICHA) per batch.", "Receive each supplier lot as its own batch. If lots of a listed food are physically combined, that is commingling, a transformation that needs a new TLC (§§ 1.1310, 1.1320)."],
    ["Transfers between the firm’s own sites", "Stock transport orders and plant-to-plant transfer postings (for example 641 with 101, 351 with 101, 301, or 303 with 305).", "If the sites have different street addresses, record shipping at the sending site and receiving at the receiving site (§ 1.1310). The TLC does not change."],
    ["Repacking, relabeling and commingling", "Repack or relabel orders, or transfer postings that change the material or the batch (for example 309, or 311 with a batch change).", "When the output is a listed food, treat the event as a transformation: link input and output lots and assign a new TLC (§§ 1.1310, 1.1320(a))."],
    ["Returns", "Customer returns (for example movement types 651 and 653) and returns to suppliers (for example 122 or 161).", "A return shipped back to the firm is received after transport from another location; a return sent to a supplier is shipped. Record them as receiving or shipping events under the original TLC unless the food is transformed, and check FDA’s current FAQs on returns."],
    ["Corrections to records", "Changed master data or corrected postings.", "Correct at the source, keep a record of what changed and when, re-run the affected extracts, and keep original records or true copies (§ 1.1455(a))."],
    ["Dates and time zones", "Posting dates kept in each plant’s local calendar.", "The rule requires event dates, not times. Record each event in the local date of the location where it happened, and document the convention in the traceability plan."],
  ]),
  GAP(),
);

// 6 Validation
add(
  H1("6. Validation checks"),
  P("Table 7 lists checks to run against the linked extracts before any request arrives.", { keepNext: true }),
  CAPTION("Table 7", "Data-quality checks"),
  table([2000, 4280, 3080], ["Check", "Rule", "Action on failure"], [
    ["Missing TLC", "Every FTL receiving, transformation and shipping record has a TLC.", "Correct at source; recover the missing lot code from the paperwork."],
    ["Missing TLC source", "Every received and shipped lot has a TLC source or TLC source reference.", "Contact the supplier; update the batch record."],
    ["Orphan input lot", "Every FTL input lot issued to production has a receiving record.", "Find the receipt; check for transfers between sites."],
    ["Orphan output lot", "Every shipped lot that the firm transformed has a transformation record.", "Check for production receipts posted without an order."],
    ["Quantity balance", "Quantities reconcile using documented units, yield, adjustments and timing rules. This is an internal data-quality check, not a standalone regulatory test.", "Investigate unit-of-measure errors and unposted movements."],
    ["Unit of measure", "Each material uses one reporting unit.", "Fix conversions in the material master."],
    ["Date order", "Receiving date ≤ transformation date ≤ shipping date for linked lots.", "Check posting-date practices."],
    ["Location completeness", "Every location used has a complete location description: business name, phone number, physical address (or geographic coordinates), and city, State and ZIP code or the foreign equivalent with country.", "Update the location reference table."],
    ["Product description completeness", "Every FTL product description has a product name, pack size and pack style, and brand, commodity and variety where applicable.", "Complete the material master or classification data."],
    ["Duplicate TLC", "A TLC the firm assigns is not reused for a different lot, including across materials.", "Check the batch level and batch-number ranges."],
    ["Truncated supplier TLC", "Supplier TLCs match the label or advance ship notice character for character.", "Move the TLC to a longer field."],
    ["Reversals netted", "No reported event has been reversed in the source system.", "Fix the extract logic (Table 6)."],
    ["Batch-split quantities", "Shipped quantity per delivery equals the sum of its batch sub-items, counted once.", "Fix the extract logic (Table 6)."],
    ["Transfer pairs", "Every transfer between sites at different street addresses has both a shipping and a receiving record.", "Add the missing record; check transfer movement types."],
  ]),
  GAP(),
  P("Run the checks weekly at first, then monthly once exception rates are low, and report the exception count as a simple data-quality measure."),
);

// 7 Spreadsheet
add(
  H1("7. Preparing for a sortable-spreadsheet request"),
  P("When FDA makes a request under § 1.1455(c)(3), it specifies the foods and date ranges, or the traceability lot codes, it needs. A production implementation should assemble the requested CTE records and KDEs into an electronic sortable spreadsheet, together with any other information needed to understand it (§ 1.1455(c)(3)(ii)), and check it against FDA’s current instructions. This guide describes the workflow; it does not supply a tested export tool."),
  P("FDA’s rule webpage offers an optional, illustrative sortable-spreadsheet template with one tab per CTE, each listing that CTE’s KDEs; firms are not required to use it [3]. A firm that prefers a single sheet can use a column layout such as:", { keepNext: true }),
  P("*Event type · Traceability lot code · Product description · Quantity · Unit of measure · Event date · Location of this event (name, address, telephone) · Previous source or subsequent recipient (name, address, telephone) · TLC source or TLC source reference · Reference document type · Reference document number*",
    { indent: { left: 432, right: 432 }, align: AlignmentType.LEFT }),
  P("To be confident of meeting the 24-hour window, a firm should:", { keepNext: true }),
  BUL("keep the extracts saved and tested, so that producing the spreadsheet requires only a product and a date range;"),
  BUL("name a primary and a backup person who can run them; and"),
  BUL("rehearse with a timed mock request at least quarterly, recording the time taken and any problems found."),
);

// 8 Worked example
add(
  H1("8. Worked example"),
  P("This fully synthetic illustration is not output from an SAP system. Example Salads Co. (fictional) makes bagged salad kits at its Anytown plant. It receives romaine hearts from Grower-Packer A, makes them into Caesar salad kits and ships the kits to two distribution centers. Table 8 shows the resulting records; every event takes place at the Example Salads Anytown plant.", { keepNext: true }),
  CAPTION("Table 8", "Event records for the worked example (synthetic)"),
  table([1160, 1340, 1080, 820, 950, 1240, 1300, 1470],
    ["CTE", "TLC", "Product", "Quantity", "Date", "Other party", "TLC source", "Reference document"], [
    ["Receiving", "GPA-ROM-0412", "Romaine hearts, 3-pack", "400 cases", "2027-04-14", "Grower-Packer A, packing shed", "Grower-Packer A, packing shed", "BOL 77810; PO 4500012345"],
    ["Transformation (input)", "GPA-ROM-0412", "Romaine hearts, 3-pack", "380 cases", "2027-04-15", "—", "—", "Prod. order 1000456"],
    ["Transformation (output)", "ESC-KIT-27105-A", "Caesar salad kit, 300 g", "2,400 cases", "2027-04-15", "—", "Example Salads, Anytown plant", "Prod. order 1000456"],
    ["Shipping", "ESC-KIT-27105-A", "Caesar salad kit, 300 g", "1,200 cases", "2027-04-16", "Distribution Center B", "Example Salads, Anytown plant", "Delivery 80012345; BOL 55120"],
    ["Shipping", "ESC-KIT-27105-A", "Caesar salad kit, 300 g", "1,200 cases", "2027-04-17", "Distribution Center C", "Example Salads, Anytown plant", "Delivery 80012351; BOL 55134"],
  ], { size: 16 }),
  GAP(),
  P("**Answering a request.** Suppose FDA asks for records of romaine-containing products received or shipped between 10 and 20 April 2027. Tracing forward from lot GPA-ROM-0412 shows that it went into kit lot ESC-KIT-27105-A, of which 1,200 cases went to Distribution Center B on 16 April and 1,200 cases to Distribution Center C on 17 April. Tracing back from the kit lot shows that it used 380 cases of GPA-ROM-0412, whose TLC was assigned by Grower-Packer A. An inventory balance shows that 20 cases of GPA-ROM-0412 remain in stock, which the firm can confirm and hold. The five rows illustrate a record layout; they are not an FDA submission or a system-generated export."),
  P("**What the example leaves out.** To stay readable, Table 8 abbreviates two KDEs. A full record would hold the complete location description of the plant, the grower-packer’s packing shed and each distribution center (business name, phone number and address), and a full product description with pack size and pack style, such as the number of 3-packs or kits per case. Because pack sizes and weights are not given, the example does not demonstrate the yield part of the quantity-balance check; the 20-case figure is an inventory balance only. The kit lot code follows the firm’s own convention (27105 = 2027, day 105, which is 15 April). Non-romaine kit components are not shown. The example does not exercise the event-handling rules in Table 6."),
);

// 9 Roadmap
add(
  H1("9. Implementation roadmap"),
  P("Table 9 gives an indicative plan for putting the method into practice.", { keepNext: true }),
  CAPTION("Table 9", "Implementation phases"),
  table([1400, 1700, 6260], ["Phase", "Typical duration", "Activities"], [
    ["Assess", "2–4 weeks", "Scope FTL materials; map KDEs (Section 3); list gaps (Section 4); write or update the traceability plan."],
    ["Fix", "4–12 weeks", "Configuration and process changes for the gaps; location reference table; supplier requests for TLC and TLC source."],
    ["Build", "2–6 weeks", "Saved extracts; linking logic; validation checks; spreadsheet output."],
    ["Prove", "Ongoing", "Timed mock requests; exception-rate tracking; review after every new FTL material, supplier or site."],
  ]),
  GAP(),
  P("Durations are indicative and depend on the firm’s systems, data quality and number of FTL materials."),
);

// 10 Limitations
add(
  H1("10. Limitations"),
  BUL("This guide gives candidate SAP mappings for receiving, transformation and shipping only. It does not provide complete mappings for harvesting, cooling, initial packing or first land-based receiving."),
  BUL("The SAP field names are illustrative candidates, not validated against a live SAP release or customer configuration. Before relying on a mapping, confirm each table and field in the firm’s own SAP data dictionary (for example, transaction SE11). No ERP connector, sortable-spreadsheet export or 24-hour retrieval test is supplied with this guide, and this version reports no results from applying the method to live ERP data. Results from field application will be reported in a later version, without employer or client data."),
  BUL("The method does not by itself make a firm compliant. Compliance depends on the firm’s own records, plan and procedures, and on current FDA requirements and guidance."),
  BUL("The worked example is synthetic and simplified. Section 5.1 gives rules for reversals, returns, batch splits, transfers and repacking, but the example does not exercise them, and each firm must test its own cases."),
  BUL("The regulatory content reflects the rule text published at 87 FR 70910 and FDA’s webpage as archived on 14 August 2026. FDA may adopt flexibilities or other changes after that date; check the current eCFR and FDA materials."),
);

// 11 Conclusion
add(
  H1("11. Conclusion"),
  P("FSMA 204 work in a manufacturing plant begins with knowing where each Key Data Element lives. The method presented here turns that question into a documented, testable map from each KDE to an ERP source field, a normalization rule and check, and an evidence status, with rules for the events that most often corrupt records, and then into linked extracts that can produce a sortable spreadsheet on request. Its SAP examples are candidates to verify, not a specification, and the method does not by itself make a firm compliant. Used with a firm’s own traceability plan, regular validation and timed mock requests, it gives quality, IT and operations staff a practical route from the data they already hold to the records the rule requires."),
);

// Back matter
add(
  H1("Disclosure"),
  P("The author develops CoreTrace, a traceability software platform, through CoreStack Technologies LLC. This method does not require CoreTrace or any other particular product, and no product of the author’s is described or evaluated in this guide."),
  H1("Sources"),
  P("The Federal Register final rule [1] and FDA’s rule webpage as captured on 14 August 2026 [3] are archived with this guide in the data folder of its repository. All example data in this guide are synthetic."),
  H1("References"),
  NUM("refs", "U.S. Food and Drug Administration, “Requirements for Additional Traceability Records for Certain Foods,” Final rule, *Federal Register*, vol. 87, no. 223, p. 70910, Nov. 21, 2022, Docket No. FDA-2014-N-0053. Available: https://www.federalregister.gov/documents/2022/11/21/2022-24417/requirements-for-additional-traceability-records-for-certain-foods"),
  NUM("refs", "*Code of Federal Regulations*, Title 21, Part 1, Subpart S, “Additional Traceability Records for Certain Foods,” §§ 1.1300–1.1465, as published at 87 FR 70910. Current text: https://www.ecfr.gov/current/title-21/chapter-I/subchapter-A/part-1/subpart-S"),
  NUM("refs", "U.S. Food and Drug Administration, “FSMA Final Rule on Requirements for Additional Traceability Records for Certain Foods,” webpage, archived Aug. 14, 2026. Available: https://www.fda.gov/food/food-safety-modernization-act-fsma/fsma-final-rule-requirements-additional-traceability-records-certain-foods"),
  NUM("refs", "FDA Food Safety Modernization Act, Pub. L. No. 111-353, § 204, 124 Stat. 3885 (2011)."),
  NUM("refs", "GS1 US, “Global Location Number (GLN),” resources on traceability and location identifiers, https://www.gs1us.org. Used only as a location-identifier reference; GS1 terminology does not replace the rule’s KDE requirements."),
  NUM("refs", "Continuing Appropriations, Agriculture, Legislative Branch, Military Construction and Veterans Affairs, and Extensions Act, 2026, H.R. 5371, 119th Congress. Available: https://www.congress.gov/bill/119th-congress/house-bill/5371"),
  NUM("refs", "U.S. Food and Drug Administration, “Requirements for Additional Traceability Records for Certain Foods: Compliance Date Extension,” Proposed rule, *Federal Register*, Aug. 7, 2025, FR Doc. 2025-14967. Available: https://www.federalregister.gov/documents/2025/08/07/2025-14967/requirements-for-additional-traceability-records-for-certain-foods-compliance-date-extension"),
);

// Appendix
add(
  new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: [new TextRun("Appendix A. Blank KDE mapping worksheet")] }),
  P("Copy one table per CTE the firm performs. For each KDE, record the source system, table and field with its field type (standard, configuration-dependent or custom), the normalization rule and check, the evidence status reached (E0 to E3, Section 2) with a pointer to the evidence, and the gap owner and planned fix. A completed mapping is not proof of compliance; retain test evidence and review changes.", { keepNext: true }),
  CAPTION("Table A1", "KDE mapping worksheet (one per CTE)"),
  table([2000, 2200, 2160, 1200, 1800], ["Required KDE", "Source system, field and field type", "Normalization and check", "Evidence status (E0–E3)", "Gap fix and owner"], [
    ["Traceability lot code", "", "", "", ""],
    ["Quantity and unit of measure", "", "", "", ""],
    ["Product description", "", "", "", ""],
    ["Location description (this event)", "", "", "", ""],
    ["Location description (other party)", "", "", "", ""],
    ["Event date", "", "", "", ""],
    ["TLC source or TLC source reference", "", "", "", ""],
    ["Reference document type and number", "", "", "", ""],
  ], { size: 20, rowHeight: 560 }),
);

// ---------- document ----------
const doc = new Document({
  creator: AUTHOR, lastModifiedBy: AUTHOR, title: TITLE, subject: SUBTITLE,
  keywords: "FSMA 204; food traceability; ERP; SAP; key data elements; critical tracking events",
  description: `Version ${VERSION}`,
  styles: {
    default: { document: { run: { font: FONT, size: BODY } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 26, bold: true },
        paragraph: { spacing: { before: 280, after: 120 }, keepNext: true, keepLines: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 23, bold: true, italics: true },
        paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, keepLines: true, outlineLevel: 1 } },
    ],
  },
  numbering: {
    config: [
      { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 432, hanging: 288 } } } }] },
      { reference: "refs", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "[%1]", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 504, hanging: 504 } } } }] },
    ],
  },
  sections: [{
    properties: {
      titlePage: true,
      page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440, header: 708, footer: 708 } },
    },
    headers: {
      first: new Header({ children: [new Paragraph({ children: [] })] }),
      default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT,
        children: [new TextRun({ text: `Oyebiyi · ${TITLE} · v${VERSION}`, italics: true, size: 16, color: "595959" })] })] }),
    },
    footers: {
      first: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER,
        children: [new TextRun({ children: ["Page ", PageNumber.CURRENT, " of ", PageNumber.TOTAL_PAGES] })] })] }),
      default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER,
        children: [new TextRun({ children: ["Page ", PageNumber.CURRENT, " of ", PageNumber.TOTAL_PAGES] })] })] }),
    },
    children: body,
  }],
});

Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(OUT, buf); console.log("wrote", OUT); });

// ---------- machine-readable mapping (same rows as Tables 2 to 4) ----------
const csvCell = (s) => `"${String(s).replace(/"/g, '""')}"`;
const csvRows = [["CTE", "CFR section", ...MAP_HEAD, "Evidence status"]];
for (const [cte, cfr, rows] of [["Receiving", "1.1345(a)", RECEIVING], ["Transformation", "1.1350(a)", TRANSFORMATION], ["Shipping", "1.1340(a)", SHIPPING]]) {
  for (const r of rows) csvRows.push([cte, cfr, ...r, "E0 (candidate)"]);
}
const CSV = path.join(__dirname, "FSMA204_KDE_SAP_Mapping.csv");
fs.writeFileSync(CSV, "\uFEFF" + csvRows.map((r) => r.map(csvCell).join(",")).join("\r\n") + "\r\n");
console.log("wrote", CSV);
