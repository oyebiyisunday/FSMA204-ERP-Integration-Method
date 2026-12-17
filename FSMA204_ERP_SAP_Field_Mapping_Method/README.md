# Mapping ERP Data to FSMA 204 Traceability Events

*A vendor-neutral integration guide with illustrative SAP field mappings*, by Sunday Michael Oyebiyi. Version 1.1.

For each Critical Tracking Event a manufacturer commonly performs (receiving, 21 CFR 1.1345; transformation, 1.1350; shipping, 1.1340), the guide maps each Key Data Element to:

- a candidate source field in the ERP, with its field type (standard, configuration-dependent or custom);
- a normalization rule and check;
- an evidence status (E0 candidate to E3 tested). Every mapping in the guide starts at E0; each firm records its own status.

It also gives rules for reversals, returns, batch splits, internal transfers and repacking, lists common gaps with their fixes, gives data-quality checks, shows how to assemble the electronic sortable spreadsheet that § 1.1455(c)(3) calls for, and includes a fully synthetic worked example.

The method does not require any particular product. The SAP tables and fields are illustrative candidates and have not been validated against a live SAP system; each firm must confirm them against its own release and configuration.

## Files

| File | Role |
| --- | --- |
| `FSMA204_ERP_SAP_Field_Mapping_Method_v1.1.pdf` | The integration guide (PDF, fonts embedded) |
| `FSMA204_ERP_SAP_Field_Mapping_Method_v1.1.docx` | The same guide as an editable Word file |
| `FSMA204_KDE_SAP_Mapping.csv` | The mapping in Tables 2 to 4 as a CSV file (UTF-8) |
| `build_guide.js` | Script that generates the Word file and the CSV |
| `package.json`, `package-lock.json` | Pinned build dependency (`docx` 9.17.0) |

The citation file, `CITATION.cff`, is at the repository root.

## Building

Requires Node.js 18 or later (built with Node.js 24). From this folder:

```bash
npm ci
node build_guide.js
```

Then export the Word file to PDF, either in Microsoft Word (File → Save As → PDF, as used for version 1.1; tick "PDF/A compliant" under Options for an archival PDF/A file) or with LibreOffice as PDF/A-2:

```bash
soffice --headless --convert-to 'pdf:writer_pdf_Export:{"SelectPdfVersion":{"type":"long","value":"2"}}' FSMA204_ERP_SAP_Field_Mapping_Method_v1.1.docx
```

The script overwrites the Word file and the CSV in this folder. The text of the rebuilt files is identical; file timestamps differ.

This is not legal advice, FDA guidance or a compliance certification. SAP, SAP ECC and SAP S/4HANA are trademarks of SAP SE, named only as examples.
