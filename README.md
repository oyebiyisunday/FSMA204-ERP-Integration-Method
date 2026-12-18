# Mapping ERP Data to FSMA 204 Traceability Events

[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.25363946.svg)](https://doi.org/10.5281/zenodo.25363946)

A vendor-neutral method for producing FDA Food Traceability Rule records (FSMA Section 204; 21 CFR Part 1, Subpart S) from the ERP/SAP systems a food plant already runs, by Sunday Michael Oyebiyi. Version 1.1.

**Read the guide:** [FSMA204_ERP_SAP_Field_Mapping_Method_v1.1.pdf](FSMA204_ERP_SAP_Field_Mapping_Method/FSMA204_ERP_SAP_Field_Mapping_Method_v1.1.pdf)

For the receiving, transformation and shipping events, the guide maps each Key Data Element to a candidate ERP/SAP source field, a normalization rule and check, and an evidence status. It gives rules for reversals, returns, batch splits, internal transfers and repacking, lists common data gaps with practical fixes, gives data-quality checks and a layout for the electronic sortable spreadsheet, and walks through a fully synthetic example. It is written for food-plant quality, IT and operations staff, and it does not require any particular software.

## Contents

- [`FSMA204_ERP_SAP_Field_Mapping_Method/`](FSMA204_ERP_SAP_Field_Mapping_Method/): the integration guide (PDF and Word), the mapping as a CSV file, and the script that builds them.
- [`CHANGELOG.md`](CHANGELOG.md): what changed in each version.
- [`data/`](data/): archived copies of the FDA sources the guide cites, with their original URLs and dates.

## How to cite

Oyebiyi, S. M. (2026). *Mapping ERP Data to FSMA 204 Traceability Events: A Vendor-Neutral Method with Illustrative SAP Field Mappings* (Version 1.1) [Technical note]. Zenodo. https://doi.org/10.5281/zenodo.25363946

Version 1.1 is archived on Zenodo under DOI [10.5281/zenodo.25363946](https://doi.org/10.5281/zenodo.25363946). To cite all versions, use [10.5281/zenodo.25363945](https://doi.org/10.5281/zenodo.25363945), which always resolves to the latest. See also [`CITATION.cff`](CITATION.cff).

## Notice

This guide is not legal advice, FDA guidance, or a finding that any firm complies with the rule. The SAP tables and fields are illustrative candidates that each firm must confirm against its own system. All company names, products, lot codes and quantities in the examples are fictional or synthetic. SAP, SAP ECC and SAP S/4HANA are trademarks of SAP SE, named only as examples.

## License

CC BY 4.0 for the author's work. The government documents in `data/` are in the public domain. See [`LICENSE.md`](LICENSE.md).
