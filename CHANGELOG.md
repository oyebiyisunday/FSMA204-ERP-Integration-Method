# Changelog

## 1.1 — 17 December 2026
- Reframed as an integration guide. Removed the paper and manuscript framing, the section on the separate CoreTrace software demonstration, and the reference to an unpublished manuscript. The disclosure still names the author's software work and states that no product of the author's is described or evaluated.
- Corrected and extended the mappings: a normalization rule and check for every KDE; field types; an evidence-status scale (E0 to E3); product description with pack size and pack style (21 CFR 1.1310); plant addresses through ADRC/ADR2; bill-of-lading fields (MKPF-FRBNR, LIKP-BOLNR); S/4HANA notes.
- Added event-handling rules for reversals, returns, partial receipts, delivery batch splits, multi-lot batches, transfers between sites, repacking, relabeling, commingling, corrections and dates.
- Stated that intracompany shipments between street addresses are shipping and receiving events; added the 1.1345(b) record set and the 1.1350(b) note; cited 1.1455(f) and (g), the premise of the guide.
- Added checks for product description, TLC truncation, uniqueness across materials, reversals, batch splits and transfer pairs.
- Updated the compliance-status note (proposed extension, the H.R. 5371 directive, FDA's June 2026 work on lot-level flexibilities).
- Limitations now state that this version reports no results from live ERP data.
- The mapping is also provided as a CSV file. The build dependency is pinned, and the citation file is at the repository root.
- Author name given in full, with ORCID iD 0009-0000-1747-4710; contact email removed. Added `.zenodo.json` so the Zenodo archive is recorded as a technical note.

## 1.0 — 15 December 2026
- First public version.
