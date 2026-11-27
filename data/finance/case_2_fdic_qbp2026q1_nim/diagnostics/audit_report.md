# Local audit

- 81 quarters (2006 Q1 through 2026 Q1), six observed series, 486 source observations; no source observation is missing.
- 126 group-year records, 11 fields, two header rows; 9 actual merge ranges (3 parent headers and 6 row groups).
- 462 same-quarter YoY basis-point differences and 120 complete-year arithmetic means; 582 formulas, independent recalculation confirmed all results within 1e-9.
- 18 blank quarterly slots, 42 blank YoY slots and six blank annual means. 2006 has no previous-year values; 2026 has only Q1 in this source snapshot.
- Input retained byte-for-byte. Source trace and reverse mapping preserve full stored source precision.
- Gold and checkpoint pass; 21/21 regression assertions pass, including correct numeric literals, uncached supported formulas, decoration changes, and rejection of erroneous figures, units, merges and missing-slot substitutions.
- Discovery/Guided differ only by a source-structure locator block. No numeric answers or implementation steps in Guided.
- The main task is parallel, not a necessary dependency chain. Standalone OP1 diagnostic checked; no Oracle chain constructed.
- Source landing page verified; original upload used as data authority. Redistribution permission and repository-level full schema/catalog validation pending; no model trial and no GitHub upload.
