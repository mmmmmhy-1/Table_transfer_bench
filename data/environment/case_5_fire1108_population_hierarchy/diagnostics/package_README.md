# Population Hierarchical Reconstruction

Source: FIRE1108.xlsx, Data - population worksheet, Census 2011 and 2021. Publication date in workbook: 25 November 2026. Only this worksheet supplies data. NWFC equals the sum of Greater Manchester, Lancashire, Cumbria and Cheshire independently for both years and statuses (verified against source).

Input 180 × 7; gold 53 × 12 (data rows); 44 non-overlapping area records, 5 subgroup subtotals, 2 metro subtotals, 1 grand total, 1 NWFC reference. OP1 Reshape, OP2 Derive Column, OP3 Derived Record Generation, OP7 Header Transformation. Intermediate counts are a diagnostic checkpoint (53 × 8). OP1 and OP3 can commute; OP2 depends on the corresponding counts; OP7 is a structural placement constraint. Local rates and summary counts can be calculated independently; pooled rates require pooled counts. Evaluate exact labels/counts, merged spans, and numeric rates at two-decimal percent display precision. Static gold; no formula requirement.
