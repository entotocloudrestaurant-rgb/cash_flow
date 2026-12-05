---
name: Cash sheet formulas
description: How to keep derived cash values correct across the app and Google Sheets.
---

Recalculate converted amounts and totals from the entry quantities and current exchange rates instead of trusting cached formula output from Google Sheets. When writing formulas to a newly appended row, use explicit A1 references for that row.

**Why:** Formula-driven totals in the live log displayed zero despite nonzero currency conversions and payment amounts.

**How to apply:** Keep the app’s derived values and spreadsheet formulas aligned, and make sure zero inputs remain valid while nonzero inputs always produce rate-based totals.
