---
name: Cash summary calculations
description: The intended calculation for cash, sales, and shortage totals in the cash log.
---

Daily counted cash includes every physical foreign-currency amount converted to Birr, plus Birr cash. Total sales also includes USD POS converted to Birr, Birr POS, and mobile banking. Shortage/over is total sales minus the Z-report.

The supplied workbook's summary formula omitted Pound, CAD, Dirham, and Rial conversions even though the detailed log converts those currencies. The app intentionally includes them so summary totals reconcile with the detailed log.

**Why:** Repeating the workbook's omission would make daily totals inconsistent with the recorded currency counts.

**How to apply:** Keep these definitions consistent across Google Sheets formulas, summaries, exports, and any financial validation.
