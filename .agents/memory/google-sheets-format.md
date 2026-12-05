---
name: Google Sheets format support
description: The connected Sheets API cannot edit Drive-hosted Excel/Office files directly.
---

The Google Sheets connector rejects Office-format workbooks with a “document must not be an Office file” error. Cash Log app operations require a native Google spreadsheet; an Office source must remain unchanged while a native workbook is created or the user provides a Google Sheets link.

**Why:** Google Sheets API returned `FAILED_PRECONDITION` for the provided Drive-hosted XLSX link.

**How to apply:** Before linking a spreadsheet URL, verify it is a native Google Sheet. If not, do not overwrite or edit the Office file; create a native workbook or ask for a native Sheets URL.
