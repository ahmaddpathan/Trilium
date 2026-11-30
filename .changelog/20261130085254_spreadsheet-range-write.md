---
type: improvement
area: LLM
---

External assistants can write values into a range of cells of a spreadsheet note with `set_spreadsheet_range`, which keeps the cells' formatting and refuses the write if the spreadsheet changed since it was read.
