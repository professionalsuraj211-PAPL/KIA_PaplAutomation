---
name: cn-exporter
description: >
  Converts ERP (TOS / Trips) Excel data into CN (Consignment Note) format
  using predefined business rules and mappings. Output is aligned with
  "C:\Users\choud\KIA1\KIA_PaplAutomation\CN Bulk Upload Template (1).xlsx"
  structure. Full dataset overwrites the template file directly.
---

# CN Exporter (ERP → CN Template)

## 1. Field Mapping
- TOS No → Cn No (suffix logic for dealer changes)
- Cn Type → "Billed" (fixed)
- TOS Date → Cn Date
- Invoice Date → MM Invoice Date
- Invoice No → MM Invoice No
- Model → MM Material
- VIN → MM Chassis No
- Dealer Name → Consignee
- Actual Plate No → Vehicle No (if blank → Plate No)
- Consignor → "Glovis India Anantapur Private Limited"
- Origin → "Penukonda"
- Office List → "Anantapur"
- Billing Office List → "Anantapur"
- Rate Chart → "Kia Rate Chart"
- Load Type → "Kia Fixed"
- Rate → 1
- MM Actual Weight → 1
- Freight → 1
- Other Charges → blank
- Actual Route → Origin → City → Consignor
- Charged Route → Origin → City → Consignor

## 2. Execution
Run the Python script `cn_export.py` located in:
`C:\Users\choud\KIA1\KIA_PaplAutomation`

### Example usage
```bash
python cn_export.py "TOS_Inquiry_for_Vendor_20260321133626.xlsx"