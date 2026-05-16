# Shopee PDF Label Extractor — Instructions

Extract **tracking number, sender, recipient name/address, and order number** from Shopee Flash Express shipping label PDFs into an Excel file.

---

## Setup (run once)

```bash
pip install pdfplumber openpyxl pandas
```

---

## How to Use

### 1. Put your PDF files in the `pdfs/` folder

```
mixpv/
├── pdfs/
│   ├── order1.pdf
│   ├── order2.pdf
│   └── ...
└── shopee_extractor.py
```

### 2. Run the script

```bash
# Process all PDFs in the pdfs/ folder (default)
python shopee_extractor.py

# Single file
python shopee_extractor.py myfile.pdf

# Specific folder
python shopee_extractor.py /path/to/folder/

# Custom output filename
python shopee_extractor.py pdfs/ -o results.xlsx
```

### 3. Open the output Excel file

The script saves **`shopee_orders.xlsx`** in the same directory with these columns:

| Column | Description | Example |
|---|---|---|
| `source_file` | PDF filename | `order1.pdf` |
| `tracking_number` | Flash Express tracking ID | `TH28108QNM3X4I` |
| `shopee_order_no` | Shopee order number | `260515F4FYAJ8J` |
| `sender_name` | ผู้ส่ง (FROM) name | `จ.ไทยสยาม อุตสาหกรรม` |
| `sender_address` | ผู้ส่ง full address | `109,109/1... สมุทรสาคร 74110` |
| `recipient_name` | ผู้รับ (TO) name | `พงษ์ศักดิ์ ราชวังเมือง` |
| `recipient_address` | ผู้รับ full address | `222, หมู่ที่ 2... บุรีรัมย์ 31130` |

---

## Requirements

- Python 3.8+
- PDFs must have **selectable text** (not scanned images)
  - If your PDFs are scanned/image-only, ask Claude to add OCR support

---

## Troubleshooting

**No data extracted?**
- Open the PDF and try selecting text with your cursor — if you can't select text, it's a scanned image and needs OCR
- Ask Claude: *"Add OCR support to shopee_extractor.py using pytesseract"*

**Missing fields (blank columns)?**
- Upload a sample PDF to Claude and say: *"Fix the extractor — this field is missing"*
- Claude can adjust the regex patterns to match your specific PDF layout

**Wrong data in a column?**
- Upload your PDF and say: *"The recipient name is being cut off / mixed with the address"*

---

## Adding Lazada Support

If you also have Lazada shipping labels, upload a sample PDF to Claude and say:
> *"Add Lazada label support to shopee_extractor.py"*

Claude will inspect the layout and add the matching patterns.
