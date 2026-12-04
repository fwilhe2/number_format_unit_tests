import openpyxl
import pandas as pd

test_cases = [
    ("TC-01", "Numeric + EN format", 1234.56, "#,##0.00", "en", "1,234.56", "1.234,56", "Float with EN format"),
    ("TC-02", "Numeric + DE format", 1234.56, "#.##0,00", "de", "1,234.56", "1.234,56", "Float with DE format"),
    ("TC-03", "Numeric + 4 decimals", 1234.56789, "0.0000", "en", "1234.5679", "1234,5679", "4 decimal places"),
    ("TC-04", "Integer as float", 1000.0, "#,##0", "en", "1,000", "1.000", "Thousands separator only"),
    ("TC-05", "Negative accounting", -9876.54, "#,##0.00;(#,##0.00);\"-\"", "en", "(9,876.54)", "(9.876,54)", "Parentheses for negative"),
    ("TC-06", "Zero dash format", 0, "#,##0.00;(#,##0.00);\"-\"", "en", "-", "-", "Dash for zero"),
    ("TC-07", "Text: EN dot decimal", "1234.56", "@", "en", "1234.56", "1234.56", "String without apostrophe"),
    ("TC-08", "Text: DE comma decimal", "1234,56", "@", "de", "1234,56", "1234,56", "String without apostrophe"),
    ("TC-09", "Text: DE thousands + comma", "1.234,56", "@", "de", "1.234,56", "1.234,56", "String without apostrophe"),
    ("TC-10", "Text: EN thousands + dot", "1,234.56", "@", "en", "1,234.56", "1,234.56", "String without apostrophe"),
    ("TC-11", "Text: Leading zeros", "00789", "@", "en", "00789", "00789", "Preserve leading zeros"),
    ("TC-12", "Text: Whitespace padded", " 42.50 ", "@", "en", " 42.50 ", " 42.50 ", "Preserve spaces as text"),
    ("TC-13", "Numeric + DE currency", 49.95, "#,##0.00 \"€\"", "de", "49.95 €", "49,95 €", "Euro suffix format"),
    ("TC-14", "Numeric + US currency", 49.95, "$#,##0.00", "en", "$49.95", "$49,95", "Dollar prefix format"),
    ("TC-15", "Percentage as decimal", 0.19, "0.0%", "en", "19.0%", "19,0%", "Percentage display"),
    ("TC-16", "Scientific notation", 0.0000123, "0.00E+00", "en", "1.23E-05", "1,23E-05", "Scientific format"),
    ("TC-17", "Locale tag de", 12345.67, "#,##0.00", "de", "12,345.67", "12.345,67", "Base locale de"),
    ("TC-18", "Locale tag en", 12345.67, "#,##0.00", "en", "12,345.67", "12,345.67", "Base locale en"),
]

headers = [
    "case_id", "category", "raw_value", "number_format",
    "target_locale", "expected_en", "expected_de", "notes"
]

# 1. Generate XLSX with explicit cell types and number_format codes
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "UnitTests"
ws.append(headers)

for row_idx, tc in enumerate(test_cases, start=2):
    case_id, category, raw_val, num_fmt, locale, exp_en, exp_de, notes = tc
    ws.cell(row=row_idx, column=1, value=case_id)
    ws.cell(row=row_idx, column=2, value=category)

    val_cell = ws.cell(row=row_idx, column=3, value=raw_val)
    val_cell.number_format = num_fmt

    fmt_cell = ws.cell(row=row_idx, column=4, value=num_fmt)
    fmt_cell.number_format = "@"

    ws.cell(row=row_idx, column=5, value=locale)
    ws.cell(row=row_idx, column=6, value=exp_en).number_format = "@"
    ws.cell(row=row_idx, column=7, value=exp_de).number_format = "@"
    ws.cell(row=row_idx, column=8, value=notes)

wb.save("number_format_unit_tests.xlsx")

# 2. Generate ODS via pandas + odfpy
df = pd.DataFrame(test_cases, columns=headers)
with pd.ExcelWriter("number_format_unit_tests.ods", engine="odf") as writer:
    df.to_excel(writer, sheet_name="UnitTests", index=False)