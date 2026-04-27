import pandas as pd
import re
from django.shortcuts import render
from django.http import HttpResponse
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

def extract_excel_data(request):
    if request.method == "POST" and request.FILES.get("excel_file"):
        excel_file = request.FILES["excel_file"]
        # =========================
        # READ RAW FILE
        # =========================
        raw_df = pd.read_excel(excel_file, header=None, dtype=str)
        # =========================
        # EXTRACT HEADER VALUES
        # =========================
        full_text = " ".join(raw_df.fillna("").astype(str).values.flatten())

        def extract(pattern):
            match = re.search(pattern, full_text, re.IGNORECASE)
            return match.group(1).strip() if match else ""
        # =========================
        # REGEX PATTERNS FOR DATE, INV NUMBER, CURRENCY, ETA, APPROVED BY, INTERNAL REMARKS
        # =========================
        date_val = extract(r'DATE\s*[:\-]?\s*(\d{2}/\d{2}/\d{4})')
        # inv_number = extract(r'INV\.?\s*NUMBER\s*[:\-]?\s*([A-Z0-9\-]+)')
        inv_number = extract(r'INV\.?\s*NUMBER\s*[:\-]?\s*([^\n\r]+)')
        # inv_number = extract(r'INV\.?\s*NUMBER\s*[:\-]?\s*(.+?)(?:DATE|CURRENCY|ETA|$)')
        currency_val = extract(r'CURRENCY\s*[:\-]?\s*([A-Z]+)')
        eta_val = extract(r'ETA\s*[:\-]?\s*(\d{2}/\d{2}/\d{4})')
        approved_by = extract(r'APPROVED\s*BY\s*[:\-]?\s*([A-Z\s\.]+)')
        remarks = extract(r'INTERNAL\s*REMARKS\s*[:\-]?\s*([A-Z0-9\s\-\.,]*)')

        # =========================
        # FIND HEADER ROW USING KEY WORD ITEM, QTY, WEIGHT
        # =========================
        header_row_index = None

        for i, row in raw_df.iterrows():
            row_text = " ".join([str(x) for x in row.values if pd.notna(x)]).upper()

            if all(keyword in row_text for keyword in ["ITEM", "QTY", "WEIGHT"]):
                header_row_index = i
                break

        if header_row_index is None:
            return HttpResponse("Header not found")

        df = pd.read_excel(excel_file, header=header_row_index, dtype=str)

        # =========================
        # CLEAN COLUMN NAMES
        # =========================
        df.columns = [
            re.sub(r'\s+', ' ', str(col).replace('\n', ' ').strip().upper())
            for col in df.columns
        ]

        # =========================
        # COLUMN MAPPING
        # =========================
        column_map = {}

        for col in df.columns:
            if re.search(r'ITEM.*CATEGORY', col):
                column_map[col] = "ITEM CATEGORY"
            elif re.search(r'\bCOO\b', col):
                column_map[col] = "COO"
            elif re.search(r'\bUOM\b', col):
                column_map[col] = "UOM"
            elif re.search(r'QTY|QUANTITY', col):
                column_map[col] = "QTY"
            elif re.search(r'NET.*WEIGHT', col):
                column_map[col] = "NET WEIGHT"
            elif re.search(r'GROSS.*WEIGHT', col):
                column_map[col] = "GROSS WEIGHT"
            elif re.search(r'\bM3\b', col):
                column_map[col] = "M3"
            elif re.search(r'AMOUNT', col):
                column_map[col] = "AMOUNT"
            elif re.search(r'HS.*CODE', col):
                column_map[col] = "HS CODE"

        df = df.rename(columns=column_map)

        required_cols = [
            "ITEM CATEGORY", "COO", "UOM", "QTY",
            "NET WEIGHT", "GROSS WEIGHT", "M3",
            "AMOUNT", "HS CODE"
        ]

        df = df[[col for col in required_cols if col in df.columns]]

        # =========================
        # CLEAN DATA
        # =========================
        df = df.dropna(how="all")
        df = df[df["ITEM CATEGORY"].notna()]
        df = df[df["QTY"].notna()]
        df = df[~df["ITEM CATEGORY"].str.contains("TOTAL", case=False, na=False)]

        # Fix text issues
        df["ITEM CATEGORY"] = df["ITEM CATEGORY"].str.strip()

        # =========================
        # CONVERT NUMERIC
        # =========================
        numeric_cols = ["QTY", "NET WEIGHT", "GROSS WEIGHT", "M3", "AMOUNT"]

        for col in numeric_cols:
            df[col] = pd.to_numeric(df[col], errors="coerce")

        # =========================
        # ADD TOTAL ROW
        # =========================
        total_row = {col: "" for col in df.columns}
        total_row["ITEM CATEGORY"] = "TOTAL:"

        for col in numeric_cols:
            total_row[col] = round(df[col].sum(), 3)

        df = pd.concat([df, pd.DataFrame([total_row])], ignore_index=True)

        # Move HS CODE to last
        cols = list(df.columns)
        if "HS CODE" in cols:
            cols.remove("HS CODE")
            cols.append("HS CODE")
        df = df[cols]

        # =========================
        # EXPORT TO EXCEL
        # =========================
        wb = Workbook()
        ws = wb.active

        # =========================
        # FORCE ROW 4 FILL AS EMPTY STRING ROW USING SPACE UNICODE
        # =========================
        for col_idx in range(1, len(df.columns) + 1):
            ws.cell(row=4, column=col_idx, value="\u200B")

        # =========================
        # METADATA (Row 5–7)
        # =========================
        ws["A5"] = "DATE"
        ws["B5"] = date_val
        ws["C5"] = "ETA"
        ws["D5"] = date_val

        ws["A6"] = "INV NUMBER"
        ws["B6"] = inv_number.strip()
        ws["C6"] = "Approved By"
        ws["D6"] = ""

        ws["A7"] = "CURRENCY"
        ws["B7"] = currency_val
        ws["C7"] = "Internal Remarks"
        ws["D7"] = ""

        # Metadata style (normal)
        for row in range(5, 8):
            for col in range(1, 5):
                ws.cell(row=row, column=col).font = Font(size=10)

        # =========================
        # TABLE START (Row 8)
        # =========================
        start_row = 8

        header_font = Font(bold=True, size=10)
        header_fill = PatternFill(start_color="FFD9D9D9", fill_type="solid")

        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=start_row, column=col_idx, value=col_name)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")

        # DATA
        for row_idx, row in enumerate(df.values, start=start_row + 1):
            for col_idx, value in enumerate(row, start=1):
                ws.cell(row=row_idx, column=col_idx, value=value)

        # NUMBER FORMAT
        format_map = {
            "QTY": "0",
            "NET WEIGHT": "0.00",
            "GROSS WEIGHT": "0.00",
            "M3": "0.000",
            "AMOUNT": "0.00"
        }

        for col_idx, col_name in enumerate(df.columns, start=1):
            if col_name in format_map:
                for row in range(start_row + 1, ws.max_row + 1):
                    cell = ws.cell(row=row, column=col_idx)
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = format_map[col_name]
                        cell.alignment = Alignment(horizontal="right")

        # TOTAL STYLE
        total_row_index = ws.max_row
        yellow_fill = PatternFill(start_color="FFFFFF00", fill_type="solid")

        col_index_map = {col_name: idx+1 for idx, col_name in enumerate(df.columns)}

        for col_name in numeric_cols:
            if col_name in col_index_map:
                col_idx = col_index_map[col_name]
                cell = ws.cell(row=total_row_index, column=col_idx)
                cell.fill = yellow_fill
                cell.font = Font(bold=True)
        ws.cell(row=total_row_index, column=1).font = Font(bold=True)
        # BORDERS (table only)
        thin = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        for row in ws.iter_rows(min_row=start_row, max_row=ws.max_row,
                                min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.border = thin
                current_bold = cell.font.bold
                cell.font = Font(name="Arial", size=8, bold=current_bold)
        # AUTO WIDTH
        for col in ws.columns:
            max_length = 0
            col_letter = col[0].column_letter
            for cell in col:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = max_length + 2
        # =========================
        # DOWNLOAD RESPONSE
        # =========================
        original_name = excel_file.name.rsplit('.', 1)[0]
        new_filename = f"{original_name}_processed.xlsx"
        response = HttpResponse(
            content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        response["Content-Disposition"] = f'attachment; filename="{new_filename}"'
        wb.save(response)
        return response
    return render(request, "index.html")