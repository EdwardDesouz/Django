import pandas as pd
import re
from decimal import Decimal, ROUND_HALF_UP
from django.shortcuts import render
from django.http import HttpResponse
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side


def extract_excel_data(request):
    if request.method == "POST" and request.FILES.get("excel_file"):
        excel_file = request.FILES["excel_file"]

        # =========================
        # STEP 1: READ RAW FILE
        # =========================
        raw_df = pd.read_excel(excel_file, header=None, dtype=str)

        # =========================
        # STEP 2: EXTRACT HEADER TEXT
        # =========================
        full_text = " ".join(raw_df.fillna("").astype(str).values.flatten())

        def extract(pattern):
            match = re.search(pattern, full_text, re.IGNORECASE)
            return match.group(1).strip() if match else ""

        date_val = extract(r'DATE\s*[:\-]?\s*(\d{2}/\d{2}/\d{4})')
        inv_number = extract(r'INV\.?\s*NUMBER\s*[:\-]?\s*([A-Z0-9\-]+)')
        currency_val = extract(r'CURRENCY\s*[:\-]?\s*([A-Z]+)')
        eta_val = extract(r'ETA\s*[:\-]?\s*(\d{2}/\d{2}/\d{4})')
        approved_by = extract(r'APPROVED\s*BY\s*[:\-]?\s*([A-Z]+)')
        remarks = extract(r'INTERNAL\s*REMARKS\s*[:\-]?\s*(.+)')

        # =========================
        # STEP 3: FIND HEADER ROW
        # =========================
        header_row_index = None
        for i, row in raw_df.iterrows():
            row_text = " ".join([str(x) for x in row.values if pd.notna(x)]).upper()
            if re.search(r'ITEM', row_text) and re.search(r'QTY|QUANTITY', row_text):
                header_row_index = i
                break

        if header_row_index is None:
            return HttpResponse("Header not found")

        # =========================
        # STEP 4: READ WITH HEADER
        # =========================
        df = pd.read_excel(excel_file, header=header_row_index, dtype=str)

        # =========================
        # STEP 5: CLEAN COLUMN NAMES
        # =========================
        df.columns = [
            re.sub(r'\s+', ' ', str(col).replace('\n', ' ').strip().upper())
            for col in df.columns
        ]

        # =========================
        # STEP 6: COLUMN MAPPING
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

        # =========================
        # STEP 7: KEEP REQUIRED COLS
        # =========================
        required_cols = [
            "ITEM CATEGORY", "COO", "UOM", "QTY",
            "NET WEIGHT", "GROSS WEIGHT", "M3",
            "AMOUNT", "HS CODE"
        ]
        df = df[[col for col in required_cols if col in df.columns]]

        # =========================
        # STEP 8: CLEAN DATA
        # =========================
        df = df.dropna(how="all")
        df = df[df["ITEM CATEGORY"].notna()]
        df = df[~df["ITEM CATEGORY"].str.contains(
            r'LEGAL|REMARK|RECEIVING|SIGNATURE|COMPUTER GENERATED|TOTAL',
            case=False,
            na=False
        )]
        df = df[df["QTY"].notna()]

        # =========================
        # STEP 9: CONVERT NUMERIC
        # =========================
        numeric_cols = ["QTY", "NET WEIGHT", "GROSS WEIGHT", "M3", "AMOUNT"]
        for col in numeric_cols:
            df[col] = pd.to_numeric(df[col], errors="coerce")

        # =========================
        # STEP 10: GROUP
        # =========================
        group_cols = ["ITEM CATEGORY", "COO", "UOM", "HS CODE"]
        df_grouped = df.groupby(group_cols, dropna=False).agg({
            "QTY": "sum",
            "NET WEIGHT": "sum",
            "GROSS WEIGHT": "sum",
            "M3": "sum",
            "AMOUNT": "sum"
        }).reset_index()

        # =========================
        # STEP 11: ROUNDING
        # =========================
        def round_decimal(value, digits):
            if pd.isna(value):
                return value
            return float(Decimal(str(value)).quantize(
                Decimal("1." + "0" * digits), rounding=ROUND_HALF_UP))

        df_grouped["QTY"] = df_grouped["QTY"].astype(int)
        df_grouped["NET WEIGHT"] = df_grouped["NET WEIGHT"].apply(lambda x: round_decimal(x, 2))
        df_grouped["GROSS WEIGHT"] = df_grouped["GROSS WEIGHT"].apply(lambda x: round_decimal(x, 4))
        df_grouped["M3"] = df_grouped["M3"].apply(lambda x: round_decimal(x, 3))
        df_grouped["AMOUNT"] = df_grouped["AMOUNT"].apply(lambda x: round_decimal(x, 2))

        # =========================
        # STEP 12: TOTAL ROW
        # =========================
        total_row = {col: "" for col in df_grouped.columns}
        total_row["ITEM CATEGORY"] = "TOTAL:"
        total_row["QTY"] = int(df_grouped["QTY"].sum())
        total_row["NET WEIGHT"] = round_decimal(df_grouped["NET WEIGHT"].sum(), 2)
        total_row["GROSS WEIGHT"] = round_decimal(df_grouped["GROSS WEIGHT"].sum(), 2)
        total_row["M3"] = round_decimal(df_grouped["M3"].sum(), 2)
        total_row["AMOUNT"] = round_decimal(df_grouped["AMOUNT"].sum(), 2)

        df_final = pd.concat([df_grouped, pd.DataFrame([total_row])], ignore_index=True)

        # =========================
        # STEP 13: ENSURE HS CODE LAST
        # =========================
        cols = list(df_final.columns)
        if "HS CODE" in cols:
            cols.remove("HS CODE")
            cols.append("HS CODE")
        df_final = df_final[cols]

        # =========================
        # STEP 14: EXPORT TO EXCEL
        # =========================
        wb = Workbook()
        ws = wb.active

        # HEADER STARTS FROM ROW 5
        ws["A5"] = "DATE"
        ws["B5"] = date_val
        ws["C5"] = "ETA"
        ws["D5"] = eta_val

        ws["A6"] = "INV NUMBER"
        ws["B6"] = inv_number
        ws["C6"] = "Approved By"
        ws["D6"] = approved_by

        ws["A7"] = "CURRENCY"
        ws["B7"] = currency_val
        ws["C7"] = "Internal Remarks"
        ws["D7"] = remarks

        start_row = 8

        # TABLE HEADER
        for col_idx, col_name in enumerate(df_final.columns, start=1):
            ws.cell(row=start_row, column=col_idx, value=col_name)

        # TABLE DATA
        for row_idx, row in enumerate(df_final.values, start=start_row + 1):
            for col_idx, value in enumerate(row, start=1):
                ws.cell(row=row_idx, column=col_idx, value=value)

        # =========================
        # STYLING
        # =========================
        header_font = Font(bold=True)
        align = Alignment(horizontal="center", vertical="center")

        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=start_row, column=col)
            cell.font = header_font
            cell.alignment = align

        # TOTAL ROW STYLE (ONLY REQUIRED COLUMNS)
        yellow_fill = PatternFill(start_color="FFFFFF00", end_color="FFFFFF00", fill_type="solid")
        bold_font = Font(bold=True)

        total_row_index = ws.max_row
        col_index_map = {col_name: idx+1 for idx, col_name in enumerate(df_final.columns)}

        target_columns = ["QTY", "NET WEIGHT", "GROSS WEIGHT", "M3", "AMOUNT"]

        for col_name in target_columns:
            if col_name in col_index_map:
                col_idx = col_index_map[col_name]
                cell = ws.cell(row=total_row_index, column=col_idx)
                cell.fill = yellow_fill
                cell.font = bold_font

        ws.cell(row=total_row_index, column=1).font = bold_font

        # BORDERS
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

        for row in ws.iter_rows(min_row=start_row, max_row=ws.max_row,
                                min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.border = thin_border

        # AUTO WIDTH
        for col in ws.columns:
            max_length = 0
            col_letter = col[0].column_letter
            for cell in col:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = max_length + 2

        # =========================
        # RESPONSE
        # =========================
        response = HttpResponse(
            content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        response["Content-Disposition"] = 'attachment; filename="processed.xlsx"'

        wb.save(response)
        return response

    return render(request, "index.html")