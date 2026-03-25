
from __future__ import annotations
from io import BytesIO
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
from logic import line_type_from_line_no

RED_FILL = PatternFill(fill_type="solid", fgColor="FFC7CE")
RED_FONT = Font(color="9C0006", bold=False)
THIN = Side(style="thin", color="000000")

def _auto_width(ws, min_width=8, max_width=40, extra=2):
    from openpyxl.utils import get_column_letter
    for col in range(1, ws.max_column + 1):
        letter = get_column_letter(col)
        max_len = 0
        for row in range(1, ws.max_row + 1):
            val = ws.cell(row, col).value
            val = "" if val is None else str(val)
            for part in val.split("\n"):
                max_len = max(max_len, len(part))
        ws.column_dimensions[letter].width = min(max(max_len + extra, min_width), max_width)

def build_workbook_bytes(headers_df: pd.DataFrame, raw_lines_df: pd.DataFrame, review_df: pd.DataFrame) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)
    build_asn_sheet(wb.create_sheet("ASN No"), headers_df, raw_lines_df)
    build_header_sheet(wb.create_sheet("HEADER"), headers_df, review_df)
    build_lines_sheet(wb.create_sheet("LINES"), headers_df, review_df)
    bio = BytesIO()
    wb.save(bio)
    return bio.getvalue()

def build_asn_sheet(ws, headers_df: pd.DataFrame, raw_lines_df: pd.DataFrame):
    ws["A1"] = "ASN SCANER"
    ws.merge_cells("A1:K2")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A1"].font = Font(bold=True, size=16)
    ws["M1"], ws["M2"], ws["M3"], ws["M4"] = "Total ASN","CPT","OP","GP"
    total_asn = headers_df["ASN No"].nunique() if headers_df is not None and not headers_df.empty else 0
    cpt = op = gp = 0
    if raw_lines_df is not None and not raw_lines_df.empty:
        for asn, g in raw_lines_df.groupby("ASN No", sort=False):
            types = set(g["Line No"].fillna("").map(line_type_from_line_no).tolist())
            if "CPT" in types: cpt += 1
            if "OP" in types: op += 1
            if "GP" in types: gp += 1
    ws["N1"], ws["N2"], ws["N3"], ws["N4"] = total_asn, cpt, op, gp
    for cell in ["M1","M2","M3","M4","N1","N2","N3","N4"]:
        ws[cell].alignment = Alignment(horizontal="center", vertical="center")
        ws[cell].border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    row = 5
    if headers_df is not None and not headers_df.empty:
        by_asn = {a:g.sort_values("Seq") for a,g in raw_lines_df.groupby("ASN No", sort=False)} if raw_lines_df is not None and not raw_lines_df.empty else {}
        for _, h in headers_df.sort_values(["ASN No"]).iterrows():
            asn = h["ASN No"]
            ws.cell(row, 1).value = asn
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=11)
            ws.cell(row+1, 1).value = "DATE"; ws.cell(row+1, 2).value = h.get("ETA Date", "")
            ws.cell(row+2, 1).value = "TIME"; ws.cell(row+2, 2).value = h.get("ETA Time", "")
            headers = ["Seq","PO No","Item No","Rev","Quantity","Uom","Net Weight (KG)","Gross Weight (KG)","Packing Spec.","Lot/MI No./SO No./Invoice No","Line No"]
            for c, v in enumerate(headers, 1):
                ws.cell(row+3, c).value = v; ws.cell(row+3, c).font = Font(bold=True)
            rr = row + 4
            for _, line in by_asn.get(asn, pd.DataFrame()).iterrows():
                vals = [line.get(k) for k in headers]
                for c, v in enumerate(vals, 1):
                    ws.cell(rr, c).value = v
                rr += 1
            row = rr + 1
    _auto_width(ws)

def build_header_sheet(ws, headers_df: pd.DataFrame, review_df: pd.DataFrame):
    headers = ["No","ASN No","Batch","Sold To","Bill To","Ship To","Location","ETA","ETD","Line No"]
    for c, h in enumerate(headers, 1):
        ws.cell(1, c).value = h; ws.cell(1, c).font = Font(bold=True)
    line_map = review_df.groupby("ASN No", sort=False)["Line No"].first().to_dict() if review_df is not None and not review_df.empty else {}
    row = 2
    if headers_df is not None and not headers_df.empty:
        for i, (_, h) in enumerate(headers_df.sort_values(["ASN No"]).iterrows(), start=1):
            vals = [i, h["ASN No"], h["Batch"], h["Sold To"], h["Bill To"], h["Ship To"], h["Location"], h["ETA"], h["ETD"], line_map.get(h["ASN No"], "")]
            for c, v in enumerate(vals, 1): ws.cell(row, c).value = v
            row += 1
    _auto_width(ws)

def build_lines_sheet(ws, headers_df: pd.DataFrame, review_df: pd.DataFrame):
    row_cursor = 1
    if headers_df is None or headers_df.empty: return
    review_df = review_df.copy() if review_df is not None else pd.DataFrame()
    if not review_df.empty and "_Line Type" not in review_df.columns:
        review_df["_Line Type"] = review_df["Line No"].fillna("").map(line_type_from_line_no)
    type_totals = {"CPT":0,"OP":0,"GP":0}
    if not review_df.empty:
        for _, rr in review_df.iterrows():
            line_no = str(rr.get("Line No", "") or "").upper().strip()
            try: total = float(rr.get("Total Cartons") or 0)
            except Exception: total = 0
            if line_no.startswith("C2"): type_totals["CPT"] += total
            elif line_no.startswith("C1"): type_totals["OP"] += total
            elif line_no.startswith("GP") or "GP JOB" in line_no: type_totals["GP"] += total
    def pretty(v): return "" if not v else int(v) if abs(v-round(v))<1e-9 else round(v, 4)
    ws.merge_cells(start_row=1, start_column=12, end_row=1, end_column=13)
    ws.cell(1, 12).value = "Total Cartons"
    ws.cell(1, 12).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(1, 12).fill = PatternFill(fill_type="solid", fgColor="1F1F1F")
    ws.cell(1, 12).font = Font(color="FFFFFF", bold=True)
    for c in (12,13): ws.cell(1,c).border = Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
    summary_rows = [("CPT",type_totals["CPT"],"9DC3E6"),("OP",type_totals["OP"],"CCC0DA"),("GP",type_totals["GP"],"F4B183"),("TOTAL",sum(type_totals.values()),"D9EAD3")]
    for i, (label, value, fill) in enumerate(summary_rows, start=2):
        ws.cell(i,12).value = label; ws.cell(i,13).value = pretty(value)
        for c in (12,13):
            ws.cell(i,c).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(i,c).fill = PatternFill(fill_type="solid", fgColor=fill)
            ws.cell(i,c).border = Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
    for _, h in headers_df.sort_values(["ASN No"]).iterrows():
        asn = h["ASN No"]
        rows = review_df[review_df["ASN No"] == asn].copy() if not review_df.empty else pd.DataFrame()
        ws.merge_cells(start_row=row_cursor, start_column=1, end_row=row_cursor, end_column=10)
        ws.cell(row_cursor,1).value = asn
        ws.cell(row_cursor+1,1).value = "ETA"; ws.cell(row_cursor+1,2).value = h.get("ETA","")
        headers = ["No","Item No","Rev","Quantity","Packing Size","Full Cartons","Loose Qty","Total Cartons","Line No","Note"]
        for c, v in enumerate(headers, 1):
            ws.cell(row_cursor+3,c).value = v; ws.cell(row_cursor+3,c).font = Font(bold=True)
        rr = row_cursor + 4
        for j, row in enumerate(rows.to_dict("records"), start=1):
            vals = [j,row.get("Item No"),row.get("Rev"),row.get("Quantity"),row.get("Packing Size"),row.get("Full Cartons"),row.get("Loose Qty"),row.get("Total Cartons"),row.get("Line No"),row.get("Note")]
            for c, v in enumerate(vals,1):
                ws.cell(rr,c).value = v; ws.cell(rr,c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if str(row.get("Note","")) == "No Packing":
                ws.cell(rr,10).fill = RED_FILL; ws.cell(rr,10).font = RED_FONT
            elif str(row.get("Note","")) == "Packing Conflict":
                ws.cell(rr,10).fill = PatternFill(fill_type="solid", fgColor="FFF2CC")
            rr += 1
        row_cursor = rr + 1
    _auto_width(ws)
