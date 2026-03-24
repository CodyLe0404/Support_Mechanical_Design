import pandas as pd
import re
from openpyxl import load_workbook


DENSITY = 7.85


# ---------------------------
# UTIL FUNCTIONS
# ---------------------------
def find_header_row(ws, keyword="STEEL TYPE"):
    for row in range(ws.max_row, 0, -1):
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row=row, column=col).value
            if isinstance(val, str) and val.strip().upper() == keyword:
                return row
    raise ValueError("Header row not found")


def extract_headers(ws, header_row, start_col=3):
    headers = []
    col = start_col

    while col <= ws.max_column:
        val = ws.cell(row=header_row, column=col).value
        if val:
            headers.append((col, str(val).strip()))

            # skip empty columns
            col += 1
            while col <= ws.max_column and ws.cell(row=header_row, column=col).value is None:
                col += 1
        else:
            col += 1

    return headers


def extract_reference(ws, ref_row=8, start_col=12):
    ref_data = {}
    col = start_col

    while True:
        val = ws.cell(row=ref_row, column=col).value
        if val is None:
            break
        ref_data[col] = val
        col += 1

    return ref_data


def parse_header(header):
    if ":" not in header:
        return None

    key, no = header.split(":")
    key = key.strip()
    no = no.strip()

    nums = [float(x) for x in re.findall(r"\d+\.?\d*", no)]

    return key, nums, header


def is_match(G, H, parsed):
    key, nums, _ = parsed

    if G != key:
        return False

    if len(nums) == 1:
        return H == nums[0]
    else:
        return min(nums) <= H <= max(nums)


# ---------------------------
# MAIN PROCESS
# ---------------------------
def process_excel(file_path):
    wb = load_workbook(file_path, data_only=True)
    ws = wb.active

    header_row = find_header_row(ws)
    headers = extract_headers(ws, header_row)
    ref_data = extract_reference(ws)

    parsed_headers = [parse_header(h) for _, h in headers if parse_header(h)]

    all_result = []

    for col_ref, ref_name in ref_data.items():
        results = {}

        row = 10
        while ws[f"B{row}"].value is not None:
            G = ws[f"G{row}"].value
            H = ws[f"H{row}"].value
            I = ws[f"I{row}"].value
            J = ws[f"J{row}"].value
            T = ws.cell(row=row, column=col_ref).value

            if None in (G, H, I, J, T):
                row += 1
                continue

            temp = T * H * I * J * DENSITY / 1_000_000

            for parsed in parsed_headers:
                if is_match(G, H, parsed):
                    _, _, header_key = parsed
                    results[header_key] = results.get(header_key, 0) + temp

            row += 1

        all_result.append((ref_name, results))

    return all_result, headers


def format_output(all_result, headers):
    rows = []

    for ref_name, results in all_result:
        row_dict = {"MATERIAL": ref_name}

        for _, header in headers:
            if ":" not in str(header):
                continue
            row_dict[header] = results.get(header, 0)

        rows.append(row_dict)

    df = pd.DataFrame(rows)

    df_t = df.set_index("MATERIAL").T
    df_t.index.name = "STEEL TYPE"

    return df_t.reset_index()