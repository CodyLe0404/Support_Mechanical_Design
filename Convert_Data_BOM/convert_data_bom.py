import pandas as pd
import re
from openpyxl import load_workbook

file_path = r"C:\Workplace\Task\Support\Mechanical\Convert_Data_BOM\PARTLIST_L264A054_DB_11 Pnl (Frame Only)_VinhNT_20260314 (1).xlsx"

# Load workbook
wb = load_workbook(file_path, data_only=True)
ws = wb.active

# ---------------------------
# 1. FIND HEADER ROW (from bottom)
# ---------------------------
header_row = None

for row in range(ws.max_row, 0, -1):
    for col in range(1, ws.max_column + 1):
        cell_value = ws.cell(row=row, column=col).value
        
        if isinstance(cell_value, str) and "STEEL TYPE" == cell_value.upper().strip():
            header_row = row
            break

    if header_row:
        break

if header_row is None:
    raise Exception("Header row not found")

# ---------------------------
# 2. READ HEADER VALUES
# ---------------------------
headers = []
col = 3  # start from column C
max_col = ws.max_column

while col <= max_col:
    value = ws.cell(row=header_row, column=col).value

    if value is not None:
        headers.append((col, value))

        # Skip to next empty block
        next_col = col + 1
        while next_col <= max_col and ws.cell(row=header_row, column=next_col).value is None:
            next_col += 1

        col = next_col
    else:
        col += 1

# ---------------------------
# 3. READ REFERENCE ROW (row 8)
# ---------------------------
ref_row = 8
ref_data = {}

col = 12  # Column L

while True:
    val = ws.cell(row=ref_row, column=col).value
    if val is None:
        break
    ref_data[col] = val
    col += 1

# ---------------------------
# 4. PROCESS MAIN DATA
# ---------------------------
all_result_data = []

# Loop each reference column
for col_idx_ref, ref_name in ref_data.items():

    results = {}
    row = 10

    while True:
        if ws[f"B{row}"].value is None:
            break

        G = ws[f"G{row}"].value
        H = ws[f"H{row}"].value
        I = ws[f"I{row}"].value
        J = ws[f"J{row}"].value
        T = ws.cell(row=row, column=col_idx_ref).value  # ✅ FIXED

        if None in (H, I, J, T):
            row += 1
            continue

        temp_data = T * H * I * J * 7.85 / 1_000_000

        # MATCH WITH HEADERS
        for col_idx, header in headers:

            if ":" not in str(header):
                continue

            get_key = header.split(":")[0].strip()
            get_no = header.split(":")[-1].strip()

            nums = [float(x) for x in re.findall(r"\d+\.?\d*", get_no)]

            match = False

            if len(nums) == 1:
                if G == get_key and H == nums[0]:
                    match = True
            else:
                min_n = min(nums)
                max_n = max(nums)

                if G == get_key and min_n <= H <= max_n:
                    match = True

            if match:
                header_key = f"{get_key}: {get_no}"
                results[header_key] = results.get(header_key, 0) + temp_data

        row += 1

    # FORMAT OUTPUT
    formatted_list = []


    for _, header in headers:
        if ":" not in str(header):
            continue

        key = header.strip()
        value = results.get(key, 0)

        formatted_list.append({key: value})

    all_result_data.append({
        ref_name: formatted_list
    })

# ---------------------------
# 6. EXPORT RESULT
# ---------------------------
rows = []
for item in all_result_data:
    for ref_name, values in item.items():
        row_dict = {"MATTERIAL": ref_name}

        for v in values:
            for k, val in v.items():
                row_dict[k] = val

        rows.append(row_dict)

df = pd.DataFrame(rows)

df_transposed = df.set_index("MATTERIAL").T
df_transposed.index.name = "STEEL TYPE"
df_transposed.reset_index(inplace=True)

df_transposed.to_excel("output_transposed.xlsx", index=False)

print("Check output")
