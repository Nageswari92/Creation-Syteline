import io
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import streamlit as st


def is_strict_green(cell):
    """Returns True ONLY if the cell has the exact Green RGB fill (e.g., #92D050). Rejects Theme 9 (Pink/Peach) and all other colors."""
    fill = cell.fill
    if not fill or fill.fill_type != 'solid':
        return False

    fg = fill.fgColor
    if fg is None:
        return False

    # Check ONLY explicit RGB hex codes (do NOT match theme=9, which Excel uses for pink/peach consigned rows)
    if fg.type == 'rgb' and fg.rgb:
        rgb = str(fg.rgb).upper()
        if rgb == '00000000' or len(rgb) < 6:
            return False

        exact_greens = {
            'FF92D050', '0092D050',  # Luminovo / BOM Light Green
            'FF00B050', '0000B050',  # Standard Green
            'FFA9D08E', '00A9D08E',  # Light Green shade
            'FFC6EFCE', '00C6EFCE',  # Good (Light Green)
            'FFE2EFDA', '00E2EFDA',  # Soft Green shade
            'FF548235', '00548235',  # Dark Green
            'FF70AD47', '0070AD47'   # Medium Green
        }
        if rgb in exact_greens:
            return True

        # Strict RGB check: Green channel must strongly dominate both Red and Blue
        hex_part = rgb[-6:]
        r = int(hex_part[0:2], 16)
        g = int(hex_part[2:4], 16)
        b = int(hex_part[4:6], 16)
        if g > r + 40 and g > b + 40:
            return True

    return False


def find_bom_sheet_and_headers(wb):
    """Finds the BOM sheet and maps column indices dynamically from Row 8 headers."""
    target_ws = wb['VSE_BOM'] if 'VSE_BOM' in wb.sheetnames else wb.active

    header_row = 8
    col_map = {}
    for c in range(1, target_ws.max_column + 1):
        val = str(target_ws.cell(header_row, c).value or '').strip().lower()
        if val == 'seq':
            col_map['seq'] = c
        elif val == 'vse item':
            col_map['vse_item'] = c
        elif val == 'cust item':
            col_map['cust_item'] = c
        elif val == 'description':
            col_map['desc'] = c
        elif 'reference' in val:
            col_map['ref_des'] = c
        elif val == 'manufacturer':
            col_map['mfr'] = c
        elif val == 'manufacturer p/n':
            col_map['mpn'] = c
        elif val == 'manufacturer id':
            col_map['mfr_id'] = c
        elif 'planner' in val:
            col_map['planner'] = c
        elif val == 'source':
            col_map['source'] = c
        elif 'vendor id' in val:
            col_map['vendor_id'] = c
        elif 'leadtime' in val:
            col_map['leadtime'] = c
        elif val == 'unit cost' and 'unit_cost' not in col_map:
            col_map['unit_cost'] = c

    return target_ws, col_map


def last_parent_val(parent, key):
    return parent.get(key)


def create_and_populate_trial(uploaded_bytes):
    # Load workbook twice from in-memory bytes (one for evaluated values, one for cell fill styles)
    wb_bom_val = openpyxl.load_workbook(io.BytesIO(uploaded_bytes), data_only=True)
    wb_bom_style = openpyxl.load_workbook(io.BytesIO(uploaded_bytes), data_only=False)

    ws_bom_val, col_map = find_bom_sheet_and_headers(wb_bom_val)
    ws_bom_style = wb_bom_style[ws_bom_val.title]

    if 'vse_item' not in col_map:
        raise ValueError("Could not find 'VSE Item' column in Row 8 of the BOM sheet.")

    customer_id = ws_bom_val['D6'].value
    vse_col = col_map['vse_item']
    mfr_col = col_map.get('mfr')
    mpn_col = col_map.get('mpn')

    extracted_rows = []
    last_green_parent = None

    for r in range(9, ws_bom_val.max_row + 1):
        vse_is_green = is_strict_green(ws_bom_style.cell(r, vse_col))
        mfr_is_green = is_strict_green(ws_bom_style.cell(r, mfr_col)) if mfr_col else vse_is_green
        mpn_is_green = is_strict_green(ws_bom_style.cell(r, mpn_col)) if mpn_col else vse_is_green

        # STRICT RULE: Only true RGB Green rows are accepted; pink/peach/uncolored rows are skipped
        if not (vse_is_green and mfr_is_green and mpn_is_green):
            if ws_bom_val.cell(r, vse_col).value is not None or (
                'seq' in col_map and ws_bom_val.cell(r, col_map['seq']).value is not None
            ):
                last_green_parent = None
            continue

        def get_val(key):
            c = col_map.get(key)
            return ws_bom_val.cell(r, c).value if c else None

        seq = str(get_val('seq') or '').strip()
        raw_vse_item = get_val('vse_item')
        cust_item = get_val('cust_item')
        desc = get_val('desc')
        ref_des = str(get_val('ref_des') or '').strip()
        mfr = get_val('mfr')
        mpn = get_val('mpn')
        mfr_id = get_val('mfr_id')
        planner_code = get_val('planner')
        source = get_val('source')
        vendor_id = get_val('vendor_id')
        leadtime = get_val('leadtime')
        unit_cost = get_val('unit_cost')

        if seq == '0000' or ref_des == 'reference_doc_only':
            last_green_parent = None
            continue

        vse_item_str = str(raw_vse_item).strip() if raw_vse_item is not None else ''

        if vse_item_str:
            if (not planner_code or str(planner_code).strip() == '') and desc and 'PCB' in str(desc).upper():
                planner_code = 'PCB'

            current_item = {
                'mfr_id': mfr_id,
                'mpn': mpn,
                'mfr': mfr,
                'vse_item': vse_item_str,
                'desc': desc,
                'unit_cost': unit_cost,
                'planner_code': planner_code if planner_code is not None else '',
                'customer_id': customer_id,
                'cust_item': cust_item,
                'vendor_id': vendor_id if vendor_id is not None else '',
                'leadtime': str(leadtime) if leadtime is not None else '',
                'source': source
            }
            last_green_parent = current_item
            extracted_rows.append(current_item)

        elif last_green_parent is not None and (mfr or mpn or mfr_id):
            alt_planner = planner_code if (planner_code is not None and str(planner_code).strip() != '') else last_green_parent['planner_code']
            alt_item = {
                'mfr_id': mfr_id,
                'mpn': mpn,
                'mfr': mfr,
                'vse_item': last_green_parent['vse_item'],
                'desc': desc if desc is not None else last_parent_val(last_green_parent, 'desc'),
                'unit_cost': unit_cost if unit_cost is not None else last_green_parent['unit_cost'],
                'planner_code': alt_planner,
                'customer_id': customer_id,
                'cust_item': cust_item if cust_item is not None else last_green_parent['cust_item'],
                'vendor_id': vendor_id if vendor_id is not None else last_green_parent['vendor_id'],
                'leadtime': str(leadtime) if leadtime is not None else last_green_parent['leadtime'],
                'source': source if source is not None else last_green_parent['source']
            }
            extracted_rows.append(alt_item)

    # Create output workbook
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Sheet1"

    headers = [
        'Manufacturer ID', 'Manufacturer P/N', 'Manufacturer', 'Manufacturer P/N',
        'Main', 'VSE Item', 'Description', 'Unit Cost', 'ABC Code', 'Planning',
        'Planner Codes', 'Shring Factor ', 'Fixed', 'VSE', 'VSE Item', None,
        'Stock Location', 'Item Cost', 'Unit Cost', 'Customer Contract',
        'Customer ID', 'Cust Item', 'Item mfgr', 'Manufacturer ID',
        'Manufacturer P/N', '\nVENDOR ID \nPricing From', 'Leadtime (in days)', 'SOURCE'
    ]

    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    light_blue_fill = PatternFill(start_color="E8F1FA", end_color="E8F1FA", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    data_font = Font(name="Calibri", size=11, color="000000")
    thin_side = Side(border_style="thin", color="BFCDDB")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx, text in enumerate(headers, start=1):
        cell = ws_out.cell(1, col_idx, text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
    ws_out.row_dimensions[1].height = 32
    ws_out.freeze_panes = "A2"

    for idx, item in enumerate(extracted_rows):
        row_num = idx + 2

        ws_out.cell(row_num, 1, item['mfr_id'])
        ws_out.cell(row_num, 2, item['mpn'])
        ws_out.cell(row_num, 3, item['mfr'])
        ws_out.cell(row_num, 4, item['mpn'])
        ws_out.cell(row_num, 6, item['vse_item'])
        ws_out.cell(row_num, 7, item['desc'])
        ws_out.cell(row_num, 8, item['unit_cost'])

        ws_out.cell(row_num, 9, f'=IF(H{row_num}="", "", IF(H{row_num}>25, "A", IF(H{row_num}>=5, "B", "C")))')
        ws_out.cell(row_num, 11, item['planner_code'])
        ws_out.cell(row_num, 12, f'=IF(OR(H{row_num}="", H{row_num}=0), 0, IF(H{row_num}<=1, 0.01, IF(H{row_num}<=2, 0.02, 0)))')
        ws_out.cell(row_num, 13, f'=IF(AA{row_num}="In stock", 20, IF(AA{row_num}="", "", AA{row_num}))')
        ws_out.cell(row_num, 15, item['vse_item'])
        ws_out.cell(row_num, 16, f'="V:\\parts\\" & LEFT(O{row_num}, FIND("-", O{row_num})-1) & "\\" & O{row_num}')

        ws_out.cell(row_num, 19, item['unit_cost'])
        ws_out.cell(row_num, 21, item['customer_id'])
        ws_out.cell(row_num, 22, item['cust_item'])
        ws_out.cell(row_num, 24, item['mfr_id'])
        ws_out.cell(row_num, 25, item['mpn'])
        ws_out.cell(row_num, 26, item['vendor_id'])
        ws_out.cell(row_num, 27, item['leadtime'])
        ws_out.cell(row_num, 28, item['source'])

        row_fill = light_blue_fill if row_num % 2 == 0 else white_fill
        ws_out.row_dimensions[row_num].height = 22

        for c in range(1, 29):
            cell = ws_out.cell(row_num, c)
            cell.font = data_font
            cell.fill = row_fill
            cell.border = cell_border
            cell.alignment = Alignment(vertical="center")

    col_widths = {
        1: 16, 2: 24, 3: 24, 4: 24, 5: 10, 6: 14, 7: 42, 8: 12,
        9: 12, 10: 12, 11: 15, 12: 14, 13: 10, 14: 10, 15: 14, 16: 28,
        17: 16, 18: 12, 19: 12, 20: 18, 21: 14, 22: 16, 23: 14, 24: 16,
        25: 24, 26: 16, 27: 18, 28: 20
    }
    for col_idx, width in col_widths.items():
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws_out.column_dimensions[col_letter].width = width

    output_buffer = io.BytesIO()
    wb_out.save(output_buffer)
    output_buffer.seek(0)
    return output_buffer, len(extracted_rows)


# --- Streamlit UI ---
st.set_page_config(page_title="BOM to Syteline Trial Converter", layout="centered")
st.title("BOM to Syteline Trial Converter")
st.write("Upload your BOM Excel file (`.xlsx` or `.xlsm`) to extract green-highlighted rows into the Trial template.")

uploaded_file = st.file_uploader("Select BOM Excel File", type=["xlsx", "xlsm"])

if uploaded_file is not None:
    try:
        with st.spinner("Processing BOM file..."):
            file_bytes = uploaded_file.getvalue()
            output_buffer, count = create_and_populate_trial(file_bytes)
            base_name = os.path.splitext(uploaded_file.name)[0]
            output_filename = f"{base_name}_trial_output.xlsx"

        st.success(f"Successfully converted **{count}** green-highlighted BOM rows.")
        st.download_button(
            label="Download Trial Output Excel",
            data=output_buffer,
            file_name=output_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        st.error(f"An error occurred: {str(e)}")
