import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def export_final_bom_excel(output_path: str, bom_header: dict, bom_items: list, summary_items: list):
    """
    Exports compiled BOM items and summary to a professionally styled Excel file
    matching 001FINAL-PARTS BOMDF.xlsx format.
    """
    wb = openpyxl.Workbook()
    
    # ----------------------------------------------------
    # Styles
    # ----------------------------------------------------
    font_title = Font(name="Calibri", size=11, bold=True)
    font_header = Font(name="Calibri", size=10, bold=True, color="000000")
    font_data = Font(name="Calibri", size=10)
    
    fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_sum_header = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_manual_yellow = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_corrected_blue = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    
    thin_border_side = Side(border_style="thin", color="D3D3D3")
    border_cell = Border(
        left=thin_border_side,
        right=thin_border_side,
        top=thin_border_side,
        bottom=thin_border_side
    )
    
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    project_no = bom_header.get("project_no") or "2559-01"
    bom_name = bom_header.get("bom_name") or "Continuous Trail"
    equip_name = bom_header.get("equipment_name") or "Continuous Trail"
    bom_date = bom_header.get("bom_date") or "23.09.2026"
    po_qty = bom_header.get("po_qty") or 1
    unit_str = bom_header.get("unit") or "Nos."

    # ----------------------------------------------------
    # Sheet 1: Detailed BOM (e.g. 2559-01)
    # ----------------------------------------------------
    ws_bom = wb.active
    ws_bom.title = project_no[:31] # Excel sheet name limit 31 chars
    
    # Row 1: Title
    ws_bom.cell(1, 1, value=bom_name).font = font_title
    
    # Row 2: Headers
    bom_cols = [
        "S.N", "BOM Date ", "BOM NAME", "Project No.", "Equipment Name",
        "P.O Qty.", "UNIT", "Category", "Type of RM", "Dwg. No.",
        "ITEM CODE", "Description ", "Length", "Width", "thk/Dia",
        "Unit Qty.", "Unit Weight/Qty. ", "Total Weight/Qty.", "MOC", "Units", "Remarks",
        "Master Correction"
    ]
    for c_idx, h in enumerate(bom_cols, 1):
        cell = ws_bom.cell(2, c_idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_cell
        
    for r_idx, itm in enumerate(bom_items, 3):
        row_vals = [
            itm.get("idx", r_idx - 2),
            bom_date,
            bom_name,
            project_no,
            equip_name,
            po_qty,
            unit_str,
            itm.get("category", "C"),
            itm.get("rm_type"),
            itm.get("dwg_no"),
            itm.get("item_code"),
            itm.get("description"),
            itm.get("length"),
            itm.get("width"),
            itm.get("thk"),
            itm.get("unit_qty"),
            itm.get("unit_weight"),
            itm.get("total_weight"),
            itm.get("moc"),
            itm.get("unit"),
            itm.get("remarks"),
            itm.get("master_correction")
        ]
        is_manual_row = bool(itm.get("is_manual") or "Manually Added" in str(itm.get("remarks") or ""))
        is_corrected_row = bool((itm.get("master_correction") or "").strip())
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws_bom.cell(r_idx, c_idx, value=val)
            cell.font = font_data
            cell.border = border_cell
            if is_manual_row:
                cell.fill = fill_manual_yellow
            elif is_corrected_row:
                cell.fill = fill_corrected_blue
            elif c_idx == 11 and (not val or itm.get("remarks") == "Pending Master Mapping"):
                cell.fill = fill_sum_header
            elif c_idx == 21 and itm.get("remarks") == "Pending Master Mapping":
                cell.fill = fill_sum_header
            if c_idx in [1, 2, 4, 6, 7, 8, 16, 20]:
                cell.alignment = align_center
            elif c_idx in [13, 14, 15, 17, 18, 21]:
                cell.alignment = align_right
                if isinstance(val, (int, float)):
                    cell.number_format = "#,##0.00"
            else:
                cell.alignment = align_left

    # ----------------------------------------------------
    # Sheet 2: SUMMARY
    # ----------------------------------------------------
    ws_sum = wb.create_sheet(title="SUMMARY")
    
    # Row 1: Title Box
    title_text = f"SUMMARY RM\n {project_no}\n{equip_name}\nQTY - {po_qty} No"
    cell_t = ws_sum.cell(1, 1, value=title_text)
    cell_t.font = font_title
    cell_t.alignment = align_left
    ws_sum.row_dimensions[1].height = 45

    # Row 2: Headers
    sum_cols = [
        "Sr.No.", "Project No.", "Category", "Item code", "RM Type",
        "Description", "thk mm", "Weight / kg", "Unit", "General Description",
        "Length / Qty", "Unit", "MOC"
    ]
    for c_idx, h in enumerate(sum_cols, 1):
        cell = ws_sum.cell(2, c_idx, value=h)
        cell.font = font_header
        cell.fill = fill_sum_header
        cell.alignment = align_center
        cell.border = border_cell
        
    for r_idx, sitm in enumerate(summary_items, 3):
        rm_type_sum = sitm.get("rm_type") or ""
        wt_val = sitm.get("weight_kg")
        u_wt_val = sitm.get("unit_weight")
        
        # Ensure Fasteners and BOP components NEVER export 0 and Kg!
        if rm_type_sum in ["Raw Material-FASTENER", "Raw Material-BOP"]:
            if "BOLT" in (sitm.get("description") or "").upper() and wt_val:
                try:
                    wt_val = int(round(float(wt_val))) if float(wt_val) > 0 else None
                except Exception:
                    wt_val = None
                u_wt_val = None
            else:
                wt_val = None
                u_wt_val = None
        else:
            if not wt_val or float(wt_val) <= 0:
                wt_val = None
                u_wt_val = None

        row_vals = [
            sitm.get("idx", r_idx - 2),
            sitm.get("project_no", project_no),
            sitm.get("category", "C"),
            sitm.get("item_code"),
            sitm.get("rm_type"),
            sitm.get("description"),
            sitm.get("thk_mm"),
            wt_val,
            u_wt_val,
            sitm.get("general_description"),
            sitm.get("length_qty"),
            sitm.get("unit"),
            sitm.get("moc")
        ]
        is_manual_sum = bool(sitm.get("is_manual") or "Manually Added" in str(sitm.get("general_description") or ""))
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws_sum.cell(r_idx, c_idx, value=val)
            cell.font = font_data
            cell.border = border_cell
            if is_manual_sum:
                cell.fill = fill_manual_yellow
            if c_idx in [1, 2, 3, 9, 12, 13]:
                cell.alignment = align_center
            elif c_idx in [7, 8, 11]:
                cell.alignment = align_right
                if isinstance(val, (int, float)):
                    cell.number_format = "#,##0.00"
            else:
                cell.alignment = align_left

    # Auto-adjust column widths
    for sheet in [ws_bom, ws_sum]:
        for col in sheet.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = get_column_letter(col[0].column)
            sheet.column_dimensions[col_letter].width = min(max(max_len + 2, 10), 45)

    wb.save(output_path)
    return output_path


def export_master_data_excel(output_path: str, master_items: list):
    """
    Exports ERPNext Item Master + KMPL Master Data into an Excel workbook
    with an 'All Items' sheet plus separate sheets by RM Type category.
    """
    wb = openpyxl.Workbook()
    font_header = Font(name="Calibri", size=10, bold=True, color="000000")
    font_data = Font(name="Calibri", size=10)
    fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    thin_side = Side(border_style="thin", color="D3D3D3")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    cols = [
        "Item Code", "Item Name", "Item Group", "Stock UOM", "Type of RM",
        "Thickness / Size (mm)", "MOC", "Full Sheet Std Weight (kg)",
        "Weight per Meter (kg/m)", "Design Description Pattern"
    ]

    def write_sheet(ws, rows):
        for c_idx, h in enumerate(cols, 1):
            cell = ws.cell(1, c_idx, value=h)
            cell.font = font_header
            cell.fill = fill_header
            cell.border = border
        for r_idx, itm in enumerate(rows, 2):
            vals = [
                itm.get("item_code") or itm.get("name"),
                itm.get("item_name") or itm.get("desc"),
                itm.get("item_group"),
                itm.get("stock_uom"),
                itm.get("custom_rm_type") or itm.get("rm_type"),
                itm.get("custom_thickness_size") or itm.get("thk"),
                itm.get("custom_moc") or itm.get("moc"),
                itm.get("custom_full_sheet_weight"),
                itm.get("custom_weight_per_meter"),
                itm.get("custom_design_pattern") or itm.get("gen_desc"),
            ]
            for c_idx, v in enumerate(vals, 1):
                c = ws.cell(r_idx, c_idx, value=v)
                c.font = font_data
                c.border = border
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(max_len + 2, 12), 45)

    ws_all = wb.active
    ws_all.title = "All Items"
    write_sheet(ws_all, master_items)

    sheets_spec = [
        ("Plates", {"Raw Material-PLATE", "Raw Material-BLOCK"}),
        ("Sq & Rec Pipes", {"Raw Material-SQ PIPE", "Raw Material-REC PIPE"}),
        ("Pipes", {"Raw Material-PIPE"}),
        ("Rods & Bars", {"Raw Material-ROD", "Raw Material-SQ BAR", "Raw Material-REC BAR", "Raw Material-FLAT", "Raw Material-CIRCLE"}),
        ("Angles", {"Raw Material-ISA ANGLE"}),
        ("Fasteners", {"Raw Material-FASTENER"}),
        ("BOP Items", {"Raw Material-BOP"}),
    ]
    for title, rm_set in sheets_spec:
        subset = [r for r in master_items if (r.get("custom_rm_type") or r.get("rm_type")) in rm_set]
        if subset:
            ws_cat = wb.create_sheet(title=title)
            write_sheet(ws_cat, subset)

    wb.save(output_path)
    return output_path
