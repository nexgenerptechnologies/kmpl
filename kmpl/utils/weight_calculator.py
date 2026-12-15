import re
import math
from collections import defaultdict
from .item_matcher import STD_SHEET_WEIGHTS, WEIGHT_PER_METER, get_master_item_description

try:
    import frappe
except ImportError:
    frappe = None

SS_DENSITY = 0.00000803  # kg / mm^3 (AISI 304)
MS_DENSITY = 0.00000785  # kg / mm^3 (Mild steel)
PLASTIC_DENSITY = 0.00000100  # kg / mm^3 (Teflon / UHMWPE / Silicon)

def get_density_for_moc(moc: str = "AISI 304", desc: str = "") -> float:
    u_moc = (moc or "").upper()
    u_desc = (desc or "").upper()
    if any(k in u_desc or k in u_moc for k in ["SILICON", "UHMWPE", "TEFLON", "PUR", "PVC"]):
        return PLASTIC_DENSITY
    if "MS" in u_moc or "MILD STEEL" in u_moc:
        return MS_DENSITY
    return SS_DENSITY


def calculate_item_weight(rm_type: str, length: float, width: float, thk: float, moc: str = "AISI 304", item_code: str = "", desc: str = "") -> float:
    """Calculates unit weight in kg based on RM Type, dimensions, and MOC."""
    density = get_density_for_moc(moc, desc)
    
    # 1. Plates & Blocks
    if rm_type in ["Raw Material-PLATE", "Raw Material-BLOCK"]:
        l = length or 0.0
        w = width or 0.0
        t = thk or 0.0
        if l > 0 and w > 0 and t > 0:
            return round(l * w * t * density, 5)
        if rm_type == "Raw Material-PLATE" and l > 0 and w == 0 and t > 0 and "DIA" in (desc or "").upper():
            return round(math.pi * (l / 2.0) ** 2 * t * density, 5)
        return 0.0
        
    # 2. Profiles with known weight per meter (live ERPNext Item first, then static table)
    if item_code and length:
        wt_per_m = None
        if frappe and hasattr(frappe, "db") and frappe.db:
            try:
                wt_per_m = frappe.db.get_value("Item", item_code, "custom_weight_per_meter")
            except Exception:
                wt_per_m = None
        if not wt_per_m and item_code in WEIGHT_PER_METER:
            wt_per_m = WEIGHT_PER_METER[item_code]
        if wt_per_m:
            return round((float(wt_per_m) / 1000.0) * length, 5)
        
    # 3. Geometric calculation if profile not in table
    if rm_type == "Raw Material-ISA ANGLE" and length and width and thk:
        area = (2 * width - thk) * thk
        return round(area * length * density, 5)

    if rm_type in ["Raw Material-SQ PIPE", "Raw Material-REC PIPE"] and length and width and thk:
        # Cross sectional area of square/rectangular tube
        m_rec = re.search(r'(\d+(?:\.\d+)?)\s*[xX*]\s*(\d+(?:\.\d+)?)\s*[xX*]\s*(\d+(?:\.\d+)?)', desc or "") if rm_type == "Raw Material-REC PIPE" else None
        if m_rec:
            w1, w2, t = float(m_rec.group(1)), float(m_rec.group(2)), float(m_rec.group(3))
            area = (w1 * w2) - (max(0.0, w1 - 2 * t) * max(0.0, w2 - 2 * t))
        else:
            inner = max(0.0, width - 2 * thk)
            area = (width * width) - (inner * inner)
        return round(area * length * density, 5)
        
    if rm_type == "Raw Material-ROD" and length and (thk or width):
        dia = thk or width
        radius = dia / 2.0
        area = math.pi * radius * radius
        return round(area * length * density, 5)
        
    if rm_type == "Raw Material-PIPE" and length and width and thk:
        # Round pipe area = pi * (od - thk) * thk
        od = width
        area = math.pi * (od - thk) * thk
        return round(area * length * density, 5)

    if rm_type == "Raw Material-SQ BAR" and length:
        w = width or 40.0
        t = thk or w
        return round(w * t * length * density, 4)
        
    if rm_type == "Raw Material-FASTENER" and "STUD" in (desc or "").upper() and length:
        # Stud length in meters
        return round(length / 1000.0, 3)

    return 0.0


def compile_summary(bom_items: list, project_no: str = "", po_qty: float = 1.0) -> list:
    """
    Rolls up detailed BOM items into SUMMARY sheet rows.
    Returns a list of dictionaries for each summary row.
    """
    po_qty = float(po_qty or 1.0)
    grouped = defaultdict(lambda: {
        "item_code": "",
        "rm_type": "",
        "desc": "",
        "thk": None,
        "moc": "AISI 304",
        "total_weight": 0.0,
        "total_qty": 0.0,
        "total_length_mm": 0.0,
        "is_plate": False,
        "is_profile": False,
        "is_fastener": False,
        "is_bop": False,
        "is_mtr_bop": False
    })
    
    for item in bom_items:
        icode = (item.get("item_code") or "").strip()
        if not icode:
            continue
            
        rm_type = item.get("rm_type", "")
        u_qty = float(item.get("unit_qty") or 1)
        tot_wt = float(item.get("total_weight") or 0.0)
        l_mm = float(item.get("length") or 0.0)
        thk = item.get("thk")
        moc = item.get("moc") or "AISI 304"
        desc = item.get("description") or ""
        
        grp = grouped[icode]
        grp["item_code"] = icode
        grp["desc"] = get_master_item_description(icode) or desc
        grp["thk"] = thk or grp["thk"]
        grp["moc"] = moc
        grp["total_weight"] += tot_wt
        grp["total_qty"] += (u_qty * po_qty)
        grp["total_length_mm"] += (l_mm * u_qty * po_qty)
        if (item.get("unit") or "").strip().upper() in ["MTR", "M"]:
            grp["is_mtr_bop"] = True
        
        is_std_plate = ((icode.startswith("RM-SS") or icode.startswith("RM-MS") or icode.startswith("RM-SCP") or icode.startswith("RM-MCS")) 
                        and "X" in icode 
                        and any(sz in icode for sz in ["1500", "3000", "1220", "2440"]))
        if is_std_plate or rm_type == "Raw Material-PLATE":
            rm_type = "Raw Material-PLATE"
            grp["is_plate"] = True
            grp["is_profile"] = False
            grp["is_fastener"] = False
            grp["is_bop"] = False
            grp["is_block"] = False
        elif rm_type == "Raw Material-BLOCK":
            grp["is_block"] = True
            grp["is_plate"] = False
            grp["is_profile"] = False
            grp["is_fastener"] = False
            grp["is_bop"] = False
        elif rm_type in ["Raw Material-SQ PIPE", "Raw Material-REC PIPE", "Raw Material-PIPE", "Raw Material-ISA ANGLE", "Raw Material-ROD", "Raw Material-SQ BAR"]:
            grp["is_profile"] = True
        elif rm_type == "Raw Material-FASTENER":
            grp["is_fastener"] = True
        else:
            grp["is_bop"] = True

        if not grp["rm_type"] or rm_type in ["Raw Material-PLATE", "Raw Material-BLOCK"]:
            grp["rm_type"] = rm_type

    summary_rows = []
    sr = 1
    
    for icode, data in grouped.items():
        rm_type = data["rm_type"]
        moc = data["moc"]
        tot_wt = round(data["total_weight"], 2)
        
        # Calculate summary length/qty & unit
        if data["is_plate"]:
            std_sheet_wt = STD_SHEET_WEIGHTS.get(icode, 54.20)
            if frappe and hasattr(frappe, "db") and frappe.db:
                try:
                    db_sh_wt = frappe.db.get_value("Item", icode, "custom_full_sheet_weight")
                    if db_sh_wt:
                        std_sheet_wt = float(db_sh_wt)
                except Exception:
                    pass
            length_qty = round(tot_wt / std_sheet_wt, 3) if std_sheet_wt > 0 else round(tot_wt, 2)
            unit = "No"
            if "SHEET" in data["desc"].upper():
                gen_desc = f"{moc} {data['desc']} X {data['thk'] or ''}".strip()
            else:
                gen_desc = f"{moc} SHEET {data['desc']} X {data['thk'] or ''}".strip()
        elif data.get("is_block"):
            length_qty = int(round(data["total_qty"]))
            unit = "No"
            thk_str = f"X{data['thk']}" if data['thk'] else ""
            gen_desc = f"{moc} BLOCK {thk_str}".strip()
        elif data["is_profile"]:
            length_qty = round(data["total_length_mm"] / 1000.0, 3)
            unit = "m"
            gen_desc = f"{moc} {data['desc']}".strip()
        elif data["is_fastener"]:
            if "STUD" in data["desc"].upper() or "F-ST" in icode:
                length_qty = round(data["total_length_mm"] / 1000.0, 3)
                unit = "Mtr"
            else:
                length_qty = int(round(data["total_qty"]))
                unit = "No."
            gen_desc = f"{data['desc']} {moc}".strip()
        else:
            # BOP
            if data.get("is_mtr_bop") or "WEAR STRIP" in data["desc"].upper() or "WEARSTRIP" in data["desc"].upper() or "ST-UWS" in icode:
                length_qty = round(data["total_length_mm"] / 1000.0, 3) if data["total_length_mm"] > 0 else round(tot_wt, 3)
                unit = "Mtr"
            else:
                length_qty = int(round(data["total_qty"]))
                unit = "No."
            gen_desc = data["desc"]

        thk_val = data["thk"]
        if not thk_val:
            if data["is_fastener"]:
                m = re.search(r'\bM(\d+)\b', f"{icode} {data['desc']}", re.I)
                if not m:
                    m = re.search(r'M(\d+)', f"{icode} {data['desc']}", re.I)
                if m:
                    thk_val = f"M{m.group(1)}"
            elif data["is_plate"]:
                if "1200X3M" in icode:
                    thk_val = 3.0
                else:
                    mt = re.search(r'RM-[A-Z]+(\d+(?:\.\d+)?)X', icode)
                    if mt:
                        thk_val = float(mt.group(1))

        # Determine weight_kg and unit_weight strictly based on item category
        # Fasteners and BOP components must NEVER dump piece counts under weight in Kg!
        if data["is_fastener"]:
            if "BOLT" in data["desc"].upper() or "SCREW" in data["desc"].upper():
                # For bolts, standard template records bolt length in mm in this column
                m_len = re.search(r'L\s*[-=]?\s*(\d+(?:\.\d+)?)', f"{icode} {data['desc']}", re.I)
                wt_col = int(round(float(m_len.group(1)))) if m_len else None
                u_wt_col = None
            else:
                wt_col = None
                u_wt_col = None
        elif data["is_bop"]:
            wt_col = None
            u_wt_col = None
        else:
            wt_col = tot_wt if tot_wt > 0 else None
            u_wt_col = "Kg" if tot_wt > 0 else None

        summary_rows.append({
            "idx": sr,
            "project_no": project_no,
            "category": "C",
            "item_code": icode,
            "rm_type": rm_type,
            "description": data["desc"],
            "thk_mm": thk_val,
            "weight_kg": wt_col,
            "unit_weight": u_wt_col,
            "general_description": gen_desc,
            "length_qty": length_qty,
            "unit": unit,
            "moc": moc
        })
        sr += 1
        
    # Sort summary rows strictly by requested RM Type sequence:
    # Plate, Sq Pipe (Rec Pipe), Pipe, Rod, Sq Bar, ISA Angle, Fasteners, BOP Items
    rm_order = {
        "Raw Material-PLATE": 1,
        "Raw Material-SQ PIPE": 2,
        "Raw Material-REC PIPE": 3,
        "Raw Material-PIPE": 4,
        "Raw Material-ROD": 5,
        "Raw Material-SQ BAR": 6,
        "Raw Material-ISA ANGLE": 7,
        "Raw Material-FASTENER": 8,
        "Raw Material-BOP": 9,
    }
    summary_rows.sort(key=lambda r: (rm_order.get(r.get("rm_type") or "", 99), r.get("item_code") or ""))
    for i, r in enumerate(summary_rows, 1):
        r["idx"] = i

    return summary_rows
