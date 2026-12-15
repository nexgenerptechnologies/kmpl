import os
import json
import math
import re

try:
    import frappe
except ImportError:
    frappe = None

# Load complete master catalog from JSON (3,911 BOP, 536 Fasteners, 170 Sheet codes, 532 RM items)
if frappe and hasattr(frappe, "get_app_path"):
    MASTER_DATA_PATH = frappe.get_app_path("kmpl", "data", "kmpl_master_data.json")
    DWG_REF_PATH = frappe.get_app_path("kmpl", "data", "kmpl_drawing_reference.json")
else:
    MASTER_DATA_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "kmpl_master_data.json")
    DWG_REF_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "kmpl_drawing_reference.json")

MASTER_BOP = {}
MASTER_FASTENERS = {}
MASTER_SHEETS = {}
MASTER_RM = {}
DWG_REF_MAP = {}

if os.path.exists(MASTER_DATA_PATH):
    try:
        with open(MASTER_DATA_PATH, "r", encoding="utf-8") as f:
            _raw = json.load(f)
            MASTER_BOP = _raw.get("bop_items", {})
            MASTER_FASTENERS = _raw.get("fasteners", {})
            MASTER_SHEETS = _raw.get("sheet_codes", {})
            MASTER_RM = _raw.get("rm_items", {})
    except Exception as e:
        print(f"Warning: could not load {MASTER_DATA_PATH}: {e}")

MASTER_BOP_BY_CODE = {
    v["code"]: (v.get("desc") or k)
    for k, v in MASTER_BOP.items()
    if isinstance(v, dict) and v.get("code")
}

if os.path.exists(DWG_REF_PATH):
    try:
        with open(DWG_REF_PATH, "r", encoding="utf-8") as f:
            _raw_dwg = json.load(f)
            for k, v in _raw_dwg.items():
                ck = re.sub(r'[^A-Za-z0-9]', '', str(k)).upper()
                DWG_REF_MAP[ck] = v
    except Exception as e:
        print(f"Warning: could not load {DWG_REF_PATH}: {e}")

def lookup_drawing_reference(dwg_name: str) -> dict:
    """Looks up verified flat cutting dimensions and item details from Drawing Reference Master."""
    if not dwg_name:
        return None
    ck = re.sub(r'[^A-Za-z0-9]', '', str(dwg_name)).upper()
    if ck in DWG_REF_MAP:
        return DWG_REF_MAP[ck]
    for k, v in DWG_REF_MAP.items():
        if ck in k or k in ck:
            return v
    if "MIRROR" in ck:
        ck_clean = ck.replace("MIRROR", "")
        for k, v in DWG_REF_MAP.items():
            if ck_clean in k or k in ck_clean:
                return v
    return None

# Build dynamic standard sheet weights from master sheet codes
STD_SHEET_WEIGHTS = {}
for code, data in MASTER_SHEETS.items():
    if data.get("full_sheet_weight"):
        STD_SHEET_WEIGHTS[code] = data["full_sheet_weight"]

# Fallback defaults if not in master
DEFAULT_SHEET_WEIGHTS = {
    "RM-SS0.5X1500MM": 18.07,
    "RM-SS1X1500M": 36.14,
    "RM-SS1.2X1500M": 43.36,
    "RM-SS1.5X1500M": 54.20,
    "RM-SS2X1500M": 72.27,
    "RM-SS2.5X1500M": 90.34,
    "RM-SS3X1500M": 108.41,
    "RM-SS4X1500M": 144.54,
    "RM-SS5X1500": 180.68,
    "RM-SS6X1500M": 216.81,
    "RM-SS8X1500M": 289.08,
    "RM-SS10X1500M": 361.35,
    "RM-SS12X1500M": 433.62,
    "RM-SS14X1500M": 505.89,
    "RM-SS15X3000M": 542.03,
    "RM-SS16X1500M": 578.16,
    "RM-SS20X1500M": 722.70,
    "RM-SS25X1500M": 903.38,
    "RM-SS28X1500M": 1011.78,
    "RM-SS30X1500M": 1084.05,
    "RM-SS32X1500M": 1156.32,
    "RM-SS35X1500M": 1264.73,
    "RM-SS40X1500M": 1445.40,
    "RM-SS45X1500M": 1626.08,
    "RM-SS50X1500M": 1806.75,
    "RM-MS3MMX1500MM": 105.98,
    "RM-MS8X1500M": 282.60,
    "RM-MS10X1500M": 353.25,
    "RM-MS12X1500M": 423.90,
    "RM-MS15X1500M": 529.88,
    "RM-MS16X1500M": 565.20,
    "RM-MS20X1500M": 706.50,
    "RM-MS25X1500M": 883.13,
    "RM-MS38X1500M": 1342.35,
    "RM-REDSIS1200X3M": 10.98,
    "RM-US5X1220M": 14.13,
    "RM-PS2440X1220X5MM": 17.86,
    "RM-TS3X1000M": 6.60
}

# Standard weights per meter (kg/m) for profile items
WEIGHT_PER_METER = {
    # Square pipes
    "RM-SSQP30X3M": 2.69,
    "RM-SSQP40X3M": 3.49,
    "RM-SSQP50X3M": 4.12,
    
    # Angles
    "RM-SA30X3M": 1.36,
    "RM-SA40X3M": 1.80,
    "RM-SA50X5M": 3.77,
    
    # Round pipes
    "RM-SRP33.4X3M": 2.13,
    "RM-SHP50.8X1.65MM": 1.95,
    "RM-SRP48.3X1.65MM": 1.95,
    "RM-SRP48X3M": 3.11,
    "RM-SRP60.3X3.91M": 4.31,
    "RM-SRP73X5M": 8.75,
    "RM-MRP73X4M": 6.80,
    "RM-SRP101.6X1.65M": 4.10,
    "RM-SHP101.6X3.2": 7.82,
    "RM-SRP114X5M": 12.18,
    "RM-P168.3X3.4THK": 13.85,
    
    # Round bars / rods (density based or standard kg/m)
    "RM-SR12M": 0.908,
    "RM-SR16M": 1.60,
    "RM-SR20M": 2.53,
    "RM-SR25M": 3.95,
    "RM-SR30M": 5.55,
    "RM-SR35MM": 5.70,
    "RM-SR40M": 10.10,
    "RM-SR45M": 12.80,
    "RM-SR50M": 15.80,
    "RM-SR60M": 22.75,
    "RM-SR75M": 35.55,
    "RM-SR80M": 40.40,
    "RM-SR105MM": 69.90,
    
    # Bronze / UHMWPE / Teflon rods
    "RM-BR20M": 2.70,
    "RM-BR55M": 20.40,
    "RM-BR65M": 28.50,
    "RM-TRD65": 7.30,
    "RM-UR55M": 2.30,
    "RM-UR60M": 2.65,
    "RM-UR75M": 4.30,
    "RM-UR120MX1000M": 10.63,
    
    # Hardware & Wear Strips
    "HW-WSUB01-2503": 0.20,
    
    # Square bar
    "RM-SB40M": 12.85
}

# Direct lookup dictionary for known BOP items
BOP_CATALOG = {
    "CASTOR WHEEL": "HW-TWWB42140K",
    "CASTOR WHEEL WITH BRAKE": "HW-TWWB42140K",
    "CASTOR WHEEL WITHOUT BRAKE": "HW-TWWOB42140K",
    "KARMIC 4 INCH": "HW-TWWB42140K",
    "GLAND PG11": "ECO-CAGLANDPG11",
    "GLAND PG16": "ECO-CAGLANDPG16",
    "PG 11": "ECO-CAGLANDPG11",
    "PG 16": "ECO-CAGLANDPG16",
    "CABLE GLAND PG11": "ECO-CAGLANDPG11",
    "CABLE GLAND PG16": "ECO-CAGLANDPG16",
    "33108": "BE-TR33108",
    "33207": "BE-TR33207",
    "UCP 206": "BE-CP206NT",
    "UCP 209": "BE-CP209NT",
    "KM 7": "BE-KM7",
    "KM7": "BE-KM7",
    "MB 7": "F-BELOCKNUTMB7",
    "MB7": "F-BELOCKNUTMB7",
    "LOCK NUT MB7": "F-BELOCKNUTMB7",
    "LOCKING DEVICE": "F-BELOCKNUTMB7",
    "45X75X10": "RB-S45X75X10HMS5RG",
    "45X55X7": "RB-S45X55X7HMS5RG",
    "33X50X6": "RB-S33X50X6M",
    "100X120X10": "RB-S100X120X10HMS5RG",
    "RUBBER GASKET 1/4 BSP": "RB-1/4\"BSP",
    "OIL LEVEL INDICATOR": "RB-1/4\"BSP",
    "BALL VALVE 1-1/2": "V-BV1-1/2\"3PC",
    "1.5 INCH 3 PIECE BALL VALVE": "V-BV1-1/2\"3PC",
    "BALL VALVE 1": "FT-BV1\"3P",
    "1 INCH 3 PIECE BALL VALVE": "FT-BV1\"3P",
    "GEARMOTOR": "GM-W751.1KW31R",
    "W75": "GM-W751.1KW31R",
    "HELICAL GEAR": "FT-HG25T",
    "25T 15.942369HA": "FT-HG25T",
    "PRT203801036": "FT-HG25T",
    "PRT203801037": "FT-HG25T",
    "MOTOR ASSY": "GM-W751.1KW31R",
    "SPROCKET 26T": "SP-MSP26T1\"",
    "26SB75": "SP-MSP26T1\"",
    "16B-2": "SP-MSP26T1\"",
    "SPROCKET 13T": "SP-MSDS13TP1I",
    "SPROCKET 20T": "SP-MSDST20X15.87P",
    "PRT_2526_01_01_044": "SP-MSDST20X15.87P",
    "PRT_2526_01_01_043": "SP-MSDST20X15.87P",
    "PUMP": "PU-VLCLASSIV-XI-2-0223087",
    "PIAB": "PU-VLCLASSIV-XI-2-0223087",
    "PRESSURE GAUGE": "PN-GAUGE100MMD0.5",
    "PRESSURE GUAGE": "PN-GAUGE100MMD0.5",
    "FILTER REGULATOR AW4004": "PN-AW4004BG01",
    "AW40": "PN-AW4004BG01",
    "AIR REGULATOR": "PN-AW4004BG01",
    "LUBRICATOR AFJ4004": "PN-AFJ4004B5T",
    "AFJ40": "PN-AFJ4004B5T",
    "AIR FILTER": "PN-AFJ4004B5T",
    "FITTING KQ2H": "PN-KQ2H1204AS",
    "KQ2H": "PN-KQ2H1204AS",
    "PU PIPE 12": "PN-PP12M",
    "PU PIPE 10": "PN-PP10M",
    "PU PIPE 4": "PN-PP4M",
    "PVC HOSE 1": "H-PBFP01\"",
    "FLEXIBLE PIPE": "H-PBFP01\"",
    "HOSE CLAMP 1": "FT-HCLAMP1\"",
    "HOSE AND TUBE CLAMP": "FT-HCLAMP1\"",
    "LONG RADIUS BEND 33.4": "FT-LRB33.4",
    "LRB 90D 1\"": "FT-LRB33.4",
    "45D LONG RADIUS BEND O.D 33.4": "FT-LRB33.4",
    "90D LONG RADIUS BEND O.D 33.4": "FT-LRB33.4",
    "90D BEND OD 101.6": "FT-B101.6X2.1TH",
    "BEND OD 101.6": "FT-B101.6X2.1TH",
    "SMS UNION 101": "FT-SUM101.6M",
    "SUM PIPE 101.6": "FT-SUM101.6M",
    "CAP SEAL 30": "CAP-MSEAL30MM",
    "CAP SEAL 45": "CAP-MSEAL45MM",
    "MECHANICAL SEAL": "CAP-MSEAL30MM",
    "DUPLEX CHAIN": "SF-DC1",
    "1\" PITCH DUPLEX CHAIN": "SF-DC1"
}


def classify_rm_type(desc: str, pnum: str = "", moc: str = "") -> str:
    """Classifies a SolidWorks item into a standard Type of RM."""
    u_desc = (desc or "").upper()
    u_pnum = (pnum or "").upper()
    u_moc = (moc or "").upper()
    combined = f"{u_pnum} {u_desc}"
    
    # 1. Fasteners
    if any(k in combined for k in [
        "BOLT", "NUT", "WASHER", "STUD", "GRUB SCREW", "GURB SCREW",
        "ALLEN CAP", "CSK", "COUNTERSUNK", "BUTTON HEAD", "SCREW", "BLIND RIVET", "RIVET"
    ]):
        if "LEVELING BOLT" not in combined and "MOTOR TILTING" not in combined and "SCREW-CLOCKWISE" not in combined and "SCREW-ANTICLOCK" not in combined and not re.search(r'\bLOCK\s*NUT\b', combined):
            return "Raw Material-FASTENER"
        if any(k in combined for k in ["STUD M", "HEX NUT", "PLAIN WASHER", "SPRING WASHER"]):
            return "Raw Material-FASTENER"
        
    # 2. Rectangular / Square pipes
    if any(k in combined for k in ["TUBE, RECTANGULAR", "RECTANGULAR TUBE", "REC PIPE", "RHS"]):
        return "Raw Material-REC PIPE"
    if any(k in combined for k in ["TUBE, SQUARE", "SQ. PIPE", "SQ, PIPE", "SQUARE TUBE", "SQ PIPE", "SHS"]):
        return "Raw Material-SQ PIPE"
    m_sq_dims = re.match(r'^\s*(\d+(?:\.\d+)?)\s*[xX*]\s*(\d+(?:\.\d+)?)\s*[xX*]\s*(\d+(?:\.\d+)?)\s*$', u_desc)
    if m_sq_dims:
        d1, d2, d3 = float(m_sq_dims.group(1)), float(m_sq_dims.group(2)), float(m_sq_dims.group(3))
        if abs(d1 - d2) < 0.01 and d1 >= 20 and 0 < d3 <= 6 and d3 < d1:
            return "Raw Material-SQ PIPE"
        
    # 3. Angle
    if "ANGLE" in combined or "ISA ANGLE" in combined or re.search(r'\bISA\s*\d+', combined) or re.match(r'^L\s*\d+(?:\.\d+)?\s*[xX*]\s*\d+', u_desc):
        return "Raw Material-ISA ANGLE"

    # 3b. PU Pipes & Float Capsules are BOP items (must run before generic PIPE / PLATE)
    if "PU PIPE" in combined or "PU PNEUMATIC PIPE" in combined or "FLOAT CAPSULE" in combined:
        return "Raw Material-BOP"
        
    # 4. Round Pipes
    if ("ROUND PIPE" in combined or "PIPE O.D" in combined or ("PIPE" in combined and "SQ" not in combined and "TUBE" not in combined and "PU" not in combined)) and not any(k in combined for k in ["BKT", "BRACKET", "MT. BKT", "MOUNTING BKT"]):
        return "Raw Material-PIPE"
        
    # 5. Blocks (must run before UHMWPE/UHMW rod check so UHMWPE BLOCK is BLOCK, not ROD)
    if "BLOCK" in combined and "BEARING BLOCK" not in combined and "UCP" not in combined:
        return "Raw Material-BLOCK"

    # 6. Round Plates vs Rods
    if "ROUND PLATE" in combined or "PLATE DIA" in combined:
        return "Raw Material-PLATE"

    # Rods / Round bars
    if any(k in combined or k in u_moc for k in ["BRASS", "UHMW", "UHMWPE", "TEFLON", "PTFE"]):
        if "PLATE" not in combined and "SHEET" not in combined:
            return "Raw Material-ROD"

    if ("ROUND PLATE" not in combined and "PLATE DIA" not in combined) and ("ROD" in combined or "ROUND BAR" in combined or "ROUND DIA" in combined or "ROUND  DIA" in combined or "BRASS BUSH" in combined or "SCREW-CLOCKWISE" in combined or "SCREW-ANTICLOCK" in combined or re.search(r'^[Øø]\s*\d+(?:\.\d+)?\s*[xX*]\s*L\s*[-=]?\s*\d+', u_desc)):
        return "Raw Material-ROD"
        
    # 7. Square Bars
    if "SQ. BAR" in combined or "SQUARE BAR" in combined:
        return "Raw Material-SQ BAR"
        
    # 8. Check explicit BOP fittings/valves/bearings/seals/sensors before generic PLATE
    if any(k in combined for k in [
        "BEARING", "UCFL", "UCP", "CASTOR", "GLAND", "VALVE", "STRAINER", "SPROCKET", "MOTOR", "PUMP",
        "GAUGE", "GUAGE", "SEAL", "HMS5", "HOSE", "BEND", "UNION", "CLAMP", "CHAIN COUPLING", "ROLLER CHAIN",
        "FILTER", "REGULATOR", "LUBRICATOR", "LOCKING DEVICE", "LOCK WASHER", "LOCK NUT",
        "ABRAZADERA", "ENCLOSURE", "PUSH BUTTON", "SWITCH", "INDICATOR", "GEAR", "HELICAL",
        "WEAR STRIP", "WEARSTRIP", "UB01", "UB1", "PU-LAGGING", "LAGGING", "CHAIN WHEEL",
        "SLIP ON FLANGE", "90L ", "45L ", "REDUCER", "ELBOW", "OMRON", "SENSOR", "PT-100", "SYPHON", "SEW", "DARSHANA", "JUNCTION BOX",
        "FLOAT CAPSULE"
    ]) and not any(p in combined for p in ["PAD PLATE", "MTG PLATE", "MT. PLATE", "PLATE HOLDER"]):
        return "Raw Material-BOP"

    # 9. Plates, sheets, brackets, cleats, and trays
    if any(k in combined for k in ["PLATE", "SHEET", "CHECKER SHEET", "END PLATE", "FLANGE", "COVER", "HOPPER", "BKT", "BRACKET", "CLEAT", "TRAY", "FRAME", "DOOR", "CONE", "STIFFNER"]):
        return "Raw Material-PLATE"
        
    return "Raw Material-PLATE"


def match_item_code(rm_type: str, desc: str, thk: float = None, width: float = None, length: float = None, moc: str = "AISI 304", pnum: str = "") -> str:
    """Derives standard Item Code based on RM Type, dimensions, MOC, commercial stock rounding, and part number."""
    u_desc = (desc or "").upper()
    u_pnum = (pnum or "").upper()
    u_moc = (moc or "").upper()
    combined = re.sub(r'\s+', ' ', f"{u_pnum} {u_desc}").upper()
    is_ms = "MS" in u_moc or "MILD STEEL" in u_moc or "STEEL" in u_moc or "MS" in combined
    
    def _exact_master_rm(*candidates: str) -> str:
        """Return first candidate present in MASTER_RM or live ERPNext Item Master, or empty string."""
        for cand in candidates:
            if not cand:
                continue
            if cand in MASTER_RM:
                return cand
            if frappe and hasattr(frappe, "db") and frappe.db:
                try:
                    if frappe.db.exists("Item", {"name": cand, "disabled": 0}):
                        return cand
                except Exception:
                    pass
        return ""

    # 0. Check live ERPNext Item Master custom_design_pattern / exact item_name first
    if frappe and hasattr(frappe, "db") and frappe.db:
        try:
            u_desc_clean = (desc or "").strip().upper()
            u_pnum_clean = (pnum or "").strip().upper()
            if u_desc_clean:
                exact_name = frappe.db.get_value("Item", {"item_name": desc.strip(), "disabled": 0}, "name")
                if exact_name:
                    return exact_name
            pattern_items = frappe.get_all(
                "Item",
                filters={"disabled": 0, "custom_design_pattern": ["is", "set"]},
                fields=["name", "custom_design_pattern", "custom_rm_type"],
            )
            for pitm in pattern_items:
                if pitm.get("custom_rm_type") and rm_type and pitm["custom_rm_type"] != rm_type:
                    continue
                raw_pat = pitm.get("custom_design_pattern") or ""
                for pat in re.split(r'[\n,;]+', raw_pat):
                    p_up = pat.strip().upper()
                    if p_up and (p_up == u_desc_clean or (u_pnum_clean and p_up == u_pnum_clean)):
                        return pitm["name"]
        except Exception:
            pass

    # 1. BLOCK
    if rm_type == "Raw Material-BLOCK":
        if not is_ms:
            return ""
        if "233" in combined or (length and abs(length - 233) < 5):
            return "RM-MS233X143X38MM"
        return "RM-MS38X1500M"

    # 2. PLATE
    if rm_type == "Raw Material-PLATE":
        if "CHECKER" in combined or "CHEQUER" in combined:
            if is_ms:
                return "RM-MCS1220X3MM"
            if thk == 5:
                return "RM-SCP51220MM"
            return "RM-SCP31220M"
        if "SILICON" in u_moc or "SILICON" in combined or "REDSIS" in combined:
            if thk is None or thk <= 0:
                return ""
            if abs(thk - 3.0) < 0.05:
                return "RM-REDSIS1200X3M"
            if abs(thk - 10.0) < 0.05:
                return _exact_master_rm("RM-REDSIS1220X10MM")
            return ""
        if "UHMWPE" in combined or "UHMWPE" in u_moc or "UHMW" in u_moc:
            return "RM-US5X1220M"
        if "POLYCORBONAT" in u_moc or "POLYCARBONAT" in u_moc or "POLYCARBONATE" in combined:
            return "RM-PS2440X1220X5MM"
        if "TEFLON" in combined or "TEFLON" in u_moc or "PTFE" in combined or "PTFE" in u_moc:
            if thk is None or thk <= 0:
                return ""
            t_str = f"{thk:g}"
            return _exact_master_rm(f"RM-TS{t_str}X1000M", f"RM-TS{t_str}X1000MM")
        if any(k in u_moc for k in ["PE HIGH", "POLYAMIDE", "PUR", "RUBBER", "NYLON"]):
            return ""
            
        t = thk if thk is not None else None
        if t is None or t <= 0:
            return ""
        # Only match standard commercial sheet thicknesses (never 70, 520, 2510, etc.)
        if t not in [0.5, 0.8, 1.0, 1.2, 1.5, 2.0, 2.5, 3.0, 3.2, 4.0, 5.0, 6.0, 8.0, 10.0, 12.0, 14.0, 15.0, 16.0, 20.0, 25.0, 30.0]:
            return ""
        t_str = f"{t:g}"
        
        if is_ms:
            if t == 3: return "RM-MS3MMX1500MM"
            return f"RM-MS{t_str}X1500M"
        else:
            if t == 5: return "RM-SS5X1500"
            if t == 15: return "RM-SS15X3000M"
            return f"RM-SS{t_str}X1500M"
            
    # 3. SQUARE PIPE / RECTANGULAR PIPE
    elif rm_type == "Raw Material-REC PIPE":
        mrec = re.search(r'(\d+(?:\.\d+)?)\s*[xX*]\s*(\d+(?:\.\d+)?)\s*[xX*]\s*(\d+(?:\.\d+)?)', combined)
        if mrec:
            w1 = f"{float(mrec.group(1)):g}"
            w2 = f"{float(mrec.group(2)):g}"
            t = f"{float(mrec.group(3)):g}"
            return _exact_master_rm(f"RM-SSQP{w1}X{w2}X{t}M", f"RM-SSQP{w1}X{w2}X{t}MM")
        return ""

    elif rm_type == "Raw Material-SQ PIPE":
        if "RECTANGULAR" in combined or "RHS" in combined:
            return ""
        mw = re.search(r'(?:SQUARE|SQ[.,]?\s*PIPE|TUBE,?\s*SQUARE)\s*(\d+(?:\.\d+)?)\s*[xX*]\s*(\d+(?:\.\d+)?)\s*[xX*]\s*(\d+(?:\.\d+)?)', combined)
        mshs = re.search(r'(?:SHS|SQ[.,]?\s*PIPE)\s*(\d+(?:\.\d+)?)\s*[xX*]\s*(?:THK\s*[-=]?\s*)?(\d+(?:\.\d+)?)', combined)
        mplain = re.match(r'^\s*(\d+(?:\.\d+)?)\s*[xX*]\s*(\d+(?:\.\d+)?)\s*[xX*]\s*(\d+(?:\.\d+)?)\s*$', u_desc)
        if mw:
            w = int(round(float(mw.group(1))))
            t = int(round(float(mw.group(3))))
        elif mshs:
            w = int(round(float(mshs.group(1))))
            t = int(round(float(mshs.group(2))))
        elif mplain:
            w = int(round(float(mplain.group(1))))
            t = int(round(float(mplain.group(3))))
        elif width and thk:
            w = int(round(float(width)))
            t = int(round(float(thk)))
        else:
            return ""
        if is_ms:
            return _exact_master_rm(f"RM-MSSQP{w}X{t}M", f"RM-MSSQP{w}X{t}MM")
        return _exact_master_rm(f"RM-SSQP{w}X{t}M", f"RM-SSQP{w}X{t}MM")
        
    # 4. ANGLE
    elif rm_type == "Raw Material-ISA ANGLE":
        w = int(round(width or 40))
        t = int(round(thk or 3))
        if w not in [25, 30, 35, 40, 45, 50, 65, 75, 100]:
            return ""
        return f"RM-SA{w}X{t}M"
        
    # 5. ROUND PIPE (Standard Commercial Piping Sizes)
    elif rm_type == "Raw Material-PIPE":
        if "168.3" in u_desc or re.search(r'\b6\s*S(?:40|10)\b', u_desc) or (width and abs(width - 168.3) < 1):
            return "RM-P168.3X3.4THK"
        if "114" in u_desc or re.search(r'\b4\s*S(?:40|10)\b', u_desc) or (width and abs(width - 114) < 1):
            return "RM-SRP114X5M"
        if "101.6" in u_desc or (width and abs(width - 101.6) < 2):
            return "RM-SHP101.6X3.2"
        if re.search(r'\b73(?:\.03)?\b', u_desc) or re.search(r'\b2\.5\s*S(?:10|40)\b', u_desc) or (width and abs(width - 73) < 1):
            if is_ms or any(k in combined for k in ["SCH 40", "SCH-40", "THK-4", "THK 4"]):
                return "RM-MRP73X4M"
            return "RM-SRP73X5M"
        if re.search(r'\b60(?:\.3)?\b', u_desc) or re.search(r'\b2\s*(?:INCH|S10|S40)\b', u_desc) or (width and abs(width - 60) < 1):
            return "RM-SRP60.3X2.77MM" if "S10" in u_desc or "SCH 10" in u_desc else "RM-SRP60.3X3.91M"
        if "50.8" in u_desc or (width and abs(width - 50.8) < 1):
            return "RM-SHP50.8X1.65MM"
        if any(k in u_desc for k in ["48.3", "48.26", "OD-48", "OD 48"]) or re.search(r'\b1\.5\s*S(?:10|40)\b', u_desc) or (width and abs(width - 48.3) < 1):
            if "1.65" in combined or (thk and abs(thk - 1.65) < 0.1):
                return "RM-SRP48.3X1.65MM"
            return "RM-SRP48.3X2.77MM" if "S10" in u_desc or "SCH 10" in u_desc else "RM-SRP48X3M"
        if "33.4" in u_desc or re.search(r'\b1\s*S(?:10|40)\b', u_desc) or (width and abs(width - 33.4) < 1):
            return "RM-SRP33.4X3M"
        if "21.3" in u_desc or re.search(r'\b0\.5\s*S(?:10|40)\b', u_desc) or (width and abs(width - 21.3) < 1):
            return "RM-SRP21.3X2.11MM"
        return ""
        
    # 6. ROD (Exact Item Master Match — no aggressive rounding or synthetic codes)
    elif rm_type == "Raw Material-ROD":
        m_dia = re.search(r'(?:O\.?D\.?|DIA)\s*[-=]?\s*(\d+(?:\.\d+)?)', combined)
        if m_dia:
            d = float(m_dia.group(1))
        elif width or thk:
            d = float(width or thk)
        else:
            return "" # Dimensions missing in CAD export

        if d <= 0:
            return ""
        d_int = int(round(d)) if abs(d - round(d)) < 0.05 else None
        d_str = str(d_int) if d_int is not None else f"{d:g}"
        
        # Brass rod
        if "BRASS" in u_moc or "BRASS" in combined:
            return _exact_master_rm(f"RM-BR{d_str}M", f"RM-BR{d_str}MM")
            
        # Teflon / PTFE rod
        if any(k in combined or k in u_moc for k in ["TEFLON", "PTFE"]):
            return _exact_master_rm(
                f"RM-TRD{d_str}",
                f"RM-TRD-{d_str}",
                f"RM-TRD{d_str}M",
                f"RM-TRDIA{d_str}M",
            )
            
        # UHMWPE / UHMW rod
        if any(k in combined or k in u_moc for k in ["UHMWPE", "UHMW"]):
            return _exact_master_rm(
                f"RM-UR{d_str}M",
                f"RM-UR{d_str}MM",
                f"RM-UR{d_str}MX1000M",
                f"RM-UR{d_str}MX1000MM",
            )

        # Non-SS plastics / non-ferrous rods must never fall through to SS RM-SR*
        if any(k in u_moc or k in combined for k in ["PE HIGH", "HDPE", "POLYAMIDE", "NYLON", "PUR", "RUBBER", "SILICON", "ACETAL", "DELRIN", "PVC"]):
            return ""
            
        # Stainless Steel Rods: exact dia up to 25 mm; above 25 mm round up to next 5 mm stock (26-29->30, 30-34->35, etc.)
        if d <= 25:
            return _exact_master_rm(f"RM-SR{d_str}M", f"RM-SR{d_str}MM")
        d_stock = (int(math.floor(d)) // 5 + 1) * 5
        return _exact_master_rm(f"RM-SR{d_stock}M", f"RM-SR{d_stock}MM")
            
    # 7. SQUARE BAR
    elif rm_type == "Raw Material-SQ BAR":
        m_sb = re.search(r'(?:SQ\.?\s*BAR|SQUARE\s*BAR)\s*[-=]?\s*(\d+(?:\.\d+)?)', combined)
        s_val = float(m_sb.group(1)) if m_sb else (float(width or thk) if (width or thk) else None)
        if not s_val or s_val <= 0:
            return ""
        s_str = str(int(round(s_val))) if abs(s_val - round(s_val)) < 0.05 else f"{s_val:g}"
        return _exact_master_rm(f"RM-SB{s_str}M", f"RM-SB{s_str}MM")
        
    # 8. FASTENERS
    elif rm_type == "Raw Material-FASTENER":
        # Extract M-size and bolt length ONLY from u_desc (never from drawing numbers like KMPL-2490-11)
        m_match = re.search(r'\bM(\d+)\b', u_desc, re.I) or re.search(r'M(\d+)(?:[xX\s\-]|\b)', u_desc, re.I)
        if not m_match:
            m_match = re.search(r'\bM(\d+)\b', combined, re.I) or re.search(r'M(\d+)(?:[xX\s\-]|\b)', combined, re.I)
        m_num = m_match.group(1) if m_match else "8"
        m_size = f"M{m_num}"
        
        l_match = re.search(r'(?:\bL|X\s*L)\s*[-=]?\s*(\d+)', u_desc, re.I)
        if not l_match:
            m_x = re.search(r'M\d+\s*[xX]\s*(?:L\s*[-=]?\s*)?(\d+)(?:\.\d+)?', u_desc, re.I)
            if m_x and int(m_x.group(1)) >= 6:
                l_match = m_x
        l_val = l_match.group(1) if l_match else None
        if not l_val and length:
            try:
                l_float = float(length)
                if l_float >= 6:
                    l_val = str(int(round(l_float)))
            except:
                pass

        candidates = []
        if any(k in combined for k in ["BUTTON HEAD", "BHB"]):
            if l_val:
                candidates = [f"F-BHBM{m_num}X{l_val}", f"F-BHB{m_num}X{l_val}"]
            candidates.extend([f"F-BHBM{m_num}", f"F-BHB{m_size}"])
        elif any(k in combined for k in ["CSK", "COUNTERSUNK"]):
            if l_val:
                candidates = [f"F-ALCSKB{m_num}X{l_val}", f"F-ALCSKB{m_num}X{l_val}MM", f"F-CSKSL{m_num}X{l_val}MM"]
            candidates.append(f"F-ALCSKB{m_num}")
        elif any(k in combined for k in ["HEX BOLT", "HEX HEAD BOLT"]) or ("BOLT" in combined and "NUT" in combined):
            if l_val:
                candidates = [f"F-HB{m_size}X{l_val}", f"F-HB{m_num}X{l_val}", f"F-HBM{m_num}X{l_val}"]
            candidates.extend([f"F-HB{m_size}", f"F-HBM{m_num}"])
        elif "NYLOCK" in combined:
            candidates = [f"F-HNNYM{m_num}", f"F-HNNY{m_size}"]
        elif "HEX NUT" in combined or "NUT" in combined:
            candidates = [f"F-HN{m_size}", f"F-HNM{m_num}"]
        elif "SPRING WASHER" in combined or "SWM" in combined:
            candidates = [f"F-SW{m_size}", f"F-SWM{m_num}"]
        elif "WASHER" in combined or "PWM" in combined:
            candidates = [f"F-PW{m_size}", f"F-PWM{m_num}"]
        elif "STUD" in combined:
            candidates = [f"F-ST{m_size}", f"F-STM{m_num}"]
        elif any(k in combined for k in ["GRUB", "GURB"]):
            if l_val:
                candidates = [f"F-GS{m_num}X{l_val}", f"F-GS{m_num}X{l_val}MM", f"F-GS{m_num}X{l_val}M"]
            candidates.append(f"F-GS{m_num}")
        elif "HEX" in combined or "BOLT" in combined:
            if l_val:
                candidates = [f"F-HB{m_size}X{l_val}", f"F-HB{m_num}X{l_val}", f"F-HBM{m_num}X{l_val}"]
            candidates.extend([f"F-HB{m_size}", f"F-HBM{m_num}"])
        elif "RIVET" in combined:
            return ""
        else:
            if l_val:
                candidates = [f"F-ALB{m_size}X{l_val}", f"F-ALB{m_num}X{l_val}"]
            candidates.append(f"F-ALB{m_size}")

        for c in candidates:
            if not c:
                continue
            if c in MASTER_FASTENERS:
                return c
            if frappe and hasattr(frappe, "db") and frappe.db:
                try:
                    if frappe.db.exists("Item", {"name": c, "disabled": 0}):
                        return c
                except Exception:
                    pass
        return ""
        
    # 9. BOP
    elif rm_type == "Raw Material-BOP":
        if "ABRAZADERA" in combined or ("HOSE" in combined and "CLAMP" in combined):
            return "FT-HCLAMP1\""
        if "UB01" in combined or "UB1" in combined or "2503" in combined:
            return "ST-UWS2503G"
        if "UCFL 208" in combined or "UCFL208" in combined or "UCFL-208" in combined or ("UCFL" in combined and "208" in combined):
            return "BE-CFL208TH"
        if "UCFL 205" in combined or "UCFL205" in combined or "UCFL-205" in combined or ("UCFL" in combined and "205" in combined):
            return ""
        if "UCFL 206" in combined or "UCFL206" in combined or "UCFL-206" in combined or "FLANGE BLOCK BEARING" in combined:
            return "BE-UCFL206"
        if "UCP 215" in combined or "UCP215" in combined or "UCP-215" in combined:
            return "BE-CP215NTN"
        if "65X100X10" in combined.replace(" ", ""):
            return "RB-S65X100X10M"
        if "CR8018" in combined or "CHAIN COUPLING" in combined:
            return "C-CC8018HK"
        if "STRAINER" in combined and "40NB" in combined:
            return "FT-YTYPE SV40NB"
        if "GLOBE VALVE" in combined and "40NB" in combined:
            return "V-GLV1.5\"40M"
        if "ECC REDUCER" in combined and "6" in combined and "2.5" in combined:
            return "FT-ECCR6\"X2.5\"NB"
        if "CASTOR" in combined and not any(p in combined for p in ["PLATE", "BKT", "BRACKET", "FRAME"]):
            return "HW-TWWB42140K"
        if "PU PIPE" in combined or "PU PNEUMATIC PIPE" in combined:
            m_pu = re.search(r'(?:O\.?D\.?|DIA|PIPE)\s*[-=]?\s*(\d+(?:\.\d+)?)', combined)
            pu_dia = float(m_pu.group(1)) if m_pu else (float(width) if width else None)
            if pu_dia is not None:
                if abs(pu_dia - 10) < 0.2: return "PN-PP10M"
                if abs(pu_dia - 12) < 0.2: return "PN-PP12M"
                if abs(pu_dia - 4) < 0.2: return "PN-PP4M"
            return ""
        if "FLOAT CAPSULE" in combined:
            return ""

        if frappe and hasattr(frappe, "db") and frappe.db:
            try:
                db_item = frappe.db.get_value(
                    "Item",
                    {"custom_design_pattern": ["like", f"%{desc.strip()}%"], "disabled": 0},
                    "name"
                )
                if not db_item:
                    db_item = frappe.db.get_value(
                        "Item",
                        {"item_name": desc.strip(), "disabled": 0},
                        "name"
                    )
                if db_item:
                    return db_item
            except Exception:
                pass

        for k, v in BOP_CATALOG.items():
            if k in combined:
                return v

        if u_desc in MASTER_BOP:
            return MASTER_BOP[u_desc]["code"]
        if u_pnum in MASTER_BOP:
            return MASTER_BOP[u_pnum]["code"]
            
        tokens = [w for w in re.split(r'[\s,\-_/]+', combined) if len(w) > 2 and w not in ["MAKE", "NOS", "FOR", "AND", "TYPE", "PART", "ASSY"]]
        if len(tokens) >= 3 and "TEMPERATURE SENSOR" not in u_desc:
            for m_desc, m_info in MASTER_BOP.items():
                if all(tok in m_desc for tok in tokens):
                    return m_info["code"]
                    
        return ""
        
    return ""


def get_standard_sheet_weight(item_code: str) -> float:
    """Returns standard full sheet weight for plate item codes (live Item Master first)."""
    if frappe and hasattr(frappe, "db") and frappe.db and item_code:
        try:
            wt = frappe.db.get_value("Item", item_code, "custom_full_sheet_weight")
            if wt and float(wt) > 0:
                return float(wt)
        except Exception:
            pass
    if item_code in STD_SHEET_WEIGHTS:
        return STD_SHEET_WEIGHTS[item_code]
    return DEFAULT_SHEET_WEIGHTS.get(item_code, 108.41)


def get_master_item_description(item_code: str) -> str:
    """Returns canonical Master Item Description (live ERPNext Item.item_name first, then KMPL Master JSON)."""
    code = (item_code or "").strip()
    if not code:
        return ""
    if frappe and hasattr(frappe, "db") and frappe.db:
        try:
            db_name = frappe.db.get_value("Item", code, "item_name")
            if db_name:
                return str(db_name).strip()
        except Exception:
            pass
    for catalog in (MASTER_RM, MASTER_FASTENERS, MASTER_SHEETS):
        entry = catalog.get(code)
        if isinstance(entry, dict) and entry.get("desc"):
            return str(entry["desc"]).strip()
    if code in MASTER_BOP_BY_CODE:
        return str(MASTER_BOP_BY_CODE[code]).strip()
    return ""
