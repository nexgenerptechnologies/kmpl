import os
import json
try:
    import frappe
    from frappe.model.document import Document
    from frappe.utils.file_manager import get_file_path, save_file
except ImportError:
    # Allow running outside Frappe for testing
    frappe = None
    class Document:
        pass

from kmpl.utils.bom_parser import parse_solidworks_bom
from kmpl.utils.weight_calculator import compile_summary, calculate_item_weight
from kmpl.utils.excel_exporter import export_final_bom_excel, export_master_data_excel
from kmpl.utils.item_matcher import MASTER_RM, MASTER_FASTENERS, MASTER_BOP, MASTER_SHEETS


class DesignBOMCompiler(Document):
    def validate(self):
        self.calculate_totals()

    def calculate_totals(self):
        tot_wt = 0.0
        for itm in self.get("items", []):
            if itm.total_weight:
                tot_wt += float(itm.total_weight)
        self.total_weight_kg = round(tot_wt, 2)
        self.total_items_count = len(self.get("items", []))

    @frappe.whitelist()
    def compile_bom(self):
        """
        Parses uploaded SolidWorks BOM, auto-fills detailed items and summary.
        """
        if not self.design_bom_file:
            frappe.throw("Please attach the SolidWorks Design BOM Excel file first.")

        # Resolve file path in Frappe
        file_path = get_file_path(self.design_bom_file)
        if not os.path.exists(file_path):
            file_doc = frappe.get_doc("File", {"file_url": self.design_bom_file})
            file_path = file_doc.get_full_path()

        # Parse SolidWorks BOM
        bom_header, bom_items = parse_solidworks_bom(file_path, default_po_qty=self.po_qty or 1)

        # Sync P.O Qty. from Excel if explicitly provided in the Excel sheet
        if bom_header.get("po_qty"):
            self.po_qty = float(bom_header["po_qty"])

        # Update metadata if blank
        if not self.project_no and bom_header.get("project_no"):
            self.project_no = bom_header["project_no"]
        if not self.equipment_name and bom_header.get("equipment_name"):
            self.equipment_name = bom_header["equipment_name"]
        if not self.bom_name:
            self.bom_name = self.equipment_name

        # Populate Items table
        self.set("items", [])
        for row in bom_items:
            self.append("items", {
                "category": row.get("category", "C"),
                "rm_type": row.get("rm_type"),
                "dwg_no": row.get("dwg_no"),
                "item_code": row.get("item_code"),
                "description": row.get("description"),
                "length": row.get("length"),
                "width": row.get("width"),
                "thk": str(row.get("thk")) if row.get("thk") is not None else None,
                "unit_qty": row.get("unit_qty", 1),
                "unit_weight": row.get("unit_weight"),
                "total_weight": row.get("total_weight"),
                "moc": row.get("moc", "AISI 304"),
                "unit": row.get("unit", "Kg"),
                "remarks": str(row.get("remarks")) if row.get("remarks") is not None else None,
                "sw_length": row.get("sw_length") or "",
                "sw_bbl": row.get("sw_bbl") or "",
                "sw_bbw": row.get("sw_bbw") or "",
                "sw_thk": row.get("sw_thk") or "",
                "sw_material": row.get("sw_material") or "",
            })

        # Generate and populate Summary table
        self._rebuild_summary_from_items()

        self.status = "Compiled"
        self.calculate_totals()
        self.save()
        unmatched_cnt = len(self.get_unmatched_items())
        frappe.msgprint(f"BOM compiled successfully: {len(self.items)} items, {len(self.summary_items)} summary rows.")
        return {"unmatched_count": unmatched_cnt}

    def _unmatched_group_key(self, itm):
        return json.dumps([
            (itm.get("description") or "").strip(),
            (itm.get("rm_type") or "").strip(),
            round(float(itm.get("length") or 0), 3),
            round(float(itm.get("width") or 0), 3),
            str(itm.get("thk") or "").strip(),
            (itm.get("moc") or "").strip(),
        ])

    def _rebuild_summary_from_items(self):
        bom_items = []
        for d in self.get("items", []):
            thk_val = None
            if d.thk not in (None, ""):
                try:
                    thk_val = float(d.thk)
                except Exception:
                    thk_val = d.thk
            bom_items.append({
                "idx": d.idx,
                "category": d.category or "C",
                "rm_type": d.rm_type or "",
                "dwg_no": d.dwg_no or "",
                "item_code": d.item_code or "",
                "description": d.description or "",
                "length": d.length,
                "width": d.width,
                "thk": thk_val,
                "unit_qty": d.unit_qty or 1,
                "unit_weight": d.unit_weight,
                "total_weight": d.total_weight,
                "moc": d.moc or "AISI 304",
                "unit": d.unit or "Kg",
                "remarks": d.remarks,
            })

        summary_rows = compile_summary(
            bom_items,
            project_no=self.project_no or "2559-01",
            po_qty=float(self.po_qty or 1.0),
        )
        self.set("summary_items", [])
        for srow in summary_rows:
            s_rm_type = srow.get("rm_type") or ""
            s_wt = srow.get("weight_kg")
            s_u_wt = srow.get("unit_weight")
            if s_rm_type in ["Raw Material-FASTENER", "Raw Material-BOP"]:
                if ("BOLT" in (srow.get("description") or "").upper() or "SCREW" in (srow.get("description") or "").upper()) and s_wt:
                    try:
                        s_wt = float(s_wt)
                    except Exception:
                        s_wt = None
                    s_u_wt = None
                else:
                    s_wt = None
                    s_u_wt = None

            self.append("summary_items", {
                "project_no": self.project_no,
                "category": srow.get("category", "C"),
                "item_code": srow.get("item_code"),
                "rm_type": s_rm_type,
                "description": srow.get("description"),
                "thk_mm": str(srow.get("thk_mm")) if srow.get("thk_mm") is not None else None,
                "weight_kg": s_wt,
                "unit_weight": s_u_wt,
                "general_description": srow.get("general_description"),
                "length_qty": srow.get("length_qty"),
                "unit": srow.get("unit"),
                "moc": srow.get("moc", "AISI 304")
            })

    @frappe.whitelist()
    def get_unmatched_items(self):
        """Returns grouped list of BOM items missing Item Code or Type of RM."""
        # Fallback lookup from attached SW Excel if BOM was compiled before sw_* fields were stored
        sw_fallback = {}
        needs_fallback = any(
            not (itm.get("item_code") and itm.get("rm_type"))
            and not any(itm.get(f) for f in ("sw_length", "sw_bbl", "sw_bbw", "sw_thk", "sw_material"))
            for itm in self.get("items", [])
        )
        if needs_fallback and self.design_bom_file:
            try:
                file_path = get_file_path(self.design_bom_file)
                if not os.path.exists(file_path):
                    file_doc = frappe.get_doc("File", {"file_url": self.design_bom_file})
                    file_path = file_doc.get_full_path()
                _, parsed = parse_solidworks_bom(file_path, default_po_qty=self.po_qty or 1)
                for p in parsed:
                    key = ((p.get("description") or "").strip().upper(), (p.get("dwg_no") or "").strip().upper())
                    if key not in sw_fallback:
                        sw_fallback[key] = p
            except Exception:
                pass

        groups = {}
        order = []
        for idx, itm in enumerate(self.get("items", []), 1):
            has_code = bool((itm.get("item_code") or "").strip())
            has_rm = bool((itm.get("rm_type") or "").strip())
            if has_code and has_rm:
                continue
            gkey = self._unmatched_group_key(itm)
            if gkey not in groups:
                fb = sw_fallback.get(((itm.get("description") or "").strip().upper(), (itm.get("dwg_no") or "").strip().upper()), {})
                groups[gkey] = {
                    "group_key": gkey,
                    "sn_list": [],
                    "occurrences": 0,
                    "dwg_no": itm.get("dwg_no") or "",
                    "description": itm.get("description") or "",
                    "sw_length": itm.get("sw_length") or fb.get("sw_length") or "",
                    "sw_bbl": itm.get("sw_bbl") or fb.get("sw_bbl") or "",
                    "sw_bbw": itm.get("sw_bbw") or fb.get("sw_bbw") or "",
                    "sw_thk": itm.get("sw_thk") or fb.get("sw_thk") or "",
                    "sw_material": itm.get("sw_material") or fb.get("sw_material") or itm.get("moc") or "",
                    "rm_type": itm.get("rm_type") or "",
                    "length": itm.get("length"),
                    "width": itm.get("width"),
                    "thk": itm.get("thk") or "",
                    "moc": itm.get("moc") or "",
                    "master_item": itm.get("item_code") or "",
                }
                order.append(gkey)
            groups[gkey]["occurrences"] += 1
            groups[gkey]["sn_list"].append(str(itm.get("idx") or idx))

        result = []
        for k in order:
            g = groups[k]
            g["sn_display"] = ", ".join(g.pop("sn_list")[:5]) + ("..." if g["occurrences"] > 5 else "")
            result.append(g)
        return result

    @frappe.whitelist()
    def get_master_item_options(self):
        """Returns searchable 'CODE | Description | RM Type' options from live ERPNext Items + KMPL Master JSON."""
        options = []
        seen = set()

        # 1. Live ERPNext Items with KMPL custom_rm_type set (or standard KMPL prefixes)
        live_items = frappe.get_all(
            "Item",
            filters={"disabled": 0},
            fields=["name", "item_name", "custom_rm_type"],
            order_by="custom_rm_type desc, name asc",
            limit_page_length=0,
        )
        for itm in live_items:
            code = itm.get("name") or ""
            rm_t = itm.get("custom_rm_type") or ""
            if rm_t or code.startswith(("RM-", "F-", "PN-", "BE-", "EL-", "FT-", "V-", "SP-", "GM-", "PU-", "RB-", "HW-", "ST-", "SF-", "C-", "CO-", "CAP-", "H-", "ECO-")):
                label = f"{code} | {itm.get('item_name') or code}" + (f" ({rm_t})" if rm_t else "")
                options.append(label)
                seen.add(code)

        # 2. Fallback from KMPL Master JSON catalogs
        for code, info in MASTER_RM.items():
            if code not in seen:
                desc = info.get("gen_desc") or info.get("desc") or code
                rm_t = info.get("rm_type") or ""
                options.append(f"{code} | {desc}" + (f" ({rm_t})" if rm_t else ""))
                seen.add(code)
        for code, info in MASTER_FASTENERS.items():
            if code not in seen:
                desc = info.get("desc") or code
                options.append(f"{code} | {desc} (Raw Material-FASTENER)")
                seen.add(code)
        for _, info in MASTER_BOP.items():
            code = info.get("code") or ""
            if code and code not in seen:
                desc = info.get("desc") or code
                options.append(f"{code} | {desc} (Raw Material-BOP)")
                seen.add(code)

        return options

    @frappe.whitelist()
    def resolve_unmatched_items(self, resolutions, remember=1):
        """Applies user-selected Master Items to matching BOM rows and rebuilds Summary."""
        if isinstance(resolutions, str):
            resolutions = json.loads(resolutions)

        res_map = {}
        for r in (resolutions or []):
            gkey = r.get("group_key")
            raw_sel = (r.get("master_item") or "").strip()
            m_item = raw_sel.split("|")[0].strip() if raw_sel else ""
            if gkey and m_item:
                res_map[gkey] = m_item

        if not res_map:
            return len(self.get_unmatched_items())

        remember_flag = int(remember or 0) == 1
        item_cache = {}
        for m_code in set(res_map.values()):
            db_info = frappe.db.get_value(
                "Item",
                m_code,
                ["name", "item_name", "custom_rm_type", "custom_moc", "stock_uom", "custom_design_pattern"],
                as_dict=True,
            )
            if not db_info:
                # Check KMPL Master JSON catalogs if not yet in tabItem
                if m_code in MASTER_RM:
                    j = MASTER_RM[m_code]
                    db_info = {"name": m_code, "item_name": j.get("gen_desc") or j.get("desc"), "custom_rm_type": j.get("rm_type"), "custom_moc": "AISI 304"}
                elif m_code in MASTER_FASTENERS:
                    j = MASTER_FASTENERS[m_code]
                    db_info = {"name": m_code, "item_name": j.get("desc"), "custom_rm_type": "Raw Material-FASTENER", "custom_moc": j.get("moc") or "AISI 304"}
                else:
                    for _, j in MASTER_BOP.items():
                        if j.get("code") == m_code:
                            db_info = {"name": m_code, "item_name": j.get("desc"), "custom_rm_type": "Raw Material-BOP", "custom_moc": "AISI 304"}
                            break
            item_cache[m_code] = db_info

        remembered_patterns = {}
        for itm in self.get("items", []):
            gkey = self._unmatched_group_key(itm)
            if gkey not in res_map:
                continue
            m_code = res_map[gkey]
            m_info = item_cache.get(m_code)
            if not m_info:
                continue
            orig_desc = (itm.get("description") or "").strip()
            itm.item_code = m_code
            if m_info.get("item_name"):
                itm.description = m_info["item_name"]
            if m_info.get("custom_rm_type"):
                itm.rm_type = m_info["custom_rm_type"]
            if not itm.get("moc") and m_info.get("custom_moc"):
                itm.moc = m_info["custom_moc"]
            itm.master_correction = f'Item Name Corrected (SW: "{orig_desc}" -> {m_code})'

            if not itm.get("unit_weight") and itm.get("rm_type") not in ["Raw Material-FASTENER", "Raw Material-BOP"]:
                try:
                    t_num = float(itm.thk) if itm.thk not in (None, "") else None
                except Exception:
                    t_num = None
                wt = calculate_item_weight(itm.rm_type, itm.length, itm.width, t_num, itm.moc or "AISI 304", m_code, orig_desc)
                if wt and wt > 0:
                    itm.unit_weight = wt
                    itm.total_weight = round(float(itm.unit_qty or 1) * wt, 3)

            if remember_flag and orig_desc and frappe.db.exists("Item", m_code):
                remembered_patterns.setdefault(m_code, set()).add(orig_desc)

        for m_code, new_pats in remembered_patterns.items():
            existing = (item_cache.get(m_code, {}).get("custom_design_pattern") or "").strip()
            existing_lines = {p.strip().upper() for p in existing.splitlines() if p.strip()}
            to_add = [p for p in sorted(new_pats) if p.upper() not in existing_lines]
            if to_add:
                updated = (existing + "\n" + "\n".join(to_add)).strip() if existing else "\n".join(to_add)
                frappe.db.set_value("Item", m_code, "custom_design_pattern", updated)

        self._rebuild_summary_from_items()
        self.calculate_totals()
        self.save()
        return len(self.get_unmatched_items())

    @frappe.whitelist()
    def create_master_item(self, item_data):
        """Creates a new ERPNext Item with KMPL Master fields directly from the BOM popup."""
        if isinstance(item_data, str):
            item_data = json.loads(item_data)

        item_code = (item_data.get("item_code") or "").strip()
        item_name = (item_data.get("item_name") or "").strip()
        if not item_code or not item_name:
            frappe.throw("Item Code and Item Name are required.")
        if frappe.db.exists("Item", item_code):
            frappe.throw(f"Item <b>{item_code}</b> already exists in Item Master.")

        doc = frappe.get_doc({
            "doctype": "Item",
            "item_code": item_code,
            "item_name": item_name,
            "item_group": item_data.get("item_group") or "Raw Material",
            "stock_uom": item_data.get("stock_uom") or "Kg",
            "is_stock_item": 1,
            "custom_rm_type": item_data.get("custom_rm_type") or "",
            "custom_thickness_size": item_data.get("custom_thickness_size") or "",
            "custom_moc": item_data.get("custom_moc") or "AISI 304",
            "custom_full_sheet_weight": float(item_data.get("custom_full_sheet_weight") or 0) or None,
            "custom_weight_per_meter": float(item_data.get("custom_weight_per_meter") or 0) or None,
            "custom_design_pattern": item_data.get("custom_design_pattern") or "",
        })
        doc.insert(ignore_permissions=True)
        frappe.db.commit()
        return {
            "item_code": doc.name,
            "item_name": doc.item_name,
            "custom_rm_type": doc.custom_rm_type,
        }

    @frappe.whitelist()
    def export_excel(self):
        """
        Generates formatted 001FINAL-PARTS BOMDF style Excel file and returns download URL.
        Blocked until all unmatched items are resolved.
        """
        if not self.items:
            frappe.throw("No items to export. Please compile the BOM first.")

        unmatched = self.get_unmatched_items()
        if unmatched:
            frappe.throw(
                f"Cannot download Final Excel: {len(unmatched)} unmatched item group(s) still have missing Item Code or Type of RM. "
                "Please resolve all items in the 'Resolve Unmatched Items' popup first."
            )

        site_path = frappe.get_site_path()
        out_filename = f"{self.project_no or 'BOM'}-FINAL-PARTS-BOM.xlsx"
        out_path = os.path.join(site_path, "public", "files", out_filename)

        header_dict = {
            "project_no": self.project_no or "2559-01",
            "equipment_name": self.equipment_name or "Continuous Trail",
            "bom_name": self.bom_name or self.equipment_name,
            "bom_date": str(self.bom_date or "23.09.2026"),
            "po_qty": self.po_qty or 1,
            "unit": self.unit or "Nos."
        }

        bom_items_data = [d.as_dict() for d in self.items]
        summary_items_data = [d.as_dict() for d in self.summary_items]

        export_final_bom_excel(out_path, header_dict, bom_items_data, summary_items_data)

        # Save as Frappe File
        with open(out_path, "rb") as f:
            file_doc = save_file(out_filename, f.read(), self.doctype, self.name, is_private=0)

        self.status = "Exported"
        self.save()
        return file_doc.file_url

    @frappe.whitelist()
    def create_erpnext_bom(self):
        """
        Automatically creates standard ERPNext Items and Manufacturing BOM.
        """
        if not frappe.db.exists("DocType", "BOM"):
            frappe.throw("ERPNext Manufacturing module (BOM) is not installed.")

        # Ensure main item exists
        main_item_code = f"PROJ-{self.project_no}"
        if not frappe.db.exists("Item", main_item_code):
            main_item = frappe.get_doc({
                "doctype": "Item",
                "item_code": main_item_code,
                "item_name": self.equipment_name or main_item_code,
                "item_group": "Products",
                "is_stock_item": 1,
                "include_item_in_manufacturing": 1,
                "stock_uom": self.unit or "Nos"
            })
            main_item.insert(ignore_permissions=True)

        # Ensure raw materials and BOP items exist in Item Master
        for row in self.items:
            if not row.item_code:
                continue
            if not frappe.db.exists("Item", row.item_code):
                itm = frappe.get_doc({
                    "doctype": "Item",
                    "item_code": row.item_code,
                    "item_name": row.description or row.item_code,
                    "item_group": "Raw Material" if "Raw Material" in (row.rm_type or "") else "Bought Out Parts",
                    "is_stock_item": 1,
                    "stock_uom": row.unit or "Nos",
                    "custom_rm_type": row.rm_type,
                    "custom_thickness_size": str(row.thk or ""),
                    "custom_moc": row.moc or "AISI 304",
                    "custom_design_pattern": row.description
                })
                itm.insert(ignore_permissions=True)

        # Create ERPNext BOM
        bom_doc = frappe.get_doc({
            "doctype": "BOM",
            "item": main_item_code,
            "quantity": self.po_qty or 1,
            "is_active": 1,
            "is_default": 1,
            "with_operations": 0,
            "items": []
        })

        for row in self.items:
            if not row.item_code:
                continue
            bom_doc.append("items", {
                "item_code": row.item_code,
                "qty": row.unit_qty or 1,
                "uom": row.unit or "Nos",
                "stock_uom": row.unit or "Nos",
                "description": row.description
            })

        bom_doc.insert(ignore_permissions=True)
        self.status = "Synced with ERPNext"
        self.save()
        frappe.msgprint(f"ERPNext BOM <b>{bom_doc.name}</b> created successfully!")
        return bom_doc.name

    @frappe.whitelist()
    def download_master_data(self):
        """Exports complete ERPNext Item Master."""
        master_items = frappe.get_all(
            "Item",
            filters={"disabled": 0},
            fields=[
                "name", "item_code", "item_name", "item_group", "stock_uom",
                "custom_rm_type", "custom_thickness_size", "custom_moc",
                "custom_full_sheet_weight", "custom_weight_per_meter", "custom_design_pattern"
            ],
            order_by="item_code asc",
            limit_page_length=0,
        )
        site_path = frappe.get_site_path()
        out_filename = "Item-Master.xlsx"
        out_path = os.path.join(site_path, "public", "files", out_filename)
        export_master_data_excel(out_path, master_items)
        with open(out_path, "rb") as f:
            file_doc = save_file(out_filename, f.read(), self.doctype, self.name, is_private=0)
        return file_doc.file_url

    @frappe.whitelist()
    def download_kmpl_master(self):
        """Exports complete KMPL Master Data (kmpl_master_data.json + live KMPL-configured Items)."""
        kmpl_items = []
        seen = set()

        live_kmpl = frappe.get_all(
            "Item",
            filters={"disabled": 0, "custom_rm_type": ["is", "set"]},
            fields=[
                "name", "item_code", "item_name", "item_group", "stock_uom",
                "custom_rm_type", "custom_thickness_size", "custom_moc",
                "custom_full_sheet_weight", "custom_weight_per_meter", "custom_design_pattern"
            ],
            order_by="custom_rm_type asc, item_code asc",
            limit_page_length=0,
        )
        for itm in live_kmpl:
            code = itm.get("item_code") or itm.get("name")
            if code:
                kmpl_items.append(itm)
                seen.add(code)

        for code, info in MASTER_SHEETS.items():
            if code not in seen:
                kmpl_items.append({
                    "item_code": code,
                    "item_name": info.get("desc") or code,
                    "item_group": "Raw Material",
                    "stock_uom": "Kg",
                    "custom_rm_type": "Raw Material-PLATE",
                    "custom_thickness_size": info.get("thk") or "",
                    "custom_moc": info.get("moc") or "AISI 304",
                    "custom_full_sheet_weight": info.get("full_sheet_weight"),
                    "custom_design_pattern": info.get("gen_desc") or "",
                })
                seen.add(code)

        for code, info in MASTER_RM.items():
            if code not in seen:
                kmpl_items.append({
                    "item_code": code,
                    "item_name": info.get("desc") or code,
                    "item_group": "Raw Material",
                    "stock_uom": "Kg",
                    "custom_rm_type": info.get("rm_type") or "",
                    "custom_thickness_size": info.get("thk") or "",
                    "custom_moc": "AISI 304",
                    "custom_design_pattern": info.get("gen_desc") or "",
                })
                seen.add(code)

        for code, info in MASTER_FASTENERS.items():
            if code not in seen:
                kmpl_items.append({
                    "item_code": code,
                    "item_name": info.get("desc") or code,
                    "item_group": "Fasteners",
                    "stock_uom": "Nos",
                    "custom_rm_type": "Raw Material-FASTENER",
                    "custom_thickness_size": info.get("size") or "",
                    "custom_moc": info.get("moc") or "AISI 304",
                    "custom_design_pattern": info.get("desc") or "",
                })
                seen.add(code)

        for _, info in MASTER_BOP.items():
            code = info.get("code") or ""
            if code and code not in seen:
                kmpl_items.append({
                    "item_code": code,
                    "item_name": info.get("desc") or code,
                    "item_group": info.get("group") or "BOP",
                    "stock_uom": "Nos",
                    "custom_rm_type": "Raw Material-BOP",
                    "custom_design_pattern": info.get("desc") or "",
                })
                seen.add(code)

        site_path = frappe.get_site_path()
        out_filename = "KMPL-Master-Data.xlsx"
        out_path = os.path.join(site_path, "public", "files", out_filename)
        export_master_data_excel(out_path, kmpl_items)
        with open(out_path, "rb") as f:
            file_doc = save_file(out_filename, f.read(), self.doctype, self.name, is_private=0)
        return file_doc.file_url

    @frappe.whitelist()
    def setup_item_custom_fields(self):
        """
        Manually triggers the creation of KMPL custom fields on Item master directly from the UI.
        """
        from kmpl.patches.v1_0.add_item_custom_fields import execute as setup_fields
        setup_fields()
        frappe.msgprint("KMPL Custom Fields verified and created on Item DocType! Please reload your Item page.")
        return True
