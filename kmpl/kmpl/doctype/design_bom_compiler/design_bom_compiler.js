frappe.ui.form.on('Design BOM Compiler', {
    refresh: function(frm) {
        if (!frm.is_new()) {
            // Button: Compile BOM
            frm.add_custom_button(__('Compile BOM'), function() {
                frappe.confirm(
                    __('This will parse the attached SolidWorks BOM and regenerate items and summary. Proceed?'),
                    function() {
                        frm.call({
                            method: 'compile_bom',
                            doc: frm.doc,
                            freeze: true,
                            freeze_message: __('Compiling SolidWorks BOM and generating summary...'),
                            callback: function(r) {
                                frm.reload_doc().then(() => {
                                    if (r.message && r.message.unmatched_count > 0) {
                                        open_unmatched_dialog(frm);
                                    }
                                });
                            }
                        });
                    }
                );
            }).addClass('btn-primary');

            // Button: Resolve Unmatched Items & Export Final Excel
            if (frm.doc.items && frm.doc.items.length > 0) {
                const unmatched_rows = (frm.doc.items || []).filter(d => !d.item_code || !d.rm_type);
                if (unmatched_rows.length > 0) {
                    frm.dashboard.set_headline_alert(
                        __('<b>{0} row(s)</b> have missing Item Code or Type of RM. Click <b>Resolve Unmatched Items</b> before downloading Excel.', [unmatched_rows.length]),
                        'orange'
                    );
                    frm.add_custom_button(__('Resolve Unmatched Items ({0})', [unmatched_rows.length]), function() {
                        open_unmatched_dialog(frm);
                    }).addClass('btn-warning');
                } else {
                    frm.add_custom_button(__('Resolve Unmatched Items'), function() {
                        open_unmatched_dialog(frm);
                    }, __('Actions'));
                }

                frm.add_custom_button(__('Download Final Excel'), function() {
                    const pending = (frm.doc.items || []).filter(d => !d.item_code || !d.rm_type);
                    if (pending.length > 0) {
                        frappe.msgprint({
                            title: __('Unmatched Items Found'),
                            indicator: 'orange',
                            message: __('Please resolve all {0} unmatched row(s) in the popup before downloading the Final Excel.', [pending.length])
                        });
                        open_unmatched_dialog(frm);
                        return;
                    }
                    frm.call({
                        method: 'export_excel',
                        doc: frm.doc,
                        freeze: true,
                        freeze_message: __('Generating formatted Final Parts BOM Excel...'),
                        callback: function(r) {
                            if (r.message) {
                                window.open(r.message);
                            }
                        }
                    });
                }, __('Actions'));

                // Button: Create ERPNext Manufacturing BOM
                frm.add_custom_button(__('Create ERPNext BOM'), function() {
                    frappe.confirm(
                        __('Create standard ERPNext Items and Manufacturing BOM for this equipment?'),
                        function() {
                            frm.call({
                                method: 'create_erpnext_bom',
                                doc: frm.doc,
                                freeze: true,
                                freeze_message: __('Creating ERPNext Items and BOM...'),
                                callback: function(r) {
                                    frm.reload_doc();
                                }
                            });
                        }
                    );
                }, __('Actions'));
            }

            // Download Master Data dropdown: Download KMPL Master & Download Item Master
            frm.add_custom_button(__('Download KMPL Master'), function() {
                frm.call({
                    method: 'download_kmpl_master',
                    doc: frm.doc,
                    freeze: true,
                    freeze_message: __('Generating KMPL Master Data Excel...'),
                    callback: function(r) {
                        if (r.message) {
                            window.open(r.message);
                        }
                    }
                });
            }, __('Download Master Data'));

            frm.add_custom_button(__('Download Item Master'), function() {
                frm.call({
                    method: 'download_master_data',
                    doc: frm.doc,
                    freeze: true,
                    freeze_message: __('Generating ERPNext Item Master Excel...'),
                    callback: function(r) {
                        if (r.message) {
                            window.open(r.message);
                        }
                    }
                });
            }, __('Download Master Data'));
        }
    }
});

frappe.ui.form.on('Design BOM Item', {
    item_code: function(frm, cdt, cdn) {
        const row = locals[cdt][cdn];
        if (!row.item_code) return;
        frappe.db.get_value('Item', row.item_code, ['item_name', 'custom_rm_type', 'custom_moc', 'stock_uom'], (r) => {
            if (!r) return;
            if (r.custom_rm_type && !row.rm_type) frappe.model.set_value(cdt, cdn, 'rm_type', r.custom_rm_type);
            if (r.item_name && !row.description) frappe.model.set_value(cdt, cdn, 'description', r.item_name);
            if (r.custom_moc && !row.moc) frappe.model.set_value(cdt, cdn, 'moc', r.custom_moc);
            if (r.stock_uom && !row.unit) frappe.model.set_value(cdt, cdn, 'unit', r.stock_uom);
        });
    }
});

function open_unmatched_dialog(frm) {
    frm.call({
        method: 'get_unmatched_items',
        doc: frm.doc,
        freeze: true,
        freeze_message: __('Loading unmatched items...'),
        callback: function(r) {
            const groups = r.message || [];
            if (groups.length === 0) {
                frappe.msgprint(__('All items are matched with Master Data! You can now download Final Excel.'));
                return;
            }

            frm.call({
                method: 'get_master_item_options',
                doc: frm.doc,
                callback: function(mr) {
                    const master_options = mr.message || [];
                    const d = new frappe.ui.Dialog({
                        title: __('Resolve Unmatched Items ({0} unique groups)', [groups.length]),
                        size: 'extra-large',
                        fields: [
                            {
                                fieldtype: 'HTML',
                                fieldname: 'info_html',
                                options: `<style>
                                    .kmpl-unmatched-dialog .modal-dialog { max-width: 95vw !important; width: 95vw !important; }
                                    .kmpl-unmatched-dialog .form-grid { overflow-x: auto !important; }
                                    .kmpl-unmatched-dialog .grid-heading-row .data-row,
                                    .kmpl-unmatched-dialog .grid-body .data-row { min-width: 1320px !important; width: max-content !important; flex-wrap: nowrap !important; }
                                    .kmpl-unmatched-dialog .grid-static-col[data-fieldname="sn_display"] { flex: 0 0 64px !important; width: 64px !important; min-width: 64px !important; max-width: 64px !important; }
                                    .kmpl-unmatched-dialog .grid-static-col[data-fieldname="occurrences"] { flex: 0 0 52px !important; width: 52px !important; min-width: 52px !important; max-width: 52px !important; text-align: center; }
                                    .kmpl-unmatched-dialog .grid-static-col[data-fieldname="dwg_no"] { flex: 0 0 140px !important; width: 140px !important; min-width: 140px !important; max-width: 140px !important; }
                                    .kmpl-unmatched-dialog .grid-static-col[data-fieldname="description"] { flex: 0 0 220px !important; width: 220px !important; min-width: 220px !important; max-width: 220px !important; }
                                    .kmpl-unmatched-dialog .grid-static-col[data-fieldname="sw_length"],
                                    .kmpl-unmatched-dialog .grid-static-col[data-fieldname="sw_bbl"],
                                    .kmpl-unmatched-dialog .grid-static-col[data-fieldname="sw_bbw"],
                                    .kmpl-unmatched-dialog .grid-static-col[data-fieldname="sw_thk"] { flex: 0 0 70px !important; width: 70px !important; min-width: 70px !important; max-width: 70px !important; }
                                    .kmpl-unmatched-dialog .grid-static-col[data-fieldname="sw_material"] { flex: 0 0 95px !important; width: 95px !important; min-width: 95px !important; max-width: 95px !important; }
                                    .kmpl-unmatched-dialog .grid-static-col[data-fieldname="rm_type"] { flex: 0 0 165px !important; width: 165px !important; min-width: 165px !important; max-width: 165px !important; }
                                    .kmpl-unmatched-dialog .grid-static-col[data-fieldname="master_item"] { flex: 0 0 260px !important; width: 260px !important; min-width: 260px !important; max-width: 260px !important; }
                                </style>
                                <div class="text-muted small mb-2">
                                    Select the correct <b>Master Item</b> for each unmatched SolidWorks description (duplicate descriptions are grouped so one selection updates all matching rows).
                                    Use <b>+ Create New Master Item</b> to add a missing item directly to ERPNext Item Master.
                                </div>`
                            },
                            {
                                fieldtype: 'Check',
                                fieldname: 'remember',
                                label: __('Remember mappings for future BOMs (saves to Item Design Description Pattern)'),
                                default: 1
                            },
                            {
                                fieldtype: 'Table',
                                fieldname: 'unmatched_table',
                                label: __('Unmatched Items'),
                                cannot_add_rows: true,
                                cannot_delete_rows: true,
                                in_place_edit: true,
                                data: groups,
                                fields: [
                                    { fieldname: 'group_key', fieldtype: 'Data', hidden: 1 },
                                    { fieldname: 'sn_display', fieldtype: 'Data', label: __('S.N'), read_only: 1, in_list_view: 1, columns: 1 },
                                    { fieldname: 'occurrences', fieldtype: 'Int', label: __('Rows'), read_only: 1, in_list_view: 1, columns: 1 },
                                    { fieldname: 'dwg_no', fieldtype: 'Data', label: __('Dwg. No.'), read_only: 1, in_list_view: 1, columns: 1 },
                                    { fieldname: 'description', fieldtype: 'Data', label: __('SW Description'), read_only: 1, in_list_view: 1, columns: 2 },
                                    { fieldname: 'sw_length', fieldtype: 'Data', label: __('Len'), read_only: 1, in_list_view: 1, columns: 1 },
                                    { fieldname: 'sw_bbl', fieldtype: 'Data', label: __('BB Len'), read_only: 1, in_list_view: 1, columns: 1 },
                                    { fieldname: 'sw_bbw', fieldtype: 'Data', label: __('BB Wid'), read_only: 1, in_list_view: 1, columns: 1 },
                                    { fieldname: 'sw_thk', fieldtype: 'Data', label: __('SM Thk'), read_only: 1, in_list_view: 1, columns: 1 },
                                    { fieldname: 'sw_material', fieldtype: 'Data', label: __('Material'), read_only: 1, in_list_view: 1, columns: 1 },
                                    { fieldname: 'rm_type', fieldtype: 'Data', label: __('RM Type'), read_only: 1, in_list_view: 1, columns: 1 },
                                    {
                                        fieldname: 'master_item',
                                        fieldtype: 'Autocomplete',
                                        options: master_options,
                                        label: __('Correct Master Item'),
                                        in_list_view: 1,
                                        columns: 2,
                                        onchange: function() {
                                            const val = (this.get_value ? this.get_value() : this.value) || '';
                                            const m = val.match(/\((Raw Material-[^)]+)\)\s*$/);
                                            const g_row = this.grid_row;
                                            if (g_row && g_row.doc) {
                                                if (m && m[1]) {
                                                    g_row.doc.rm_type = m[1].trim();
                                                    g_row.refresh_field('rm_type');
                                                } else if (val) {
                                                    const code = val.split('|')[0].trim();
                                                    frappe.db.get_value('Item', code, 'custom_rm_type', (res) => {
                                                        if (res && res.custom_rm_type) {
                                                            g_row.doc.rm_type = res.custom_rm_type;
                                                            g_row.refresh_field('rm_type');
                                                        }
                                                    });
                                                }
                                            }
                                        }
                                    }
                                ]
                            }
                        ],
                        primary_action_label: __('Apply Corrections & Update Summary'),
                        primary_action: function(values) {
                            const rows = values.unmatched_table || [];
                            const resolutions = rows
                                .filter(row => row.master_item)
                                .map(row => ({ group_key: row.group_key, master_item: row.master_item }));
                            if (resolutions.length === 0) {
                                frappe.msgprint(__('Please select at least one Master Item before applying.'));
                                return;
                            }
                            frm.call({
                                method: 'resolve_unmatched_items',
                                doc: frm.doc,
                                args: {
                                    resolutions: JSON.stringify(resolutions),
                                    remember: values.remember ? 1 : 0
                                },
                                freeze: true,
                                freeze_message: __('Applying Master Item corrections and rebuilding Summary...'),
                                callback: function(res) {
                                    d.hide();
                                    frm.reload_doc().then(() => {
                                        const rem = res.message || 0;
                                        if (rem > 0) {
                                            frappe.show_alert({ message: __('Corrections applied. {0} unmatched group(s) remaining.', [rem]), indicator: 'orange' });
                                            open_unmatched_dialog(frm);
                                        } else {
                                            frappe.show_alert({ message: __('All items resolved! You can now download Final Excel.'), indicator: 'green' });
                                        }
                                    });
                                }
                            });
                        },
                        secondary_action_label: __('+ Create New Master Item'),
                        secondary_action: function() {
                            open_create_master_item_dialog(frm, d);
                        }
                    });
                    d.$wrapper.addClass('kmpl-unmatched-dialog');
                    d.show();
                }
            });
        }
    });
}

function open_create_master_item_dialog(frm, parent_dialog) {
    const grid_rows = parent_dialog.fields_dict.unmatched_table.grid.get_data() || [];
    const pending_rows = grid_rows.filter(r => !r.master_item);
    const first_pending = pending_rows[0] || grid_rows[0] || {};

    const cd = new frappe.ui.Dialog({
        title: __('Create New Master Item'),
        fields: [
            { fieldname: 'item_code', fieldtype: 'Data', label: __('Item Code'), reqd: 1 },
            { fieldname: 'item_name', fieldtype: 'Data', label: __('Item Name / Description'), reqd: 1, default: first_pending.description || '' },
            { fieldname: 'item_group', fieldtype: 'Link', options: 'Item Group', label: __('Item Group'), reqd: 1, default: 'Raw Material' },
            { fieldname: 'stock_uom', fieldtype: 'Link', options: 'UOM', label: __('Stock UOM'), reqd: 1, default: 'Kg' },
            { fieldtype: 'Column Break' },
            {
                fieldname: 'custom_rm_type',
                fieldtype: 'Select',
                label: __('Type of RM'),
                reqd: 1,
                options: 'Raw Material-PLATE\nRaw Material-SQ PIPE\nRaw Material-REC PIPE\nRaw Material-PIPE\nRaw Material-ISA ANGLE\nRaw Material-ROD\nRaw Material-SQ BAR\nRaw Material-REC BAR\nRaw Material-FLAT\nRaw Material-CIRCLE\nRaw Material-BLOCK\nRaw Material-FASTENER\nRaw Material-BOP',
                default: first_pending.rm_type || 'Raw Material-BOP'
            },
            { fieldname: 'custom_thickness_size', fieldtype: 'Data', label: __('Thickness / Size (mm)'), default: first_pending.thk || '' },
            { fieldname: 'custom_moc', fieldtype: 'Data', label: __('MOC'), default: first_pending.moc || 'AISI 304' },
            { fieldname: 'custom_full_sheet_weight', fieldtype: 'Float', label: __('Full Sheet Std Weight (kg)') },
            { fieldname: 'custom_weight_per_meter', fieldtype: 'Float', label: __('Weight per Meter (kg/m)') },
            { fieldtype: 'Section Break' },
            { fieldname: 'custom_design_pattern', fieldtype: 'Small Text', label: __('Design Description Pattern (SolidWorks Match)'), default: first_pending.description || '' }
        ],
        primary_action_label: __('Create & Link to Matching Row'),
        primary_action: function(vals) {
            frm.call({
                method: 'create_master_item',
                doc: frm.doc,
                args: { item_data: JSON.stringify(vals) },
                freeze: true,
                freeze_message: __('Creating Item in ERPNext Item Master...'),
                callback: function(res) {
                    if (res.message && res.message.item_code) {
                        const created_code = res.message.item_code;
                        // Auto-fill the matching row in parent dialog table if description matches
                        const tdata = parent_dialog.fields_dict.unmatched_table.df.data || [];
                        tdata.forEach(row => {
                            if (!row.master_item && (row.description || '').trim() === (vals.custom_design_pattern || '').trim()) {
                                row.master_item = created_code;
                                row.rm_type = res.message.custom_rm_type || vals.custom_rm_type || row.rm_type;
                            }
                        });
                        parent_dialog.fields_dict.unmatched_table.grid.refresh();
                        frappe.show_alert({ message: __('Created Master Item {0}!', [created_code]), indicator: 'green' });
                        cd.hide();
                    }
                }
            });
        }
    });
    cd.show();
}
