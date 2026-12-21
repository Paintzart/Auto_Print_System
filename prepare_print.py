import sys
from collections import deque
import os
import re
import math
import win32com.client
import time
import json
import pythoncom
import shutil
import tempfile
import uuid
from pathlib import Path
from urllib.parse import urlencode
from illustrator_ops import (
    JSX_VARIABLE_PAGES, IncompletePrintError, parse_variable_pages, print_log, start_print_log,
    JSX_SAVE_PRESS_QUALITY_PDF,
    JSX_SIMULATION_ITEMS,
    StagedPDFMissingError,
    open_illustrator_document,
    save_pdf,
    stage_pdf,
)
from photoshop_automation import JSX_SAVE_DTF_PDF, export_dtf_pdf
# הגדרת קידוד לקונסול כדי לתמוך בעברית ונתיבים
sys.stdout.reconfigure(encoding='utf-8')
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

QR_PLACEHOLDER_READY = "QR_READY"
QR_PLACEHOLDER_PICKED_UP = "QR_PICKED_UP"


def create_order_qr_images(order_number):
    """Create the two temporary QR images consumed by Sidebar_NumOrder.ai."""
    try:
        import qrcode
    except ImportError as exc:
        raise RuntimeError(
            "QR support is not installed. Run: pip install -r requirements.txt"
        ) from exc

    order_id = str(order_number or "").strip()
    if not order_id:
        raise ValueError("Cannot create QR codes without an order number")

    qr_dir = os.path.join(BASE_DIR, "temp_qr")
    os.makedirs(qr_dir, exist_ok=True)
    safe_order_id = re.sub(r"[^A-Za-z0-9_-]+", "_", order_id)
    scan_base_url = "https://graphicsbenline.netlify.app/qr-entry.html"
    try:
        config_path = os.path.join(BASE_DIR, "config.json")
        with open(config_path, "r", encoding="utf-8") as config_file:
            config = json.load(config_file)
        configured_url = str(config.get("qr_scan_base_url") or "").strip()
        if configured_url:
            scan_base_url = configured_url.split("#", 1)[0]
    except Exception:
        pass

    # The order details live in the URL fragment. Browsers do not send fragments
    # to the hosting server, while both phone cameras and keyboard scanners retain it.
    qr_specs = {
        "ready": scan_base_url + "#" + urlencode({"action": "ready", "orderId": order_id}),
        "picked_up": scan_base_url + "#" + urlencode({"action": "picked_up", "orderId": order_id}),
    }
    paths = {}
    for action, payload in qr_specs.items():
        path = os.path.join(qr_dir, f"{safe_order_id}_{action}.png")
        qr = qrcode.QRCode(
            version=None,
            error_correction=qrcode.constants.ERROR_CORRECT_H,
            box_size=12,
            border=4,
        )
        qr.add_data(payload)
        qr.make(fit=True)
        qr.make_image(fill_color="black", back_color="white").save(path, format="PNG", optimize=True)
        paths[action] = os.path.abspath(path).replace("\\", "/")
    return paths


def remove_temporary_qr_images(paths):
    for path in (paths or {}).values():
        try:
            if os.path.exists(path):
                os.remove(path)
        except OSError:
            pass
# ========================================================
# הוספת Sidebar_NumOrder (מספר הזמנה) לדף הראשון — כמו פרסומת
JSX_SAVE_SUMMARY_PDF = r'''
function saveSummaryPDF(doc, path, mode, targetArtboardIndex) {
    var artboardRange = (typeof targetArtboardIndex === "number") ? String(targetArtboardIndex + 1) : null;
    if (!INCLUDE_NUMORDER_SIDEBAR) {
        doc.activate();
        return savePressQualityPDF(doc, path, artboardRange);
    }

    try {
        $.global.targetMasterDoc = doc;
        $.global.numOrderLast4 = ORDER_LAST4;
        $.global.numOrderSidebarPath = SIDEBAR_NUMORDER_PATH;
        $.global.numOrderMode = mode;
        $.global.numOrderTargetArtboardIndex =
            (typeof targetArtboardIndex === "number") ? targetArtboardIndex : 0;
        $.global.showNumOrderSidebar = true;
        $.global.numOrderSidebarApplied = false;
        var f = new File(SIDEBAR_NUMORDER_SCRIPT);
        if (!f.exists) throw new Error("NumOrder script missing: " + f.fsName);

        $.writeln("Applying NumOrder sidebar (" + mode + ")...");
        $.evalFile(f);
        if (!$.global.numOrderSidebarApplied) throw new Error("NumOrder sidebar did not finish");
        doc.activate();
        return savePressQualityPDF(doc, path, artboardRange);
    } catch (e) {
        return "NUMORDER_RETRY: " + e;
    } finally {
        $.global.targetMasterDoc = null;
    }
}
'''
# ========================================================
JSX_FIND_SIMULATION_LAYER = r'''
function hasSimulationArtwork(layer) {
    if (layer.pageItems.length > 0) return true;
    for (var i = 0; i < layer.layers.length; i++) {
        if (hasSimulationArtwork(layer.layers[i])) return true;
    }
    return false;
}
function findSimulationLayer(container) {
    for (var i = 0; i < container.layers.length; i++) {
        var layer = container.layers[i];
        if (/^\s*Simulation\s*$/i.test(layer.name) && hasSimulationArtwork(layer)) return layer;
    }
    for (var j = 0; j < container.layers.length; j++) {
        var nested = findSimulationLayer(container.layers[j]);
        if (nested) return nested;
    }
    return null;
}
function showSimulationLayer(layer) {
    for (var parent = layer; parent.typename === "Layer"; parent = parent.parent) {
        parent.visible = true;
        parent.locked = false;
    }
}
'''

JSX_NORMALIZE_PRINT_PRODUCTS = r'''
(function () {
    var doc = app.activeDocument;
    var directLayers = [];
    for (var i = 0; i < doc.layers.length; i++) {
        var layer = doc.layers[i];
        if (/^\s*\d+\s*$/.test(layer.name)) return;
        if (/^\s*(Simulation\s*$|Print_)/i.test(layer.name)) directLayers.push(layer);
    }
    if (!directLayers.length) return;
    // Older editable PDFs expose the product's layers at the document root.
    var product = doc.layers.add();
    product.name = "1";
    for (var j = 0; j < directLayers.length; j++) {
        directLayers[j].locked = false;
        directLayers[j].move(product, ElementPlacement.PLACEATEND);
    }
})();
'''

# יצירת קובץ סיכום הדמיות (הגרסה הסופית: Manual Grouping לשמירה על שכבות)
JSX_CREATE_SIM_SUMMARY = r'''
#target illustrator
''' + JSX_SAVE_PRESS_QUALITY_PDF + JSX_SAVE_SUMMARY_PDF + JSX_FIND_SIMULATION_LAYER + r'''
function createSimSummary() {
    var sourceDoc = app.activeDocument;
    var savePath = SAVE_PATH;
    // איפוס: פתיחת הכל
    app.executeMenuCommand('unlockAll');
    app.executeMenuCommand('showAll');
    sourceDoc.selection = null;
    // --- שלב 1: איסוף תיקיות Simulation ---
    var simLayersData = [];
    for (var i = 0; i < sourceDoc.layers.length; i++) {
        var mainLayer = sourceDoc.layers[i];
        if (/^\s*\d+\s*$/.test(mainLayer.name)) {
            var simLayer = findSimulationLayer(mainLayer);
            if (simLayer) simLayersData.push({ id: Number(mainLayer.name), layer: simLayer });
        }
    }
    simLayersData.sort(function(a, b) { return a.id - b.id; });
    if (simLayersData.length === 0) {
        var standalone = findSimulationLayer(sourceDoc);
        if (standalone) simLayersData.push({ id: 1, layer: standalone });
    }
    if (simLayersData.length === 0) {
        if (ALLOW_FLAT_PREVIEW && sourceDoc.artboards.length === 1 && sourceDoc.pageItems.length > 0 &&
                !/print_/i.test(sourceDoc.artboards[0].name)) {
            return saveSummaryPDF(sourceDoc, savePath, "side", 0);
        }
        throw new Error("No simulation artwork found. Use the original editable Illustrator PDF.");
    }
    for (var s = 0; s < simLayersData.length; s++) showSimulationLayer(simLayersData[s].layer);
    // --- מקרה 1: הדמיה אחת ---
    if (simLayersData.length === 1) {
        var tempG = manualGroup(simLayersData[0].layer);
        var targetAbIdx = 0;
        for (var k=0; k<sourceDoc.artboards.length; k++) {
            if (intersect(sourceDoc.artboards[k].artboardRect, tempG.visibleBounds)) {
                targetAbIdx = k;
                break;
            }
        }
        return saveSummaryPDF(sourceDoc, savePath, "side", targetAbIdx);
    }
    // --- מקרה 2: ריבוי הדמיות ---
    var A4_W = 595.28;
    var A4_H = 841.89;
    var isLandscape = (simLayersData.length > 2);
    var docW = isLandscape ? A4_H : A4_W;
    var docH = isLandscape ? A4_W : A4_H;
    var targetDoc = app.documents.add(DocumentColorSpace.CMYK, docW, docH);
    try {
        return saveCombinedSimulation(targetDoc, simLayersData, isLandscape, savePath);
    } finally {
        targetDoc.close(SaveOptions.DONOTSAVECHANGES);
    }
}
function saveCombinedSimulation(targetDoc, simLayersData, isLandscape, savePath) {
    var baseRect = targetDoc.artboards[0].artboardRect;
    var abW = baseRect[2] - baseRect[0];
    var abH = baseRect[1] - baseRect[3];
    var gap = 50;
    var margin = 20;
    var itemsPerSheet = isLandscape ? 4 : 2;
    var pages = [];
    var remaining = simLayersData.length;
    while (remaining > 0) {
        pages.push(Math.min(itemsPerSheet, remaining));
        remaining -= pages[pages.length - 1];
    }
    var simIndex = 0;
    for (var p = 0; p < pages.length; p++) {
        var onPage = pages[p];
        var abRect = baseRect;
        if (p > 0) {
            var offsetY = p * (abH + gap);
            var newRect = [
                baseRect[0],
                baseRect[1] - offsetY,
                baseRect[2],
                baseRect[3] - offsetY
            ];
            targetDoc.artboards.add(newRect);
            abRect = targetDoc.artboards[targetDoc.artboards.length - 1].artboardRect;
        }
        for (var s = 0; s < onPage; s++) {
            var currentData = simLayersData[simIndex++];
            var tempGroup = manualGroup(currentData.layer);
            var targetGroup = tempGroup.duplicate(targetDoc.activeLayer, ElementPlacement.PLACEATEND);
            if (targetGroup) {
                targetDoc.activate();
                placeSimOnPage(targetGroup, abRect, onPage, s, isLandscape, margin);
            }
        }
    }
    // 3/4 בעמוד כמו קודם, אבל מספר הזמנה לימין (כמו הדמיה אחת). רק 2 → מספר למטה.
    return saveSummaryPDF(targetDoc, savePath, isLandscape ? "side" : "bottom");
}
function slotsForSimCount(count) {
    if (count === 1) return [{col: 0, row: 0, cols: 1, rows: 1}];
    if (count === 2) {
        return [
            {col: 0, row: 0, cols: 2, rows: 1},
            {col: 1, row: 0, cols: 2, rows: 1}
        ];
    }
    if (count === 3) {
        return [
            {col: 0, row: 0, cols: 2, rows: 2},
            {col: 1, row: 0, cols: 2, rows: 2},
            {col: 0, row: 1, cols: 2, rows: 2}
        ];
    }
    return [
        {col: 0, row: 0, cols: 2, rows: 2},
        {col: 1, row: 0, cols: 2, rows: 2},
        {col: 0, row: 1, cols: 2, rows: 2},
        {col: 1, row: 1, cols: 2, rows: 2}
    ];
}
function placeSimOnPage(group, abRect, countOnPage, slotIndex, isLandscape, margin) {
    var slot;
    if (!isLandscape) {
        slot = {col: 0, row: slotIndex, cols: 1, rows: countOnPage};
    } else {
        slot = slotsForSimCount(countOnPage)[slotIndex];
    }
    var left = abRect[0], top = abRect[1], right = abRect[2], bottom = abRect[3];
    var pageW = right - left;
    var pageH = top - bottom;
    var cellW = pageW / slot.cols;
    var cellH = pageH / slot.rows;
    var cellLeft = left + slot.col * cellW;
    var cellTop = top - slot.row * cellH;
    var targetW = cellW - (margin * 2);
    var targetH = cellH - (margin * 2);
    if (targetW < 1) targetW = cellW;
    if (targetH < 1) targetH = cellH;
    var scaleX = (targetW / group.width) * 100;
    var scaleY = (targetH / group.height) * 100;
    var scale = Math.min(scaleX, scaleY);
    if (scale > 100) scale = 100;
    group.resize(scale, scale, true, true, true, true, scale);
    var cellCenterX = cellLeft + (cellW / 2);
    var cellCenterY = cellTop - (cellH / 2);
    group.position = [
        cellCenterX - (group.width / 2),
        cellCenterY + (group.height / 2)
    ];
}
function manualGroup(layerObj) {
    var newGroup = layerObj.groupItems.add();
    newGroup.name = "TempContainer";
    var items = layerObj.pageItems;
    for (var i = items.length - 1; i >= 0; i--) {
        var item = items[i];
        if (item !== newGroup) {
            try { item.move(newGroup, ElementPlacement.PLACEATBEGINNING); } catch(e){}
        }
    }
    flattenSubLayers(layerObj, newGroup);
    return newGroup;
}
function flattenSubLayers(parentLayer, targetGroup) {
    for (var i = parentLayer.layers.length - 1; i >= 0; i--) {
        var subLayer = parentLayer.layers[i];
        for (var j = subLayer.pageItems.length - 1; j >= 0; j--) {
            try { subLayer.pageItems[j].move(targetGroup, ElementPlacement.PLACEATBEGINNING); } catch(e){}
        }
        flattenSubLayers(subLayer, targetGroup);
    }
}
function intersect(r1, r2) {
    return !(r2[0] > r1[2] || r2[2] < r1[0] || r2[1] < r1[3] || r2[3] > r1[1]);
}
createSimSummary();
'''
# 1. סקריפטים של JSX (לוגיקה פנימית של Adobe)
# ========================================================
def get_layer_suffix(layer_name):
    """מזהה את הסיומת – כולל הדפס משתנה (Print_Back_1 → PB_1)"""
    name = layer_name.lower()
    var_match = re.search(r"print_(front|back|right_sleeve|left_sleeve)_(\d+)", name)
    if var_match:
        side_key = var_match.group(1)
        idx = var_match.group(2)
        side_map = {
            "front": "PF",
            "back": "PB",
            "right_sleeve": "PR",
            "left_sleeve": "PL",
        }
        return f"{side_map[side_key]}_{idx}"
    # זיהוי מדויק לפי סדר חשיבות
    if "front" in name: return "PF"
    if "back" in name: return "PB"
    # בדיקה ספציפית לשרוולים (ימין/שמאל)
    if "sleeve" in name:
        if "right" in name: return "PR"
        if "left" in name: return "PL"
    return None # אם זה לא אחד מאלה, נתעלם

# מיפוי מיקום (מהשרת) לסיומת – כדי להמיר ל־layer_name מתוך job_list
LOCATION_TO_SUFFIX = {
    "front": "PF",         # הדפס קידמי
    "back": "PB",          # הדפס אחורי
    "right_sleeve": "PR",  # שרוול ימין
    "left_sleeve": "PL",   # שרוול שמאל
}

def parse_thickness_value(val):
    if val is None:
        return None
    return int(str(val).replace("px", "").strip())

def build_thickness_map(logo_thicknesses):
    """מיפוי (מוצר, סיומת) -> עובי כיווץ בפיקסלים (0/1/2)"""
    thickness_map = {}
    if not isinstance(logo_thicknesses, list):
        return thickness_map
    for entry in logo_thicknesses:
        prod = str(entry.get("product") or entry.get("prod_idx") or "")
        loc = str(entry.get("location") or "").strip().lower()
        raw = entry.get("thickness") if entry.get("thickness") is not None else entry.get("contract_px")
        if not prod or not loc or raw is None:
            continue
        base_suffix = LOCATION_TO_SUFFIX.get(loc)
        if not base_suffix:
            continue
        variant_idx = entry.get("variant_index") or entry.get("variantIndex")
        if variant_idx is not None:
            suffix = f"{base_suffix}_{int(variant_idx)}"
        else:
            suffix = base_suffix
        px = parse_thickness_value(raw)
        if px is not None:
            thickness_map[(prod, suffix)] = px
    return thickness_map

def _variant_suffixes_for_side(job_list, prod, base_suffix):
    """מחזיר סיומות הדפס משתנה (PB_1, PB_2...) לפי job_list"""
    variants = []
    pattern = re.compile(rf"^{re.escape(base_suffix)}_(\d+)$")
    for job in job_list:
        if str(job["prod_idx"]) != str(prod):
            continue
        m = pattern.match(job["suffix"])
        if m:
            variants.append((int(m.group(1)), job["suffix"]))
    variants.sort(key=lambda x: x[0])
    return [s for _, s in variants]

def resolve_white_print_layer_names(loc, job_list):
    """שמות שכבות הדפס לצביעה ללבן — הדפס משתנה בלי variant_index → כל variants של אותו צד."""
    prod = loc.get("product") or loc.get("prod_idx")
    if not prod:
        return []
    explicit_layer = loc.get("layer") or loc.get("layer_name")
    if explicit_layer:
        return [str(explicit_layer)]
    location = loc.get("location")
    if location is None or location == "":
        return []
    base_suffix = LOCATION_TO_SUFFIX.get(str(location).strip().lower())
    if not base_suffix:
        return []
    variant_idx = loc.get("variant_index") or loc.get("variantIndex")
    if variant_idx is not None:
        suffixes = [f"{base_suffix}_{int(variant_idx)}"]
    else:
        suffixes = _variant_suffixes_for_side(job_list, prod, base_suffix) or [base_suffix]
    names = []
    for suffix in suffixes:
        for job in job_list:
            if job["prod_idx"] == str(prod) and job["suffix"] == suffix:
                names.append(job["layer_name"])
                break
    return names

def build_quantity_map(item_quantities, job_list):
    """מיפוי (מוצר, סיומת) -> כמות. הדפס משתנה: חלוקה אוטומטית לפי מספר variants."""
    quantity_map = {}
    side_totals = []  # (prod, base_suffix, total_qty)
    if not isinstance(item_quantities, list):
        return quantity_map
    for iq in item_quantities:
        prod = str(iq.get("product") or iq.get("prod_idx") or "")
        loc = str(iq.get("location") or "").strip().lower()
        qty = iq.get("quantity")
        variant_idx = iq.get("variant_index") or iq.get("variantIndex")
        if not prod or not loc or qty is None:
            continue
        base_suffix = LOCATION_TO_SUFFIX.get(loc)
        if not base_suffix:
            continue
        if variant_idx is not None:
            suffix = f"{base_suffix}_{int(variant_idx)}"
            quantity_map[(prod, suffix)] = int(qty)
        else:
            side_totals.append((prod, base_suffix, int(qty)))
    for prod, base_suffix, total_qty in side_totals:
        variants = _variant_suffixes_for_side(job_list, prod, base_suffix)
        if variants:
            per = max(1, math.ceil(total_qty / len(variants)))
            for suffix in variants:
                if (prod, suffix) not in quantity_map:
                    quantity_map[(prod, suffix)] = per
            print(f"   [דיבוג] כמות {total_qty} ל-{base_suffix} מוצר {prod} → {len(variants)} הדפסים × {per}")
        elif (prod, base_suffix) not in quantity_map:
            quantity_map[(prod, base_suffix)] = total_qty
    return quantity_map

def get_simulation_sublayer(print_layer_name):
    """מחזיר את שם תת-השכבה בהדמיה לפי שם שכבות ההדפסה"""
    name = print_layer_name.lower()
    if "front" in name: return "S_Placement_Front"
    if "back" in name: return "S_Placement_Back"
    if "sleeve" in name:
        if "right" in name: return "S_Placement_Right_Sleeve"
        if "left" in name: return "S_Placement_Left_Sleeve"
    return None
# בדיקה האם הגרפיקה שחורה והאם הרקע בהדמיה לבן
JSX_DETECT_LOGIC = """
#target illustrator
function checkDoubleCondition() {
    try {
        var doc = app.activeDocument;
        var printLayerName = "%PRINT_LAYER%";
        var simSubName = "%SIM_SUB%"; // שם תת-השכבה בהדמיה (למשל S_Placement_Front)
        var productIndex = "%PROD_IDX%"; // מספר המוצר (1, 2, וכו')
        // 1. בדיקת שכבת ההדפסה - האם היא שחורה?
        var pLayer = doc.layers.getByName(printLayerName);
        if (!pLayer.visible) pLayer.visible = true;
        if (pLayer.pageItems.length === 0) return "false";
        var isPrintBlack = allItemsMatchColor(pLayer.pageItems, false); // כל הפריטים שחורים
        // 2. בדיקת שכבת ההדמיה - האם כל הלוגו שם לבן?
        // שכבות ההדמיה נמצאות בתוך שכבות המוצר (1, 2, וכו')
        var simLayer = null;
        try {
            // מחפש את שכבות ההדמיה בתוך שכבות המוצר
            var productLayer = doc.layers.getByName(productIndex);
            simLayer = productLayer.layers.getByName("Simulation");
        } catch(e) {
            // נסיון ברמה הראשית (למקרה של מבנה שונה)
            try { simLayer = doc.layers.getByName("Simulation"); } catch(e2) { return "false"; }
        }
        var simSub = null;
        try { simSub = simLayer.layers.getByName(simSubName); } catch(e) {
            try { simSub = simLayer.groupItems.getByName(simSubName); } catch(e) {}
        }
        if (!simSub) {
            // אין תת-שכבת הדמיה – לא ניתן לבדוק לבן, חייבים שני התנאים
            return "false";
        }
        var items = (simSub.typename === "Layer") ? simSub.pageItems : (simSub.pageItems || simSub.pathItems);
        var isSimWhite = allItemsMatchColor(items, true); // כל הפריטים לבנים
        // רק אם שניהם – שחור בהדפסה וגם לבן בהדמיה (חייבים שני התנאים)
        return (isPrintBlack && isSimWhite) ? "true" : "false";
    } catch(e) { return "false"; }
}
function getItemColor(item) {
    if (item.typename === 'PathItem') {
        if (item.filled) return item.fillColor;
        if (item.stroked) return item.strokeColor;
    } else if (item.typename === 'CompoundPathItem' && item.pathItems.length > 0) {
        var p = item.pathItems[0];
        return p.filled ? p.fillColor : p.strokeColor;
    } else if (item.typename === 'TextFrame' && item.textRange.characterAttributes.fillColor) {
        return item.textRange.characterAttributes.fillColor;
    }
    return null;
}
function allItemsMatchColor(items, findWhite) {
    if (!items || items.length === 0) return false;
    var foundAny = false;
    for (var i = 0; i < items.length; i++) {
        var item = items[i];
        if (item.typename === 'GroupItem') {
            if (!allItemsMatchColor(item.pageItems, findWhite)) return false;
            foundAny = true;
        } else {
            var c = getItemColor(item);
            if (c) {
                foundAny = true;
                if (findWhite && !isWhite(c)) return false;
                if (!findWhite && !isBlack(c)) return false;
            }
        }
    }
    return foundAny;
}
function isWhite(c) {
    if (c.typename === 'CMYKColor') return c.cyan===0 && c.magenta===0 && c.yellow===0 && c.black===0;
    if (c.typename === 'RGBColor') return c.red===255 && c.green===255 && c.blue===255;
    if (c.typename === 'GrayColor') return c.gray===0;
    return false;
}
function isBlack(c) {
    if (c.typename === 'CMYKColor') return c.black > 90 || (c.cyan>40 && c.black>80);
    if (c.typename === 'RGBColor') return c.red===0 && c.green===0 && c.blue===0;
    if (c.typename === 'GrayColor') return c.gray > 90;
    return false;
}
checkDoubleCondition();
"""
# צביעת הגרפיקה בלבן נקי (CMYK 0,0,0,0)
JSX_CREATE_PRINT_FROM_SCRATCH = r"""
#target illustrator
""" + JSX_SAVE_PRESS_QUALITY_PDF + JSX_SAVE_SUMMARY_PDF + JSX_FIND_SIMULATION_LAYER + r"""
// יצירת קובץ Print מאפס עבור מוצר 1 בלבד
function createPrintFromScratch() {
    var sourceDoc = app.activeDocument;
    var savePath = SAVE_PATH;
    var newDoc = null;
    try {
        // בדיקה אם יש רק מוצר 1
        var product1Layer = null;
        try {
            product1Layer = sourceDoc.layers.getByName("1");
        } catch(e) {
            return "ERROR: Product 1 layer not found";
        }
        if (!product1Layer) {
            return "ERROR: Product 1 layer not found";
        }
        // מציאת שכבות ההדמיה של מוצר 1
        var simLayer = findSimulationLayer(product1Layer);
        if (!simLayer) {
            return "ERROR: Simulation layer is empty";
        }
        showSimulationLayer(simLayer);
        // יצירת קבוצה זמנית מהשכבה
        var tempGroup = manualGroup(simLayer);
        // גודל A4 לרוחב (landscape)
        var A4_W = 841.89;  // רוחב A4 לרוחב בפוינטים
        var A4_H = 595.28;  // גובה A4 לרוחב בפוינטים
        var margin = 20;    // שוליים
        // יצירת מסמך חדש בגודל A4 לרוחב
        newDoc = app.documents.add(DocumentColorSpace.CMYK, A4_W, A4_H);
        // הגדרת הארטבורד ל-A4
        var abRect = newDoc.artboards[0].artboardRect;
        var abLeft = abRect[0];
        var abTop = abRect[1];
        var abRight = abLeft + A4_W;
        var abBottom = abTop - A4_H;
        newDoc.artboards[0].artboardRect = [abLeft, abTop, abRight, abBottom];
        // העתקת הקבוצה למסמך החדש
        var newGroup = tempGroup.duplicate(newDoc.activeLayer, ElementPlacement.PLACEATEND);
        // חישוב גודל התוכן הזמין (A4 פחות שוליים)
        var availableWidth = A4_W - (margin * 2);
        var availableHeight = A4_H - (margin * 2);
        // חישוב יחס הגדלה
        var scaleX = (availableWidth / newGroup.width) * 100;
        var scaleY = (availableHeight / newGroup.height) * 100;
        var scale = Math.min(scaleX, scaleY);
        // הגדלת התוכן לגודל הדף (תמיד, גם אם הוא קטן יותר)
        newGroup.resize(scale, scale, true, true, true, true, scale);
        // מיקום במרכז הארטבורד A4
        var abCenterX = abLeft + (A4_W / 2);
        var abCenterY = abTop - (A4_H / 2);
        newGroup.position = [
            abCenterX - (newGroup.width / 2),
            abCenterY + (newGroup.height / 2)
        ];
    } catch(e) {
        if (newDoc) newDoc.close(SaveOptions.DONOTSAVECHANGES);
        return "ERROR: " + e.message;
    }
    try {
        return saveSummaryPDF(newDoc, savePath, "side");
    } finally {
        newDoc.close(SaveOptions.DONOTSAVECHANGES);
    }
}
function manualGroup(layerObj) {
    var newGroup = layerObj.groupItems.add();
    newGroup.name = "TempContainer";
    var items = layerObj.pageItems;
    for (var i = items.length - 1; i >= 0; i--) {
        var item = items[i];
        if (item !== newGroup) {
            try { item.move(newGroup, ElementPlacement.PLACEATBEGINNING); } catch(e){}
        }
    }
    flattenSubLayers(layerObj, newGroup);
    return newGroup;
}
function flattenSubLayers(parentLayer, targetGroup) {
    for (var i = parentLayer.layers.length - 1; i >= 0; i--) {
        var subLayer = parentLayer.layers[i];
        for (var j = subLayer.pageItems.length - 1; j >= 0; j--) {
            try { subLayer.pageItems[j].move(targetGroup, ElementPlacement.PLACEATBEGINNING); } catch(e) {}
        }
        flattenSubLayers(subLayer, targetGroup);
    }
}
function intersect(r1, r2) {
    return !(r2[0] > r1[2] || r2[2] < r1[0] || r2[1] < r1[3] || r2[3] > r1[1]);
}
createPrintFromScratch();
"""
JSX_CHECK_AND_RECOLOR_ALL = r"""
#target illustrator
// סקריפט לבדיקת צבעים וצביעה - בודק את כל שכבות ההדפסה ומצבע אוטומטית
function checkAndRecolorAllLayers() {
    var doc = app.activeDocument;
    var results = [];
    // רשימת כל שכבות ההדפסה האפשריות
    var printLayers = [];
    var simSubNames = [];
    // סריקת כל השכבות הראשיות
    for (var i = 0; i < doc.layers.length; i++) {
        var mainLayer = doc.layers[i];
        var layerName = mainLayer.name;
        // בדיקה אם זו שכבה של מוצר (1, 2, וכו')
        if (/^\d+$/.test(layerName)) {
            var productIndex = layerName;
            // סריקת תת-שכבות של ההדפסה
            for (var j = 0; j < mainLayer.layers.length; j++) {
                var subLayer = mainLayer.layers[j];
                var subName = subLayer.name;
                // זיהוי שכבות הדפסה
                if (subName.indexOf("Print_") === 0) {
                    printLayers.push({
                        product: productIndex,
                        layer: subName
                    });
                    // קביעת שם תת-השכבה בהדמיה
                    var simSub = getSimulationSubName(subName);
                    simSubNames.push(simSub);
                }
            }
        }
    }
    // בדיקה וצביעה לכל שכבה
    var recoloredCount = 0;
    for (var k = 0; k < printLayers.length; k++) {
        var printInfo = printLayers[k];
        var simSubName = simSubNames[k];
        try {
            var needsRecolor = checkDoubleCondition(doc, printInfo.product, printInfo.layer, simSubName);
            var wasRecolored = false;
            // אם צריך צביעה - מבצעים את הצביעה
            if (needsRecolor) {
                try {
                    wasRecolored = recolorLayerToWhite(doc, printInfo.product, printInfo.layer);
                    if (wasRecolored) recoloredCount++;
                } catch(recolorErr) {
                    // שגיאה בצביעה - נמשיך
                }
            }
            results.push({
                product: printInfo.product,
                layer: printInfo.layer,
                needsRecolor: needsRecolor,
                wasRecolored: wasRecolored,
                simSub: simSubName
            });
        } catch(e) {
            results.push({
                product: printInfo.product,
                layer: printInfo.layer,
                needsRecolor: false,
                wasRecolored: false,
                error: e.message
            });
        }
    }
    // בניית הודעת התוצאות
    var message = "=== תוצאות בדיקת צבעים ===\\n\\n";
    if (results.length === 0) {
        message += "לא נמצאו שכבות הדפסה בקובץ.\\n";
    } else {
        for (var r = 0; r < results.length; r++) {
            var res = results[r];
            var status = "";
            if (res.needsRecolor) {
                if (res.wasRecolored) {
                    status = "✅ צריך צביעה - בוצעה צביעה ללבן";
                } else {
                    status = "✅ צריך צביעה - שגיאה בביצוע הצביעה";
                }
            } else {
                status = "❌ אין צורך בצביעה";
            }
            message += "מוצר " + res.product + " - " + res.layer + ":\\n";
            message += "  " + status + "\\n";
            if (res.simSub) {
                message += "  (שכבת הדמיה: " + res.simSub + ")\\n";
            }
            if (res.error) {
                message += "  ⚠️ שגיאה: " + res.error + "\\n";
            }
            message += "\\n";
        }
    }
    message += "=== סיום בדיקה ===\\n";
    if (recoloredCount > 0) {
        message += "\\nסה\\\"כ " + recoloredCount + " שכבות נצבעו ללבן.";
    }
    return message;
}
function getSimulationSubName(printLayerName) {
    var name = printLayerName.toLowerCase();
    if (name.indexOf("front") !== -1) return "S_Placement_Front";
    if (name.indexOf("back") !== -1) return "S_Placement_Back";
    if (name.indexOf("sleeve") !== -1) {
        if (name.indexOf("right") !== -1) return "S_Placement_Right_Sleeve";
        if (name.indexOf("left") !== -1) return "S_Placement_Left_Sleeve";
    }
    return null;
}
function findSimSubByName(simLayer, simSubName) {
    var key = simSubName.toLowerCase();
    try {
        for (var i = 0; i < simLayer.layers.length; i++) {
            if (simLayer.layers[i].name.toLowerCase().indexOf("front") !== -1 && key.indexOf("front") !== -1) return simLayer.layers[i];
            if (simLayer.layers[i].name.toLowerCase().indexOf("back") !== -1 && key.indexOf("back") !== -1) return simLayer.layers[i];
            if (simLayer.layers[i].name.toLowerCase().indexOf("right") !== -1 && key.indexOf("right") !== -1) return simLayer.layers[i];
            if (simLayer.layers[i].name.toLowerCase().indexOf("left") !== -1 && key.indexOf("left") !== -1) return simLayer.layers[i];
        }
    } catch(e) {}
    return null;
}
function checkDoubleCondition(doc, productIndex, printLayerName, simSubName) {
    try {
        // 1. בדיקת שכבת ההדפסה - האם היא שחורה?
        var pLayer = null;
        try {
            pLayer = doc.layers.getByName(printLayerName);
        } catch(e) {
            try {
                var productLayer = doc.layers.getByName(productIndex);
                pLayer = productLayer.layers.getByName(printLayerName);
            } catch(e2) {
                return false;
            }
        }
        if (!pLayer || pLayer.pageItems.length === 0) return false;
        if (!pLayer.visible) pLayer.visible = true;
        var isPrintBlack = allItemsMatchColor(pLayer.pageItems, false);
        // 2. בדיקת שכבת ההדמיה - האם כל הלוגו שם לבן?
        var simLayer = null;
        try {
            var productLayer = doc.layers.getByName(productIndex);
            simLayer = productLayer.layers.getByName("Simulation");
        } catch(e) {
            try { simLayer = doc.layers.getByName("Simulation"); } catch(e2) { return false; }
        }
        if (!simLayer) return false;
        var simSub = null;
        try {
            simSub = simLayer.layers.getByName(simSubName);
        } catch(e) {
            try { simSub = simLayer.groupItems.getByName(simSubName); } catch(e) {}
        }
        if (!simSub && simSubName) {
            simSub = findSimSubByName(simLayer, simSubName);
        }
        var items;
        if (!simSub) {
            // fallback: אין תת-שכבות (למשל PDF) – בודקים את שכבת Simulation כולה
            items = simLayer.pageItems || [];
        } else {
            items = (simSub.typename === "Layer") ? simSub.pageItems : (simSub.pageItems || simSub.pathItems || []);
        }
        var isSimWhite = (items.length > 0) ? allItemsMatchColor(items, true) : false;
        // זיהוי בשניהם: צובעים רק אם שחור בהדפסה וגם לבן בהדמיה (חייבים שני התנאים)
        return (isPrintBlack && isSimWhite);
    } catch(e) {
        return false;
    }
}
function getItemColor(item) {
    if (item.typename === 'PathItem') {
        if (item.filled) return item.fillColor;
        if (item.stroked) return item.strokeColor;
    } else if (item.typename === 'CompoundPathItem' && item.pathItems.length > 0) {
        var p = item.pathItems[0];
        return p.filled ? p.fillColor : p.strokeColor;
    } else if (item.typename === 'TextFrame' && item.textRange.characterAttributes.fillColor) {
        return item.textRange.characterAttributes.fillColor;
    }
    return null;
}
function allItemsMatchColor(items, findWhite) {
    if (!items || items.length === 0) return false;
    var foundAny = false;
    for (var i = 0; i < items.length; i++) {
        var item = items[i];
        if (item.typename === 'GroupItem') {
            if (!allItemsMatchColor(item.pageItems, findWhite)) return false;
            foundAny = true;
        } else {
            var c = getItemColor(item);
            if (c) {
                foundAny = true;
                if (findWhite && !isWhite(c)) return false;
                if (!findWhite && !isBlack(c)) return false;
            }
        }
    }
    return foundAny;
}
function isWhite(c) {
    if (!c) return false;
    if (c.typename === 'CMYKColor') return c.cyan <= 10 && c.magenta <= 10 && c.yellow <= 10 && c.black <= 10;
    if (c.typename === 'RGBColor') return c.red >= 245 && c.green >= 245 && c.blue >= 245;
    if (c.typename === 'GrayColor') return c.gray <= 10;
    if (c.typename === 'SpotColor') return (typeof c.tint !== 'undefined' && c.tint <= 10);
    return false;
}
function isBlack(c) {
    if (!c) return false;
    if (c.typename === 'CMYKColor') return c.black >= 70 || (c.cyan >= 20 && c.black >= 60);
    if (c.typename === 'RGBColor') return c.red <= 30 && c.green <= 30 && c.blue <= 30;
    if (c.typename === 'GrayColor') return c.gray >= 70;
    return false;
}
function recolorLayerToWhite(doc, productIndex, printLayerName) {
    try {
        var pLayer = null;
        try {
            pLayer = doc.layers.getByName(printLayerName);
        } catch(e) {
            try {
                var productLayer = doc.layers.getByName(productIndex);
                pLayer = productLayer.layers.getByName(printLayerName);
            } catch(e2) {
                return false;
            }
        }
        if (!pLayer || pLayer.pageItems.length === 0) return false;
        if (!pLayer.visible) pLayer.visible = true;
        var white = new CMYKColor();
        white.cyan = 0;
        white.magenta = 0;
        white.yellow = 0;
        white.black = 0;
        recolorItems(pLayer.pageItems, white);
        return true;
    } catch(e) {
        return false;
    }
}
function recolorItems(items, color) {
    for (var i = 0; i < items.length; i++) {
        var item = items[i];
        if (item.typename === 'GroupItem') {
            recolorItems(item.pageItems, color);
        } else if (item.typename === 'PathItem' && !item.clipping) {
            item.filled = true;
            item.fillColor = color;
            item.stroked = false;
        } else if (item.typename === 'CompoundPathItem') {
            for (var j = 0; j < item.pathItems.length; j++) {
                var p = item.pathItems[j];
                if (!p.clipping) {
                    p.filled = true;
                    p.fillColor = color;
                    p.stroked = false;
                }
            }
        } else if (item.typename === 'TextFrame') {
            if (item.textRange.characterAttributes.fillColor) {
                item.textRange.characterAttributes.fillColor = color;
            }
        }
    }
}
checkAndRecolorAllLayers();
"""
JSX_CLEAN_PRINT_SIMULATION_DETAILS = r"""
#target illustrator
""" + JSX_SIMULATION_ITEMS + r"""
(function() {
    var keepOrderNumber = %KEEP_ORDER_NUMBER%;

    function removeInformation(item, simulation) {
        if (item && keepOrderNumber) {
            var number = simulationItem(item, "Number_Order", "GroupItem", false) ||
                         simulationItem(item, "NumberOrder", null, false);
            if (number) {
                unlockSimulationItem(number);
                number.move(simulation, ElementPlacement.PLACEATBEGINNING);
            }
        }
        removeSimulationItem(item);
    }

    function cleanSimulationLayers(container) {
        for (var i = container.layers.length - 1; i >= 0; i--) {
            var layer = container.layers[i];
            if (layer.name === "Sidebar_Layer") {
                removeSimulationItem(layer);
                continue;
            }
            cleanSimulationLayers(layer);
            if (layer.name !== "Simulation") continue;
            removeSimulationItem(simulationItem(layer, "Customer_Name", "TextFrame", true));
            removeSimulationItem(simulationItem(layer, "Line", null, true));
            if (!keepOrderNumber) {
                removeSimulationItem(simulationItem(layer, "Number_Order", "GroupItem", true));
                // Older templates keep the number as a standalone text frame.
                removeSimulationItem(simulationItem(layer, "NumberOrder", "TextFrame", false));
            }
            removeInformation(simulationItem(layer, "information", "GroupItem", true), layer);
            for (var j = layer.layers.length - 1; j >= 0; j--) {
                var child = layer.layers[j];
                if (child.name === "information") removeInformation(child, layer);
            }
        }
    }
    cleanSimulationLayers(app.activeDocument);
})();
"""
JSX_REMOVE_PRINT_SIMULATION_DETAILS = JSX_CLEAN_PRINT_SIMULATION_DETAILS.replace("%KEEP_ORDER_NUMBER%", "false")
JSX_KEEP_PRINT_ORDER_NUMBER = JSX_CLEAN_PRINT_SIMULATION_DETAILS.replace("%KEEP_ORDER_NUMBER%", "true")
# שינוי הארטבורד ל-A4 לרוחב ומרכוז התוכן (למצב 2Pocket)
JSX_RESIZE_ARTBOARD_A4_LANDSCAPE = r"""
#target illustrator
function resizeArtboardA4Landscape() {
    var doc = app.activeDocument;
    if (doc.artboards.length === 0) return "NO_ARTBOARD";
    var ab = doc.artboards[0];
    var A4_W = 841.89;
    var A4_H = 595.28;
    var margin = 20;
    var abRect = ab.artboardRect;
    var oldLeft = abRect[0], oldTop = abRect[1];
    ab.artboardRect = [oldLeft, oldTop, oldLeft + A4_W, oldTop - A4_H];
    var availW = A4_W - (margin * 2);
    var availH = A4_H - (margin * 2);
    var items = [];
    for (var i = 0; i < doc.pageItems.length; i++) items.push(doc.pageItems[i]);
    if (items.length === 0) return "OK";
    var group = doc.groupItems.add();
    group.name = "A4FitGroup";
    for (var m = doc.pageItems.length - 1; m >= 0; m--) {
        var item = doc.pageItems[m];
        if (item !== group) try { item.move(group, ElementPlacement.PLACEATBEGINNING); } catch(e) {}
    }
    var gW = group.width;
    var gH = group.height;
    if (gW <= 0) gW = 1;
    if (gH <= 0) gH = 1;
    var scaleGX = (availW / gW) * 100;
    var scaleGY = (availH / gH) * 100;
    var scaleG = Math.min(scaleGX, scaleGY);
    if (scaleG > 100) scaleG = 100;
    group.resize(scaleG, scaleG, true, true, true, true, scaleG);
    var newCX = oldLeft + A4_W / 2;
    var newCY = oldTop - A4_H / 2;
    group.position = [newCX - group.width / 2, newCY + group.height / 2];
    return "OK";
}
resizeArtboardA4Landscape();
"""
JSX_RECOLOR_WHITE = """
#target illustrator
function runRecolor() {
    try {
        var doc = app.activeDocument;
        var layerName = "%TARGET_LAYER%";
        var l = doc.layers.getByName(layerName);
        var white = new CMYKColor();
        white.cyan=0; white.magenta=0; white.yellow=0; white.black=0;
        recolorItems(l.pageItems, white);
    } catch(e) {}
}
function recolorItems(items, color) {
    for (var i = 0; i < items.length; i++) {
        var item = items[i];
        if (item.typename === 'GroupItem') {
            recolorItems(item.pageItems, color);
        } else if (item.typename === 'PathItem' && !item.clipping) {
            item.filled = true; item.fillColor = color; item.stroked = false;
        } else if (item.typename === 'CompoundPathItem') {
            for (var j = 0; j < item.pathItems.length; j++) {
                var p = item.pathItems[j];
                if (!p.clipping) { p.filled = true; p.fillColor = color; p.stroked = false; }
            }
        }
    }
}
runRecolor();
"""
# צביעה ללבן של שכבה בודדת לפי מוצר + שם שכבה (הוראה מהשרת, בלי זיהוי אוטומטי)
JSX_RECOLOR_ONE_LAYER_WHITE = r"""
#target illustrator
function runRecolorOneLayer() {
    var productIndex = "%PROD_IDX%";
    var printLayerName = "%LAYER_NAME%";
    try {
        var doc = app.activeDocument;
        var pLayer = null;
        try {
            var productLayer = doc.layers.getByName(productIndex);
            pLayer = productLayer.layers.getByName(printLayerName);
        } catch(e) {
            return "skip";
        }
        if (!pLayer || pLayer.pageItems.length === 0) return "skip";
        if (!pLayer.visible) pLayer.visible = true;
        var white = new CMYKColor();
        white.cyan = 0; white.magenta = 0; white.yellow = 0; white.black = 0;
        recolorItems(pLayer.pageItems, white);
        return "ok";
    } catch(e) { return "error"; }
}
function recolorItems(items, color) {
    for (var i = 0; i < items.length; i++) {
        var item = items[i];
        if (item.typename === 'GroupItem') {
            recolorItems(item.pageItems, color);
        } else if (item.typename === 'PathItem' && !item.clipping) {
            item.filled = true; item.fillColor = color; item.stroked = false;
        } else if (item.typename === 'CompoundPathItem') {
            for (var j = 0; j < item.pathItems.length; j++) {
                var p = item.pathItems[j];
                if (!p.clipping) { p.filled = true; p.fillColor = color; p.stroked = false; }
            }
        } else if (item.typename === 'TextFrame') {
            if (item.textRange.characterAttributes.fillColor) {
                item.textRange.characterAttributes.fillColor = color;
            }
        }
    }
}
runRecolorOneLayer();
"""
# יצירת ספוט לבן (Spot1) בפוטושופ ושמירה חסינה
JSX_PS_TEMPLATE = r'''
#target photoshop
''' + JSX_SAVE_DTF_PDF + r'''
function main() {
    var previousDialogs = app.displayDialogs;
    app.displayDialogs = DialogModes.NO;
    var filePath = FILE_PATH;
    var savePath = SAVE_PATH;
    var contractPx = CONTRACT_PX;
    try {
        var idOpn = charIDToTypeID("Opn ");
        var desc1 = new ActionDescriptor();
        desc1.putPath(charIDToTypeID("null"), new File(filePath));
        var desc2 = new ActionDescriptor();
        desc2.putUnitDouble(charIDToTypeID("Rslt"), charIDToTypeID("#Rsl"), 300.0);
        desc1.putObject(charIDToTypeID("As  "), charIDToTypeID("PDFG"), desc2);
        executeAction(idOpn, desc1);
        var doc = app.activeDocument;
        // בחירת אזורים לא שקופים
        var idset = charIDToTypeID("setd");
        var desc = new ActionDescriptor();
        var ref = new ActionReference();
        ref.putProperty(charIDToTypeID("Chnl"), charIDToTypeID("fsel"));
        desc.putReference(charIDToTypeID("null"), ref);
        var ref2 = new ActionReference();
        ref2.putEnumerated(charIDToTypeID("Chnl"), charIDToTypeID("Chnl"), charIDToTypeID("Trsp"));
        desc.putReference(charIDToTypeID("T   "), ref2);
        executeAction(idset, desc);
        if (contractPx > 0) {
            try {
                var idCntc = charIDToTypeID("Cntc");
                var descC = new ActionDescriptor();
                descC.putUnitDouble(charIDToTypeID("By  "), charIDToTypeID("#Pxl"), contractPx);
                executeAction(idCntc, descC);
            } catch(e) {}
        }
        var spotChannel = doc.channels.add();
        spotChannel.name = "Spot1";
        spotChannel.kind = ChannelType.SPOTCOLOR;
        var whiteColor = new SolidColor();
        whiteColor.rgb.red = 255; whiteColor.rgb.green = 255; whiteColor.rgb.blue = 255;
        spotChannel.color = whiteColor;
        doc.selection.store(spotChannel);
        doc.selection.deselect();
        saveDtfPDF(doc, savePath);
        doc.close(SaveOptions.DONOTSAVECHANGES);
        writeStatus("SUCCESS");
    } catch(e) {
        try { if (doc) doc.close(SaveOptions.DONOTSAVECHANGES); } catch(_) {}
        writeStatus("ERROR: " + e.message);
    } finally {
        app.displayDialogs = previousDialogs;
    }
}
function writeStatus(msg) {
    var f = new File(STATUS_PATH);
    f.open("w"); f.write(msg); f.close();
}
main();
'''
# ========================================================
# 2. פונקציות ניהול (Python)
# ========================================================
def close_matching_adobe_documents(path, illustrator_app=None):
    """Close only the generated PDF matching path if Adobe still holds it open."""
    target = os.path.normcase(os.path.abspath(path))

    def close_matches(app, app_name):
        if app is None:
            return
        try:
            documents = app.Documents
            for index in range(documents.Count, 0, -1):
                try:
                    document = documents.Item(index)
                    full_name = os.path.normcase(os.path.abspath(str(document.FullName)))
                    if full_name == target:
                        document.Close(2)
                        print(f"   > Closed locked output in {app_name}: {path}")
                except Exception:
                    continue
        except Exception:
            pass

    close_matches(illustrator_app, "Illustrator")
    try:
        photoshop_app = win32com.client.GetActiveObject("Photoshop.Application")
    except Exception:
        photoshop_app = None
    close_matches(photoshop_app, "Photoshop")
    time.sleep(0.5)


def variable_jobs(snapshot, counts=None):
    pages = parse_variable_pages(snapshot, counts)
    result = []
    for target in sorted(pages, key=pages.get):
        match = re.fullmatch(r"(?:P(\d+)_)?(Print_.+_\d+)", target, re.I)
        product, layer = match.groups()
        result.append({
            "prod_idx": product or "1",
            "layer_name": layer,
            "artboard_target": target,
            "suffix": get_layer_suffix(layer),
            "variable": True,
        })
    return result


def run_illustrator_split(source_file_path, order_number, output_folder, order_payload_path=None):
    """מבצע פיצול חכם לפי מוצרים (1, 2...) ולפי שכבות הדפסה"""
    pythoncom.CoInitialize()
    print(f"Opening Master File: {os.path.basename(source_file_path)}")
    payload_pre = {}
    if order_payload_path:
        with open(order_payload_path, encoding="utf-8-sig") as f:
            payload_pre = json.load(f)
    front_print_2pocket = payload_pre.get("front_print_2pocket") or payload_pre.get("frontPrint2Pocket") or False
    master_doc, app = open_illustrator_document(source_file_path)
    try:
        master_doc.Activate()
        app.DoJavaScript(JSX_NORMALIZE_PRINT_PRODUCTS)
        snapshot = app.DoJavaScript(JSX_VARIABLE_PAGES + "\nvariablePages(app.activeDocument);")
        job_list = variable_jobs(snapshot, payload_pre.get("variable_counts"))
        _append_standard_jobs(master_doc, job_list, front_print_2pocket)
    finally:
        master_doc.Close(2)
    if not job_list:
        raise IncompletePrintError("לא נמצאו שכבות הדפסה עם תוכן בקובץ המקור")
    return _export_print_jobs(source_file_path, order_number, output_folder, app, job_list, payload_pre)


def _append_standard_jobs(master_doc, job_list, front_print_2pocket):
    for main_layer in master_doc.Layers:
        prod_idx = main_layer.Name.strip()
        if not prod_idx.isdigit():
            continue
        for sub_layer in main_layer.Layers:
            if not sub_layer.Name.lower().startswith("print"):
                continue
            if re.fullmatch(r"Print_(Front|Back|Right_Sleeve|Left_Sleeve)_\d+", sub_layer.Name, re.I):
                continue  # already inventoried and validated in Illustrator
            if sub_layer.PageItems.Count == 0:
                print(f"Skipping empty layer: Product {prod_idx} - {sub_layer.Name}")
                continue
            suffix = get_layer_suffix(sub_layer.Name)
            if not suffix:
                continue
            # הדפס משתנה: שם השכבה = שם הארטבורד (Print_Back_1 וכו')
            if re.search(r"_\d+$", sub_layer.Name):
                target_artboard = sub_layer.Name if prod_idx == "1" else f"P{prod_idx}_{sub_layer.Name}"
                job_list.append({
                    "prod_idx": prod_idx,
                    "layer_name": sub_layer.Name,
                    "artboard_target": target_artboard,
                    "suffix": suffix,
                })
                continue
            # מצב 2Pocket: רק הדפס קידמי, חיפוש ארטבורד שמכיל "2Pocket" + A4 לרוחב
            if front_print_2pocket and suffix == "PF":
                target_2pocket = None
                try:
                    for k in range(1, master_doc.Artboards.Count + 1):
                        ab = master_doc.Artboards(k)
                        ab_name_lower = ab.Name.lower()
                        if "2pocket" not in ab_name_lower:
                            continue
                        if prod_idx == "1":
                            if "p2" in ab_name_lower or "p3" in ab_name_lower:
                                continue
                            target_2pocket = ab.Name
                            break
                        if f"p{prod_idx}" in ab_name_lower or prod_idx in ab_name_lower:
                            target_2pocket = ab.Name
                            break
                    if not target_2pocket and prod_idx == "1":
                        for k in range(1, master_doc.Artboards.Count + 1):
                            ab = master_doc.Artboards(k)
                            if "2pocket" in ab.Name.lower():
                                target_2pocket = ab.Name
                                break
                except Exception as e:
                    print(f"   [אזהרה] שגיאה בסריקת ארטבורדים (2Pocket): {e}")
                if target_2pocket:
                    job_list.append({
                        "prod_idx": prod_idx,
                        "layer_name": sub_layer.Name,
                        "artboard_target": target_2pocket,
                        "suffix": suffix,
                        "a4_landscape": True
                    })
                continue
            # לוגיקת שרוולים (גישה לפי אינדקס – מונעת שגיאת COM "there is no document")
            base_ab_name = sub_layer.Name
            if "sleeve" in base_ab_name.lower():
                base_ab_name = "Print_Sleeves"
            target_artboard = base_ab_name
            if prod_idx != "1":
                target_artboard = f"P{prod_idx}_{base_ab_name}"
            artboard_exists = False
            try:
                for k in range(1, master_doc.Artboards.Count + 1):
                    ab = master_doc.Artboards(k)
                    if target_artboard.casefold() == ab.Name.strip().casefold():
                        artboard_exists = True
                        break
            except Exception as e:
                print(f"   [אזהרה] שגיאה בסריקת ארטבורדים: {e}")
            if not artboard_exists:
                print(f"Skipping - No matching artboard found for: {target_artboard}")
                continue
            job_list.append({
                "prod_idx": prod_idx,
                "layer_name": sub_layer.Name,
                "artboard_target": target_artboard,
                "suffix": suffix
            })


def _export_print_jobs(source_file_path, order_number, output_folder, app, job_list, payload, only=None):
    files_created = []
    white_print_locations = payload.get("white_print_locations") or []
    if not isinstance(white_print_locations, list):
        white_print_locations = []
    quantity_map = build_quantity_map(payload.get("item_quantities"), job_list)
    # --- שלב 2: ביצוע המשימות ---
    last_4 = str(order_number)[-4:]
    failed_jobs = []
    # Each retry opens a fresh copy of the source. A successful job is never repeated.
    outputs = [(job["prod_idx"], job["suffix"]) for job in job_list]
    if len(outputs) != len(set(outputs)):
        raise IncompletePrintError("שתי שכבות הדפסה מיועדות לאותו שם קובץ")
    pending = deque((job, 1) for job in job_list
                    if only is None or (job["prod_idx"], job["suffix"]) in only)
    while pending:
        job, attempt = pending.popleft()
        work_doc = None
        print(f">> Processing Product {job['prod_idx']}: {job['layer_name']} ({job['suffix']})")
        base_name = f"{last_4}_{job['suffix']}"
        if job['prod_idx'] != "1":
            base_name = f"{last_4}_{job['prod_idx']}_{job['suffix']}"
        # הוספת כמות לשם הקובץ אם נשלחה (לפי מוצר וצד) – בסוגריים
        qty = quantity_map.get((str(job['prod_idx']), job['suffix']))
        if qty is not None:
            base_name = f"{base_name}({qty})"
        final_pdf_name = f"{base_name}.pdf"
        final_pdf_path = os.path.join(output_folder, final_pdf_name)
        editable_pdf_path = os.path.join(output_folder, "Editable", final_pdf_name)
        for output_path in (editable_pdf_path, final_pdf_path):
            if os.path.exists(output_path):
                close_matching_adobe_documents(output_path, app)
        # Preserve the source format. Renaming PDF bytes to .ai can open in
        # Illustrator but later fail on SaveAs with the opaque CONF error.
        source_ext = os.path.splitext(source_file_path)[1].lower()
        if source_ext not in (".pdf", ".ai"):
            source_ext = ".pdf"
        temp_work_path = os.path.join(tempfile.gettempdir(), f"auto-print-work-{uuid.uuid4().hex}{source_ext}")
        try:
            shutil.copyfile(source_file_path, temp_work_path)
            work_doc, app = open_illustrator_document(temp_work_path)
            work_doc.Activate()
            app.DoJavaScript(JSX_NORMALIZE_PRINT_PRODUCTS)
            app.DoJavaScript(JSX_REMOVE_PRINT_SIMULATION_DETAILS)
            # צביעה ללבן: רק אם הרשימה ריקה – זיהוי אוטומטי (שחור בהדפסה + לבן בהדמיה). אם יש רשימה – צובעים רק את מה שברשימה, בלי שום בדיקה.
            try:
                if white_print_locations:
                    # רשימה מהשרת – רק מה שברשימה יצבע ללבן, בלי בדיקת צבע. שום דבר אחר לא נבדק ולא נצבע.
                    print(f"   > Recoloring to white by server list only ({len(white_print_locations)} location(s)), no color check.")
                    for loc in white_print_locations:
                        prod = loc.get("product") or loc.get("prod_idx")
                        if not prod:
                            continue
                        layer_names = resolve_white_print_layer_names(loc, job_list)
                        for layer_name in layer_names:
                            jsx_one = JSX_RECOLOR_ONE_LAYER_WHITE.replace("%PROD_IDX%", str(prod)).replace("%LAYER_NAME%", str(layer_name))
                            try:
                                app.DoJavaScript(jsx_one)
                            except Exception:
                                pass
                    print(f"   > Server white-print recolor done.")
                else:
                    # רשימה ריקה – זיהוי אוטומטי: בודקים שחור בהדפסה + לבן בהדמיה ורק אז צובעים.
                    print(f"   > Checking and recoloring all print layers (auto)...")
                    result_message = app.DoJavaScript(JSX_CHECK_AND_RECOLOR_ALL)
                    print(f"   > Color check completed")
            except Exception as e:
                print(f"   > Error: Color detection/recoloring failed: {e}")
                import traceback
                traceback.print_exc()
            # 1. ניקוי מוצרים
            for i in range(work_doc.Layers.Count, 0, -1):
                l = work_doc.Layers(i)
                if l.Name != job['prod_idx']:
                    try: l.Locked = False; l.Visible = True; l.Delete()
                    except: pass
                else:
                    l.Visible = True; l.Locked = False
                    for j in range(l.Layers.Count, 0, -1):
                        sub = l.Layers(j)
                        if sub.Name != job['layer_name']:
                            try: sub.Locked = False; sub.Visible = True; sub.Delete()
                            except: pass
                        else:
                            sub.Visible = True; sub.Locked = False
            # 2. ניקוי ארטבורדים
            target_idx = -1
            for k in range(work_doc.Artboards.Count):
                ab_name = work_doc.Artboards(k+1).Name
                if job['artboard_target'].casefold() == ab_name.strip().casefold():
                    target_idx = k
                    break
            if target_idx == -1:
                raise RuntimeError(f"Print artboard not found: {job['artboard_target']}")
            work_doc.Artboards.SetActiveArtboardIndex(target_idx)
            for k in range(work_doc.Artboards.Count, 0, -1):
                if k - 1 != target_idx:
                    work_doc.Artboards(k).Delete()
            # מצב 2Pocket: שינוי גודל הדף ל-A4 לרוחב ומרכוז התוכן
            if job.get("a4_landscape"):
                try:
                    app.DoJavaScript(JSX_RESIZE_ARTBOARD_A4_LANDSCAPE)
                    print(f"   > A4 לרוחב (2Pocket) הוחל")
                except Exception as e:
                    print(f"   > אזהרה: שינוי A4 לרוחב נכשל: {e}")
            document_to_save, work_doc = work_doc, None
            pages = {job["artboard_target"]: 1} if job.get("variable") else None
            save_pdf(document_to_save, editable_pdf_path, app=app, print_pages=pages)
            files_created.append({
                "path": editable_pdf_path,
                "output_path": final_pdf_path,
                "job": job,
                "prod_idx": str(job["prod_idx"]),
                "suffix": job["suffix"],
            })
            if attempt > 1:
                print_log.info("Illustrator | %s | הושלם בניסיון %s", job["layer_name"], attempt)
            print(f"   > Created editable copy: {editable_pdf_path}")
        except Exception as e:
            print_log.warning("Illustrator | %s | ניסיון %s | %s", job["layer_name"], attempt, e)
            print(f"Error processing job: {e}")
            if attempt < 3:
                pending.append((job, attempt + 1))
                print(f"Retrying {job['layer_name']} ({attempt + 1}/3)")
            else:
                failed_jobs.append(job["artboard_target"])
            try:
                if work_doc is not None:
                    work_doc.Close(2)
            except: pass
        if os.path.exists(temp_work_path):
            try: os.remove(temp_work_path)
            except: pass
    if failed_jobs:
        raise IncompletePrintError("יצירת קובצי ההדפס נכשלה – " + ", ".join(failed_jobs))
    return files_created


def _missing_output(path):
    try:
        return not Path(path).stat().st_size
    except FileNotFoundError:
        return True


def complete_print_outputs(generated, input_file, order_id, output_base, payload, contract_px, thickness_map):
    # Reconcile the folder too: a file can disappear after Adobe reported a successful save.
    editable = {(e["prod_idx"], e["suffix"]) for e in generated if _missing_output(e["path"])}
    if editable:
        print_log.warning("חסרים קובצי עריכה, משלים %s", sorted(editable))
        _export_print_jobs(input_file, order_id, output_base, None, [e["job"] for e in generated],
                           payload, only=editable)
    missing = [e for e in generated if _missing_output(e["output_path"])]
    if missing:
        print_log.warning("חסרים קובצי דפוס, משלים %s", [e["suffix"] for e in missing])
        run_photoshop_processing(missing, contract_px, thickness_map)
    verify_print_outputs(generated)
    if editable or missing:
        print_log.info("הקבצים החסרים הושלמו")


def verify_print_outputs(generated):
    missing = []
    for entry in generated:
        for field in ("path", "output_path"):
            path = Path(entry[field])
            if _missing_output(path):
                missing.append(f"Editable/{path.name}" if field == "path" else path.name)
    if missing:
        raise IncompletePrintError("קובצי הדפסה חסרים או ריקים – " + ", ".join(missing))
    print_log.info("אומתו %s קובצי עריכה ו-%s קובצי דפוס", len(generated), len(generated))
    print(f"Verified {len(generated)} editable files and {len(generated)} DTF files")


def run_photoshop_processing(files_list, default_contract_px, thickness_map=None):
    pythoncom.CoInitialize()
    max_attempts = 5
    delay_seconds = 3
    for attempt in range(1, max_attempts + 1):
        try:
            ps = win32com.client.Dispatch("Photoshop.Application")
            break
        except Exception as e:
            if attempt < max_attempts:
                print(f"   ניסיון {attempt}/{max_attempts}: חיבור ל-Photoshop נכשל, ממתין {delay_seconds} שניות...")
                time.sleep(delay_seconds)
            else:
                raise RuntimeError("Could not connect to Photoshop for DTF processing") from e
    thickness_map = thickness_map or {}
    failures = []
    pending = deque((entry, 1) for entry in files_list)
    while pending:
        entry, attempt = pending.popleft()
        if isinstance(entry, dict):
            source_path = entry["path"]
            output_path = entry.get("output_path", source_path)
            prod_idx = str(entry.get("prod_idx", "1"))
            suffix = entry.get("suffix", "")
            contract_px = thickness_map.get((prod_idx, suffix), default_contract_px)
        else:
            source_path = output_path = entry
            contract_px = default_contract_px
        print(f"Sending to Photoshop: {os.path.basename(source_path)} ({contract_px}px)")
        try:
            if attempt > 1:
                time.sleep(0.5 * attempt)
                ps = win32com.client.Dispatch("Photoshop.Application")
            export_dtf_pdf(ps, JSX_PS_TEMPLATE, source_path, output_path, contract_px)
            if attempt > 1:
                print_log.info("Photoshop | %s | הושלם בניסיון %s", os.path.basename(output_path), attempt)
            print(f"✅ Photoshop saved: {os.path.basename(output_path)}")
        except Exception as error:
            print_log.warning("Photoshop | %s | ניסיון %s | %s", os.path.basename(output_path), attempt, error)
            print(f"Photoshop export failed: {error}")
            if attempt < 3:
                pending.append((entry, attempt + 1))
            else:
                failures.append(os.path.basename(output_path))
    if failures:
        raise IncompletePrintError("הכנת הקבצים בפוטושופ נכשלה – " + ", ".join(failures))
# ========================================================
class _NumOrderSidebarError(RuntimeError):
    pass


def create_simulation_summary_file(source_file_path, order_number, output_folder, *, full_print_only=False):
    """יוצר קובץ PDF מסכם של ההדמיות + Sidebar_NumOrder עם 4 ספרות אחרונות"""
    pythoncom.CoInitialize()
    qr_paths = {}
    last_4 = str(order_number)[-4:]
    final_pdf_name = f"{last_4}_print.pdf"
    final_pdf_path = os.path.join(output_folder, final_pdf_name)
    print(f">> Generating Simulation Summary: {final_pdf_name}")
    allow_flat_preview = False
    if full_print_only and Path(source_file_path).suffix.lower() == ".pdf":
        import fitz

        with fitz.open(source_file_path) as pdf:
            allow_flat_preview = pdf.is_pdf and pdf.page_count == 1

    # Sidebar_NumOrder — מתיקיית Simulations ליד הקוד (כמו שאר ההדמיות)
    sidebar_numorder_path = os.path.join(BASE_DIR, "Simulations", "Sidebar_NumOrder.ai").replace("\\", "/")
    sidebar_numorder_script = os.path.join(BASE_DIR, "sidebar_numorder_logic.jsx").replace("\\", "/")
    try:
        qr_paths = create_order_qr_images(order_number)
        print(f"   > Created QR images for order {order_number}")
    except Exception as e:
        print(f"   ⚠ Could not create QR images: {e}")
    # שמירה גם ל-current_job.json לגיבוי לסקריפט
    try:
        job_path = os.path.join(BASE_DIR, "current_job.json")
        job = {}
        if os.path.exists(job_path):
            try:
                with open(job_path, "r", encoding="utf-8") as jf:
                    job = json.load(jf)
            except Exception:
                job = {}
        job.update({
            "order_last4": last_4,
            "sidebar_numorder_path": sidebar_numorder_path,
            "show_numorder_sidebar": True,
            "qr_ready_path": qr_paths.get("ready", ""),
            "qr_picked_up_path": qr_paths.get("picked_up", ""),
        })
        with open(job_path, "w", encoding="utf-8") as jf:
            json.dump(job, jf, ensure_ascii=False, indent=4)
    except Exception as e:
        print(f"   ⚠ Could not update current_job.json for NumOrder: {e}")

    def inject_numorder(script, save_path, include_numorder):
        return (
            script
            .replace("SAVE_PATH", json.dumps(save_path))
            .replace("INCLUDE_NUMORDER_SIDEBAR", json.dumps(include_numorder))
            .replace("ORDER_LAST4", json.dumps(last_4))
            .replace("SIDEBAR_NUMORDER_SCRIPT", json.dumps(sidebar_numorder_script))
            .replace("SIDEBAR_NUMORDER_PATH", json.dumps(sidebar_numorder_path))
            .replace("ALLOW_FLAT_PREVIEW", json.dumps(allow_flat_preview))
        )

    def export_summary(include_numorder):
        cleanup_script = JSX_REMOVE_PRINT_SIMULATION_DETAILS if include_numorder else JSX_KEEP_PRINT_ORDER_NUMBER
        source_doc, app = open_illustrator_document(source_file_path)
        try:
            with stage_pdf(final_pdf_path, illustrator=app) as save_path:
                if os.path.exists(final_pdf_path):
                    close_matching_adobe_documents(final_pdf_path, app)
                source_doc.Activate()
                app.DoJavaScript(JSX_NORMALIZE_PRINT_PRODUCTS)
                product_layers = [layer.Name.strip() for layer in source_doc.Layers if layer.Name.strip().isdigit()]
                app.DoJavaScript(cleanup_script)
                if product_layers == ["1"]:
                    preset = app.DoJavaScript(inject_numorder(JSX_CREATE_PRINT_FROM_SCRATCH, save_path, include_numorder))
                    result = str(preset)
                    if not result.startswith("NUMORDER_RETRY: ") and (
                        result.startswith("ERROR:") or not Path(save_path).is_file()
                    ):
                        reason = result if result.startswith("ERROR:") else "Illustrator did not create the temporary PDF"
                        print(f"   > Retrying Product 1 on its original artboard: {reason}")
                        source_doc.Close(2)
                        source_doc = None
                        source_doc, app = open_illustrator_document(source_file_path)
                        source_doc.Activate()
                        app.DoJavaScript(JSX_NORMALIZE_PRINT_PRODUCTS)
                        app.DoJavaScript(cleanup_script)
                        preset = app.DoJavaScript(inject_numorder(JSX_CREATE_SIM_SUMMARY, save_path, include_numorder))
                else:
                    preset = app.DoJavaScript(inject_numorder(JSX_CREATE_SIM_SUMMARY, save_path, include_numorder))
                document_to_close, source_doc = source_doc, None
                document_to_close.Close(2)
                if isinstance(preset, str) and preset.startswith("NUMORDER_RETRY: "):
                    raise _NumOrderSidebarError(preset.removeprefix("NUMORDER_RETRY: "))
        finally:
            if source_doc is not None:
                source_doc.Close(2)
        return preset

    try:
        try:
            preset = export_summary(True)
        except (_NumOrderSidebarError, StagedPDFMissingError) as error:
            print(f"   ⚠ Simulation Summary with the order-number sidebar failed; retrying without it: {error}")
            # Adding the sidebar can resize artwork before failing. Reopen the original.
            preset = export_summary(False)
        print(f"   > Created Summary: {final_pdf_name} using {preset}")
    finally:
        remove_temporary_qr_images(qr_paths)
# 3. נקודת כניסה ראשית
# ========================================================
def prepare_print(input_file, order_id, thickness="2px", order_payload_path=None):
    payload = {}
    if order_payload_path:
        with open(order_payload_path, encoding="utf-8-sig") as f:
            payload = json.load(f)
    full_print = payload.get("full_print_only", payload.get("fullPrintOnly"))
    full_print_only = str(full_print).strip().lower() in {"true", "1", "on"}

    with open("config.json", encoding="utf-8-sig") as f:
        output_base = json.load(f).get("print_folder_path") or "C:/Temp/Print"
    os.makedirs(output_base, exist_ok=True)

    if full_print_only:
        print("Full print file only — skipping side files.")
        create_simulation_summary_file(input_file, order_id, output_base, full_print_only=True)
        return

    contract_px = parse_thickness_value("2px" if thickness is None else str(thickness).strip() or "2px")
    thickness_mode = str(payload.get("thickness_mode") or payload.get("thicknessMode") or "uniform").lower()
    thickness_map = None
    if thickness_mode == "per_location":
        logo_thicknesses = payload.get("logo_thicknesses") or payload.get("logoThicknesses") or []
        try:
            thickness_map = build_thickness_map(logo_thicknesses)
        except (AttributeError, TypeError, ValueError) as error:
            print(f"   > Invalid per-location thickness; using {contract_px}px: {error}")

    print("Step 1: Illustrator Splitting...")
    generated = run_illustrator_split(input_file, order_id, output_base, order_payload_path)
    try:
        create_simulation_summary_file(input_file, order_id, output_base)
    except Exception as error:
        if not generated:
            raise
        print(f"   ⚠ Simulation Summary failed for order {order_id}: {error}")
    if generated:
        print("Step 2: Photoshop Processing...")
        run_photoshop_processing(generated, contract_px, thickness_map)
        complete_print_outputs(generated, input_file, order_id, output_base, payload, contract_px, thickness_map)


if __name__ == "__main__":
    if not 3 <= len(sys.argv) <= 5:
        sys.exit("Usage: prepare_print.py <input_file> <order_id> [thickness] [order_payload_path]")
    start_print_log(sys.argv[2], "הכנה לדפוס")
    try:
        prepare_print(*sys.argv[1:])
    except IncompletePrintError as error:
        print_log.error("%s", error)
        print(f"PRINT_ERROR: {error}", flush=True)
        sys.exit(1)
    except Exception as error:
        print_log.error("%s", error)
        raise
    print("Done.")
