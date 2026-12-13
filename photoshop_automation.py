import os
import json
import re
import time
from pathlib import Path

import pythoncom
import win32com.client

from illustrator_ops import stage_pdf


JSX_SAVE_DTF_PDF = r'''
function saveDtfPDF(doc, savePath) {
    var file = new File(savePath);
    var options = new PDFSaveOptions();
    // Match Press Quality's PDF compatibility while preserving DTF color and transparency.
    options.PDFCompatibility = PDFCompatibility.PDF14;
    options.PDFStandard = PDFStandard.NONE;
    options.spotColors = true;
    options.alphaChannels = false;
    options.layers = false;
    // Keep Spot1 as a native channel when Photoshop reopens the PDF.
    options.preserveEditing = true;
    options.downSample = PDFResample.NONE;
    options.encoding = PDFEncoding.NONE;
    options.optimizeForWeb = false;

    for (var attempt = 1; ; attempt++) {
        try {
            if (file.exists && !file.remove()) throw new Error("Could not clear temporary PDF");
            doc.saveAs(file, options, true, Extension.LOWERCASE);
            return;
        } catch (error) {
            if (attempt === 3) throw new Error("DTF PDF save failed after 3 attempts: " + error.message);
            $.sleep(750 * attempt);
        }
    }
}
'''

# =========================================================
# סקריפט JSX (הגרסה הסופית, עובדת)
# =========================================================
JSX_TEMPLATE = r'''
#target photoshop
''' + JSX_SAVE_DTF_PDF + r'''

function writeStatus(msg) {
    var f = new File(STATUS_PATH);
    f.open("w");
    f.write(msg);
    f.close();
}

function main() {
    
    app.preferences.rulerUnits = Units.PIXELS;
    app.preferences.typeUnits = TypeUnits.PIXELS;

    var filePath = FILE_PATH;
    var savePath = SAVE_PATH; 
    var contractPx = CONTRACT_PX; 

    try {
        // ---------------------------------------------------
        // 1. פתיחה (Action Manager)
        // ---------------------------------------------------
        var idOpn = charIDToTypeID("Opn ");
        var desc1 = new ActionDescriptor();
        desc1.putPath(charIDToTypeID("null"), new File(filePath));
        var desc2 = new ActionDescriptor();
        desc2.putEnumerated(charIDToTypeID("CrpT"), charIDToTypeID("CrpT"), charIDToTypeID("BndB"));
        desc2.putUnitDouble(charIDToTypeID("Rslt"), charIDToTypeID("#Rsl"), 300.000000);
        desc2.putEnumerated(charIDToTypeID("Md  "), charIDToTypeID("ClrS"), charIDToTypeID("RGBC"));
        desc2.putBoolean(charIDToTypeID("Trns"), true);
        desc2.putBoolean(charIDToTypeID("AntA"), true);
        desc1.putObject(charIDToTypeID("As  "), charIDToTypeID("PDFG"), desc2);
        executeAction(idOpn, desc1);

        var doc = app.activeDocument;
        if (doc.width.value < 1) throw new Error("File empty");

        // ---------------------------------------------------
        // 2. בחירה (Selection)
        // ---------------------------------------------------
        var idset = charIDToTypeID("setd");
        var desc = new ActionDescriptor();
        var ref = new ActionReference();
        ref.putProperty(charIDToTypeID("Chnl"), charIDToTypeID("fsel"));
        desc.putReference(charIDToTypeID("null"), ref);
        var ref2 = new ActionReference();
        ref2.putEnumerated(charIDToTypeID("Chnl"), charIDToTypeID("Chnl"), charIDToTypeID("Trsp"));
        desc.putReference(charIDToTypeID("T   "), ref2);
        executeAction(idset, desc);

        // ---------------------------------------------------
        // 3. כיווץ (Contract)
        // ---------------------------------------------------
        try {
            var idCntc = charIDToTypeID("Cntc");
            var descC = new ActionDescriptor();
            descC.putUnitDouble(charIDToTypeID("By  "), charIDToTypeID("#Pxl"), contractPx);
            descC.putBoolean(charIDToTypeID("FrCn"), true);
            executeAction(idCntc, descC);
        } catch(e) {}

        // ---------------------------------------------------
        // 4. יצירת ספוט לבן (DOM)
        // ---------------------------------------------------
        var spotChannel;
        try {
            spotChannel = doc.channels.add();
            spotChannel.name = "Spot1";
            
            spotChannel.kind = ChannelType.SPOTCOLOR;
            spotChannel.opacity = 0; 

            var whiteColor = new SolidColor();
            whiteColor.rgb.red = 255;
            whiteColor.rgb.green = 255;
            whiteColor.rgb.blue = 255;
            spotChannel.color = whiteColor;

            doc.selection.store(spotChannel);

        } catch(e) {
             try { doc.selection.store(doc.channels.getByName("Spot1")); } catch(_){}
        }

        doc.selection.deselect();

        // ---------------------------------------------------
        // 5. וידוא תצוגה (הדלקת עיניים)
        // ---------------------------------------------------
        try {
            var visibleChannels = new Array();
            var componentChannels = doc.componentChannels;
            for (var i = 0; i < componentChannels.length; i++) {
                visibleChannels.push(componentChannels[i]);
            }
            if (spotChannel) visibleChannels.push(spotChannel);
            doc.activeChannels = visibleChannels;
        } catch(e) {}

        // ---------------------------------------------------
        // 6. שמירת קובץ DTF ל-RIP
        // ---------------------------------------------------
        saveDtfPDF(doc, savePath);
        doc.close(SaveOptions.DONOTSAVECHANGES);
        writeStatus("SUCCESS");

    } catch(e) {
        try { if(doc) doc.close(SaveOptions.DONOTSAVECHANGES); } catch(_) {}
        writeStatus("CRITICAL: " + e.message);
    }
}

main();
'''


def _validate_white_plate(pdf):
    # Photoshop puts the printable Spot1 color in a PDF Separation color space.
    spot_color = re.compile(r"\[\s*/Separation\s+/Spot1(?=[\s/<\[])")
    if not any(spot_color.search(pdf.xref_object(xref)) for xref in range(1, pdf.xref_length())):
        raise RuntimeError("Photoshop's DTF PDF is missing the Spot1 white ink separation")


def export_dtf_pdf(ps, template, source_path, output_path, contract_px):
    with stage_pdf(output_path, validate=_validate_white_plate) as staged_path:
        status_path = Path(staged_path + ".status.txt")
        jsx_file = Path(staged_path + ".jsx")
        jsx = (
            template.replace("FILE_PATH", json.dumps(Path(source_path).absolute().as_posix()))
            .replace("SAVE_PATH", json.dumps(staged_path))
            .replace("STATUS_PATH", json.dumps(status_path.as_posix()))
            .replace("CONTRACT_PX", str(contract_px))
        )
        try:
            jsx_file.write_text(jsx, encoding="utf-8")
            ps.DoJavaScript(f'$.evalFile(new File({json.dumps(jsx_file.as_posix())}))')
            for _ in range(300):
                if status_path.is_file():
                    break
                time.sleep(0.1)
            if not status_path.is_file():
                raise RuntimeError("Photoshop did not report a result within 30 seconds")
            status = status_path.read_text(encoding="utf-8").strip()
            if status != "SUCCESS":
                raise RuntimeError(status)
        finally:
            jsx_file.unlink(missing_ok=True)
            status_path.unlink(missing_ok=True)


# =========================================================
# Python Runner - הפונקציה המקושרת (run_photoshop_action)
# =========================================================
def run_photoshop_action(files_list, contract_px=2):
    """
    מריץ את תהליך הספוט הלבן על רשימת קבצים ספציפית.
    מחזיר גנרטור להתקדמות.
    """
    if not files_list:
        yield 1.0, "לא נמצאו קבצים לעיבוד."
        return

    pythoncom.CoInitialize()
    try:
        ps = win32com.client.Dispatch("Photoshop.Application")
    except Exception as e:
        yield 0.0, f"שגיאת חיבור לפוטושופ: {e}"
        return

    total_files = len(files_list)
    
    failures = []
    for i, full_path in enumerate(files_list):
        filename = os.path.basename(full_path)
        
        # בדיקה האם הקובץ קיים לפני שמתחילים
        if not os.path.exists(full_path):
            # מדלגים, אבל מעדכנים התקדמות
            yield (i + 1) / total_files, f"מדלג על {filename}: קובץ לא נמצא."
            continue

        yield (i + 1) / total_files, f"מעבד: {filename}..."
        try:
            export_dtf_pdf(ps, JSX_TEMPLATE, full_path, full_path, contract_px)
        except Exception as e:
            failures.append(f"{filename} ({e})")
            yield (i + 1) / total_files, f"שגיאה בעיבוד {filename}: {e}"
        else:
            yield (i + 1) / total_files, f"סיים {filename}: [SUCCESS_SAVED_DTF_SPOT]"

    if failures:
        raise RuntimeError("Photoshop could not prepare DTF files: " + "; ".join(failures))
    yield "DONE", "תהליך פוטושופ הושלם."
