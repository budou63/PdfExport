import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MODULE = (ROOT / "modPdfExport.txt").read_text(encoding="utf-8")
NO_FILL = (ROOT / "modNoFillExport.txt").read_text(encoding="utf-8")
FORM = (ROOT / "frmPdfExport.txt").read_text(encoding="utf-8")


def procedure(source, name):
    match = re.search(
        r"^\s*(Public|Private|Friend)\s+(Sub|Function)\s+"
        + re.escape(name)
        + r"\s*\(",
        source,
        flags=re.IGNORECASE | re.MULTILINE,
    )
    if not match:
        raise AssertionError("Procedure not found: " + name)
    kind = match.group(2)
    end = re.search(r"^\s*End " + kind + r"\s*$", source[match.end() :], re.IGNORECASE | re.MULTILINE)
    if not end:
        raise AssertionError("Procedure end not found: " + name)
    start = match.start()
    finish = match.end() + end.end()
    return source[start:finish]


class PdfNoFillExportTests(unittest.TestCase):
    def test_pdf_entry_uses_captured_workbook_and_temp_copy_only(self):
        export = procedure(MODULE, "PDF_出力実行")
        self.assertIn("Call ExportWorksheetPdfFromTempCopy(wb, ws.Name, fn", export)
        self.assertNotIn("ws.ExportAsFixedFormat", export)
        self.assertNotIn("wb.Activate", export)
        self.assertIn("ユニークファイル名生成(outDir, baseName, \".pdf\")", export)
        self.assertIn("savedScreenUpdating = Application.ScreenUpdating", export)
        self.assertIn("savedDisplayAlerts = Application.DisplayAlerts", export)
        self.assertIn("Application.ScreenUpdating = savedScreenUpdating", export)
        self.assertIn("Application.DisplayAlerts = savedDisplayAlerts", export)

    def test_full_workbook_copy_preserves_reference_sheets_and_exports_selected_sheet(self):
        export = procedure(MODULE, "ExportWorksheetPdfFromTempCopy")
        self.assertIn("sourceWb.SaveCopyAs tempPath", export)
        self.assertIn("Workbooks.Open", export)
        self.assertIn("Set tempWs = tempWb.Worksheets(sheetName)", export)
        self.assertIn("ClearWorksheetFillsForPdf(tempWs)", export)
        self.assertIn("tempWs.ExportAsFixedFormat", export)
        self.assertIn("IgnorePrintAreas:=False", export)
        self.assertIn("From:=CLng(fromPage), To:=CLng(toPage)", export)
        self.assertNotIn("Worksheet.Copy", export)
        self.assertNotIn("DeleteUnselectedSheets", export)
        self.assertNotIn("sourceWb.Save ", export)

    def test_temp_workbook_open_is_macro_disabled_and_does_not_update_links(self):
        export = procedure(MODULE, "ExportWorksheetPdfFromTempCopy")
        self.assertIn("Application.AutomationSecurity = msoAutomationSecurityForceDisable", export)
        self.assertIn("UpdateLinks:=0", export)
        self.assertIn("AddToMru:=False", export)
        self.assertIn("Application.AutomationSecurity = savedAutomationSecurity", export)
        self.assertIn("Application.EnableEvents = savedEnableEvents", export)
        self.assertIn("Application.DisplayAlerts = savedDisplayAlerts", export)
        self.assertIn("savedCalculation = Application.Calculation", export)
        self.assertIn("Application.Calculation = savedCalculation", export)
        self.assertIn("Application.ScreenUpdating = savedScreenUpdating", export)

    def test_temp_files_are_in_unique_user_local_folder_and_cleaned_up(self):
        helper = procedure(MODULE, "CreatePrivatePdfTempFolder")
        export = procedure(MODULE, "ExportWorksheetPdfFromTempCopy")
        self.assertIn('Environ$("LOCALAPPDATA")', helper)
        self.assertIn('"PdfExport"', helper)
        self.assertIn('"Temp"', helper)
        self.assertIn("fso.GetTempName", helper)
        self.assertNotIn('Environ$("TEMP")', helper)
        self.assertIn("fso.DeleteFolder tempFolder, True", export)
        self.assertIn("一時データの残存場所", export)
        self.assertIn("fso.FileExists(pdfPath)", export)

    def test_direct_cell_fill_and_regular_conditional_fill_are_cleared_strictly(self):
        clear = procedure(NO_FILL, "ClearWorksheetFillsForPdf")
        self.assertIn("ws.UsedRange", clear)
        self.assertIn("targetRange.Interior.Pattern = xlNone", clear)
        self.assertIn("Case Else", clear)
        self.assertIn("condition.Interior.Pattern = xlNone", clear)
        self.assertIn("condition.Interior.Pattern <> xlNone", clear)
        self.assertNotIn("On Error Resume Next", clear)

    def test_color_scale_and_data_bar_fills_are_neutralized_without_deleting_rules(self):
        clear = procedure(NO_FILL, "ClearWorksheetFillsForPdf")
        self.assertIn("Case xlColorScale", clear)
        self.assertIn("criterion.FormatColor.Color = whiteColor", clear)
        self.assertIn("Case xlDataBar", clear)
        self.assertIn("dataBar.BarColor.Color = whiteColor", clear)
        self.assertIn("dataBar.AxisColor.Color = whiteColor", clear)
        self.assertIn("dataBar.BarBorder.Color.Color = whiteColor", clear)
        self.assertIn("negativeBarFormat.ColorType = xlDataBarColor", clear)
        self.assertIn("negativeBarFormat.Color.Color = whiteColor", clear)
        self.assertIn("negativeBarFormat.BorderColorType = xlDataBarColor", clear)
        self.assertIn("negativeBarFormat.BorderColor.Color = whiteColor", clear)
        self.assertIn("Case xlIconSet", clear)
        self.assertNotIn("condition.Delete", clear)
        self.assertNotIn("conditions.Delete", clear)

    def test_existing_fill_removal_print_workflow_and_form_contract_remain(self):
        printing = procedure(FORM, "cmdPrint_Click")
        self.assertIn("CaptureInteriors(printWb, names)", printing)
        self.assertIn("ApplyNoFill printWb, captured", printing)
        self.assertIn("RestoreAndVerifyPrintInteriors(printWb, captured)", printing)
        export = procedure(FORM, "cmdExport_Click")
        self.assertIn("modApi.PdfExport_PdfExport", export)
        self.assertIn("modApi.PdfExport_ExcelExport", export)
        self.assertIn("modApi.PdfExport_ExcelExportFormula", export)
        self.assertNotIn("optPdfNoFill", FORM)
        self.assertNotIn("塗りつぶしあり／なし", FORM)
        self.assertIn(".Height = 500", procedure(FORM, "UserForm_Initialize"))


if __name__ == "__main__":
    unittest.main()
