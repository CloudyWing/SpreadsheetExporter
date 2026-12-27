using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml;
using ClosedXML.Excel;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

/// <summary>
/// 在存檔前計算整本活頁簿。
/// </summary>
internal static class WorkbookCalculator {
    /// <summary>
    /// 計算活頁簿的公式，並回報是否全部算完，以及無法存檔的結果。
    /// </summary>
    /// <param name="workbook">即將存檔的活頁簿。</param>
    /// <returns>是否有公式沒有算完，以及文字結果含 XML 不允許的字元的公式儲存格。</returns>
    public static (bool IsIncomplete, IReadOnlyList<IXLCell> UnwritableCells) Calculate(XLWorkbook workbook) {
        IXLCell? pending = GetFormulaCells(workbook).FirstOrDefault(x => x.NeedsRecalculation);
        if (pending is not null) {
            // 讀取任一格的值時，ClosedXML 會計算整本活頁簿
            Evaluate(pending);
        }

        // ClosedXML 存檔時會逐格再算，可能算出新的結果，因此先算到沒有公式能再算出結果，才能檢查到所有寫出的結果
        IXLCell[] remaining = GetRemainingCells(workbook);
        int previousCount;
        do {
            previousCount = remaining.Length;
            foreach (IXLCell cell in remaining) {
                Evaluate(cell);
            }

            remaining = GetRemainingCells(workbook);
        } while (remaining.Length > 0 && remaining.Length < previousCount);

        return (remaining.Length > 0, [.. GetFormulaCells(workbook).Where(HasUnwritableResult)]);
    }

    private static void Evaluate(IXLCell cell) {
        try {
            _ = cell.Value;
        } catch (Exception ex) when (ex is not OutOfMemoryException) {
            // 循環參照等情況使計算中途停止，是否算完由重算旗標判定
        }
    }

    private static IXLCell[] GetRemainingCells(XLWorkbook workbook) {
        // 子類別可能已觸發過計算，此時讀取不會拋出例外，因此不能以有無例外判定是否算完
        return [.. GetFormulaCells(workbook).Where(x => x.NeedsRecalculation)];
    }

    private static bool HasUnwritableResult(IXLCell cell) {
        // 公式文字本身含不允許的字元時，換掉結果仍無法存檔，維持拋出例外
        return !cell.NeedsRecalculation
            && cell.CachedValue.IsText
            && !IsXmlText(cell.CachedValue.GetText())
            && IsXmlText(cell.FormulaA1);
    }

    private static bool IsXmlText(string text) {
        for (int i = 0; i < text.Length; i++) {
            if (XmlConvert.IsXmlChar(text[i])) {
                continue;
            }

            if (i + 1 == text.Length || !char.IsSurrogatePair(text[i], text[i + 1])) {
                return false;
            }

            i++;
        }

        return true;
    }

    private static IEnumerable<IXLCell> GetFormulaCells(XLWorkbook workbook) {
        return workbook.Worksheets.SelectMany(UnparsableFormulaIsolation.GetFormulaCells);
    }
}
