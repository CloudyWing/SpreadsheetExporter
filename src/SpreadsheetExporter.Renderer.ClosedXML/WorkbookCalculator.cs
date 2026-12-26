using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

/// <summary>
/// 在存檔前計算整本活頁簿。
/// </summary>
internal static class WorkbookCalculator {
    /// <summary>
    /// 計算活頁簿的公式，並回報是否全部算完。
    /// </summary>
    /// <param name="workbook">即將存檔的活頁簿。</param>
    /// <returns>若所有公式都已算完則為 <see langword="true"/>；否則為 <see langword="false"/>。</returns>
    public static bool TryCalculateAll(XLWorkbook workbook) {
        IXLCell? pending = GetFormulaCells(workbook).FirstOrDefault(x => x.NeedsRecalculation);
        if (pending is null) {
            return true;
        }

        try {
            // 讀取任一格的值時，ClosedXML 會計算整本活頁簿
            _ = pending.Value;
        } catch (Exception ex) when (ex is not OutOfMemoryException) {
            // 循環參照等情況使計算中途停止，是否算完由下方的重算旗標判定
        }

        // 子類別可能已觸發過計算，此時讀取不會拋出例外，因此不能以有無例外判定
        return !GetFormulaCells(workbook).Any(x => x.NeedsRecalculation);
    }

    private static IEnumerable<IXLCell> GetFormulaCells(XLWorkbook workbook) {
        return workbook.Worksheets.SelectMany(UnparsableFormulaIsolation.GetFormulaCells);
    }
}
