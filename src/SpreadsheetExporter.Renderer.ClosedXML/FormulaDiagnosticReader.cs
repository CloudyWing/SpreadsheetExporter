using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ClosedXML.Excel;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

/// <summary>
/// 由存檔後的活頁簿讀取公式診斷。
/// </summary>
internal static class FormulaDiagnosticReader {
    /// <summary>
    /// 讀取有錯誤結果或沒有結果的公式儲存格。
    /// </summary>
    /// <param name="workbook">已存檔的活頁簿。</param>
    /// <param name="evaluatesFormulas">若存檔時有計算公式則為 <see langword="true" />；否則為 <see langword="false" />。</param>
    /// <param name="isolation">無法解析公式的隔離結果；沒有隔離時為 <see langword="null" />。</param>
    /// <returns>依工作表順序、列、欄排序的唯讀診斷清單。</returns>
    public static IReadOnlyList<FormulaDiagnostic> Read(
        XLWorkbook workbook, bool evaluatesFormulas, UnparsableFormulaIsolation? isolation
    ) {
        List<FormulaDiagnostic> diagnostics = [];

        foreach (IXLWorksheet worksheet in workbook.Worksheets.OrderBy(x => x.Position)) {
            IOrderedEnumerable<IXLCell> cells = UnparsableFormulaIsolation.GetFormulaCells(worksheet)
                .OrderBy(x => x.Address.RowNumber)
                .ThenBy(x => x.Address.ColumnNumber);

            foreach (IXLCell cell in cells) {
                if (GetStatus(cell, evaluatesFormulas, isolation) is not FormulaDiagnosticStatus status) {
                    continue;
                }

                string? errorValue = status == FormulaDiagnosticStatus.ErrorResult
                    ? cell.CachedValue.ToString(CultureInfo.InvariantCulture)
                    : null;
                diagnostics.Add(new FormulaDiagnostic(
                    worksheet.Name,
                    cell.Address.ColumnNumber - 1,
                    cell.Address.RowNumber - 1,
                    status,
                    errorValue
                ));
            }
        }

        return diagnostics.AsReadOnly();
    }

    private static FormulaDiagnosticStatus? GetStatus(
        IXLCell cell, bool evaluatesFormulas, UnparsableFormulaIsolation? isolation
    ) {
        if (!evaluatesFormulas) {
            return FormulaDiagnosticStatus.EvaluationDisabled;
        }

        if (isolation?.GetStatus(cell) is FormulaDiagnosticStatus isolatedStatus) {
            return isolatedStatus;
        }

        // 只讀取快取結果與重算旗標。讀取儲存格的值會觸發計算，使診斷與已寫出的檔案不一致
        if (cell.NeedsRecalculation || cell.CachedValue.IsBlank) {
            return FormulaDiagnosticStatus.NotCalculated;
        }

        return cell.CachedValue.IsError ? FormulaDiagnosticStatus.ErrorResult : null;
    }
}
