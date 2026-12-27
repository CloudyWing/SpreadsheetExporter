using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using OpenXmlPackaging = DocumentFormat.OpenXml.Packaging;
using OpenXmlSpreadsheet = DocumentFormat.OpenXml.Spreadsheet;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

/// <summary>
/// 改寫已存檔套件中的公式儲存格。
/// </summary>
internal static class FormulaPackageRewriter {
    /// <summary>
    /// 寫回隔離的原公式、移除失效的結果，並補上檔案缺少的計算結果與結果型別。
    /// </summary>
    /// <param name="workbook">已存檔的活頁簿。</param>
    /// <param name="package">存檔內容，須可讀寫且可定位。</param>
    /// <param name="isolation">公式的隔離結果；沒有隔離時為 <see langword="null"/>。</param>
    /// <param name="evaluatesFormulas">若存檔時要計算公式則為 <see langword="true"/>；否則為 <see langword="false"/>。</param>
    public static void Rewrite(
        XLWorkbook workbook, MemoryStream package, UnparsableFormulaIsolation? isolation, bool evaluatesFormulas
    ) {
        IXLCell[] calculatedArrays = isolation is null || !evaluatesFormulas
            ? []
            : [
                .. workbook.Worksheets
                    .SelectMany(UnparsableFormulaIsolation.GetFormulaCells)
                    .Where(x => x.HasArrayFormula && !x.NeedsRecalculation)
                    .DistinctBy(x => (x.Worksheet.Name, x.FormulaReference.ToStringRelative()))
            ];

        // 暫代公式的 #N/A 會被 IFERROR、COUNT、ISERROR 等函式算成看似正常的結果，因此引用端的結果一律移除
        isolation?.InvalidateDependents(workbook);

        // 陣列公式的結果會寫入整個範圍，範圍內已沒有公式的儲存格也要移除結果
        ILookup<string, string> staleCells = calculatedArrays
            .Where(x => x.NeedsRecalculation)
            .SelectMany(UnparsableFormulaIsolation.GetArrayCells)
            .ToLookup(x => x.Worksheet.Name, x => x.Address.ToStringRelative());

        using OpenXmlPackaging.SpreadsheetDocument document = OpenXmlPackaging.SpreadsheetDocument.Open(
            package, true, new OpenXmlPackaging.OpenSettings { AutoSave = false }
        );
        OpenXmlPackaging.WorkbookPart workbookPart = document.WorkbookPart
            ?? throw new InvalidOperationException("The workbook does not contain a workbook part.");
        OpenXmlSpreadsheet.Sheets sheets = workbookPart.Workbook?.Sheets
            ?? throw new InvalidOperationException("The workbook does not contain any sheets.");
        ILookup<string, UnparsableFormulaIsolation.IsolatedFormula>? isolatedBySheet =
            isolation?.Formulas.ToLookup(x => x.Cell.Worksheet.Name);

        foreach (OpenXmlSpreadsheet.Sheet sheet in sheets.Elements<OpenXmlSpreadsheet.Sheet>()) {
            if (sheet.Name?.Value is not string name || sheet.Id?.Value is not string relationshipId) {
                throw new InvalidOperationException("A sheet of the workbook has no name or relationship identifier.");
            }

            UnparsableFormulaIsolation.IsolatedFormula[] isolated =
                isolatedBySheet is null ? [] : [.. isolatedBySheet[name]];
            OpenXmlPackaging.WorksheetPart worksheetPart =
                (OpenXmlPackaging.WorksheetPart)workbookPart.GetPartById(relationshipId);

            RewriteCells(worksheetPart, workbook.Worksheet(name), isolated, staleCells[name], evaluatesFormulas);
            RestoreTableFormulas(
                worksheetPart, isolated, isolation?.ColumnFormulas.Where(x => x.SheetName == name) ?? []
            );
        }
    }

    private static void RewriteCells(
        OpenXmlPackaging.WorksheetPart worksheetPart,
        IXLWorksheet source,
        IReadOnlyList<UnparsableFormulaIsolation.IsolatedFormula> isolated,
        IEnumerable<string> staleCells,
        bool evaluatesFormulas
    ) {
        Dictionary<string, UnparsableFormulaIsolation.IsolatedFormula> isolatedByAddress = isolated
            .SelectMany(x => x.Addresses, (x, address) => (Address: address.ToStringRelative(), Formula: x))
            .DistinctBy(x => x.Address)
            .ToDictionary(x => x.Address, x => x.Formula);
        HashSet<string> staleAddresses = [.. isolatedByAddress.Keys, .. staleCells];
        Dictionary<string, IXLCell> calculatedCells = [];

        foreach (IXLCell cell in UnparsableFormulaIsolation.GetFormulaCells(source)) {
            if (cell.NeedsRecalculation) {
                staleAddresses.Add(cell.Address.ToStringRelative());
            } else if (evaluatesFormulas) {
                calculatedCells.Add(cell.Address.ToStringRelative(), cell);
            }
        }

        if (staleAddresses.Count == 0 && calculatedCells.Count == 0) {
            return;
        }

        OpenXmlSpreadsheet.Worksheet worksheet = worksheetPart.Worksheet
            ?? throw new InvalidOperationException("A worksheet part does not contain a worksheet.");
        bool changed = false;

        foreach (OpenXmlSpreadsheet.Cell cell in worksheet.Descendants<OpenXmlSpreadsheet.Cell>()) {
            if (cell.CellReference?.Value is not string address) {
                continue;
            }

            if (staleAddresses.Contains(address)) {
                changed |= cell.DataType is not null || cell.CellValue is not null;
                cell.DataType = null;
                cell.CellValue = null;
                if (isolatedByAddress.TryGetValue(address, out UnparsableFormulaIsolation.IsolatedFormula? formula)) {
                    cell.CellFormula = CreateCellFormula(formula, address);
                    changed = true;
                }
            } else if (calculatedCells.TryGetValue(address, out IXLCell? calculated)) {
                if (cell.CellValue is null && !calculated.CachedValue.IsBlank) {
                    // 寫出該儲存格之後才算出結果時，檔案中沒有結果，補上後診斷才會與檔案一致
                    cell.CellValue = new OpenXmlSpreadsheet.CellValue(ToFileText(calculated.CachedValue));
                    cell.DataType = GetResultType(calculated.CachedValue);
                    changed = true;
                } else if (cell.DataType is null
                    && cell.CellValue?.Text == ToFileText(calculated.CachedValue)
                    && GetResultType(calculated.CachedValue) is OpenXmlSpreadsheet.CellValues resultType
                ) {
                    // ClosedXML 存檔時逐格計算，途中遇到循環參照或沒有實作的運算會拋出例外，
                    // 觸發計算的儲存格因此可能只寫出結果而沒有型別，Excel 無法開啟這種文字或錯誤值
                    cell.DataType = resultType;
                    changed = true;
                }
            }
        }

        // ClosedXML 以儲存格的計算結果填入超連結的顯示文字，移除結果的儲存格須一併清除
        foreach (OpenXmlSpreadsheet.Hyperlink hyperlink in worksheet.Descendants<OpenXmlSpreadsheet.Hyperlink>()) {
            if (hyperlink.Reference?.Value is string reference
                && staleAddresses.Contains(reference.Split(':')[0])
                && !string.IsNullOrEmpty(hyperlink.Display?.Value)
            ) {
                hyperlink.Display = "";
                changed = true;
            }
        }

        if (changed) {
            worksheet.Save();
        }
    }

    private static OpenXmlSpreadsheet.CellFormula? CreateCellFormula(
        UnparsableFormulaIsolation.IsolatedFormula formula, string address
    ) {
        if (formula.ArrayRange is null) {
            return new OpenXmlSpreadsheet.CellFormula(formula.Formula);
        }

        // 陣列公式只寫在範圍的第一格
        return address == formula.ArrayRange.FirstAddress.ToStringRelative()
            ? new OpenXmlSpreadsheet.CellFormula(formula.Formula) {
                FormulaType = OpenXmlSpreadsheet.CellFormulaValues.Array,
                Reference = formula.ArrayRange.ToStringRelative()
            }
            : null;
    }

    private static string ToFileText(XLCellValue value) {
        // 格式與 ClosedXML 寫出計算結果時相同，數字取 15 位有效數字
        return value.Type switch {
            XLDataType.Boolean => value.GetBoolean() ? "1" : "0",
            XLDataType.Text => value.GetText(),
            XLDataType.Error => value.ToString(CultureInfo.InvariantCulture),
            _ => value.GetUnifiedNumber().ToString("G15", CultureInfo.InvariantCulture)
        };
    }

    private static OpenXmlSpreadsheet.CellValues? GetResultType(XLCellValue value) {
        return value.Type switch {
            XLDataType.Text => OpenXmlSpreadsheet.CellValues.String,
            XLDataType.Boolean => OpenXmlSpreadsheet.CellValues.Boolean,
            XLDataType.Error => OpenXmlSpreadsheet.CellValues.Error,
            _ => null
        };
    }

    private static void RestoreTableFormulas(
        OpenXmlPackaging.WorksheetPart worksheetPart,
        IReadOnlyList<UnparsableFormulaIsolation.IsolatedFormula> isolated,
        IEnumerable<(string SheetName, string TableRange, int FieldIndex, string Formula)> consistentColumns
    ) {
        if (isolated.Count == 0) {
            return;
        }

        // 儲存格被複製時，多個儲存格會有相同的暫代公式與原公式
        Dictionary<string, string> originalFormulas = isolated
            .DistinctBy(x => x.Placeholder)
            .ToDictionary(x => x.Placeholder, x => x.Formula);
        foreach (OpenXmlPackaging.TableDefinitionPart tablePart in worksheetPart.TableDefinitionParts) {
            OpenXmlSpreadsheet.Table table = tablePart.Table
                ?? throw new InvalidOperationException("A table part does not contain a table.");
            bool changed = false;

            // 表格欄的公式一致時，ClosedXML 另在表格定義記錄欄公式，存檔當下記錄到的是暫代公式
            OpenXmlSpreadsheet.CalculatedColumnFormula[] columnFormulas = [
                .. table.Descendants<OpenXmlSpreadsheet.CalculatedColumnFormula>()
                    .Where(x => originalFormulas.ContainsKey(x.Text))
            ];
            foreach (OpenXmlSpreadsheet.CalculatedColumnFormula columnFormula in columnFormulas) {
                columnFormula.Remove();
                changed = true;
            }

            // 每個被隔離的公式使用不同的暫代公式，原本一致的表格欄在存檔時可能不再一致，須補回欄公式
            foreach ((_, _, int fieldIndex, string formula) in consistentColumns
                .Where(x => x.TableRange == table.Reference?.Value)
            ) {
                OpenXmlSpreadsheet.TableColumn column = table
                    .Descendants<OpenXmlSpreadsheet.TableColumn>()
                    .ElementAt(fieldIndex);
                // 與 ClosedXML 寫出欄公式時相同，不含開頭的等號
                string text = formula.TrimStart('=');
                column.CalculatedColumnFormula = new OpenXmlSpreadsheet.CalculatedColumnFormula(text);
                changed = true;
            }

            // 總計列的自訂公式同樣取自儲存格。Excel 關閉再開啟總計列時會採用這份公式，因此須改回原公式
            foreach (OpenXmlSpreadsheet.TotalsRowFormula totalsRowFormula
                in table.Descendants<OpenXmlSpreadsheet.TotalsRowFormula>()
            ) {
                if (originalFormulas.TryGetValue(totalsRowFormula.Text, out string? original)) {
                    totalsRowFormula.Text = original;
                    changed = true;
                }
            }

            if (changed) {
                table.Save();
            }
        }
    }
}
