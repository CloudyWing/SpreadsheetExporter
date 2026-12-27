using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

/// <summary>
/// 在存檔期間隔離 ClosedXML 無法解析、無法算出正確結果或結果無法存檔的公式，讓其他公式能正常計算。
/// </summary>
/// <remarks>
/// 要隔離的公式分為三類：無法解析的公式、要計算公式時把參照傳給 <c>N</c> 的公式，
/// 以及文字結果含 XML 不允許字元的公式。有公式被隔離且要計算公式時，
/// 可能讀取相依關係以外儲存格的公式無法得知是否受影響，一併隔離。
/// 使用順序固定為 <see cref="Isolate(XLWorkbook, bool, RejectedFormulas)"/>、計算並以
/// <see cref="IsolateResults"/> 隔離無法存檔的結果、存檔、<see cref="FormulaPackageRewriter.Rewrite"/>。
/// </remarks>
internal sealed class UnparsableFormulaIsolation {
    private readonly Dictionary<CellPosition, FormulaDiagnosticStatus> statuses = [];
    private readonly List<IsolatedFormula> formulas = [];
    private readonly Dictionary<ColumnPosition, string?> columnFormulas = [];

    /// <summary>
    /// 取得被隔離的公式。
    /// </summary>
    public IReadOnlyList<IsolatedFormula> Formulas => formulas;

    /// <summary>
    /// 取得隔離前公式一致的表格欄，以及該欄第一格的原公式。表格以範圍識別，因為 ClosedXML 存檔時可能變更表格名稱。
    /// </summary>
    public IEnumerable<(string SheetName, string TableRange, int FieldIndex, string Formula)> ColumnFormulas
        => columnFormulas
            .Where(x => x.Value is not null)
            .Select(x => (x.Key.SheetName, x.Key.TableRange, x.Key.FieldIndex, x.Value!));

    /// <summary>
    /// 列舉工作表中含公式的儲存格。
    /// </summary>
    /// <param name="worksheet">要列舉的工作表。</param>
    /// <returns>含公式的儲存格。</returns>
    public static IEnumerable<IXLCell> GetFormulaCells(IXLWorksheet worksheet) {
        return worksheet.CellsUsed(XLCellsUsedOptions.Contents, x => x.HasFormula);
    }

    /// <summary>
    /// 列舉陣列公式的結果所涵蓋的儲存格，含範圍內已沒有公式的儲存格，例如被合併的儲存格。
    /// </summary>
    /// <param name="cell">陣列公式的任一儲存格。</param>
    /// <returns>陣列公式涵蓋的儲存格；第一格已改放其他內容時，檔案不含該公式，只列舉仍屬於該公式的儲存格。</returns>
    public static IEnumerable<IXLCell> GetArrayCells(IXLCell cell) {
        bool hasFirstCell = !IsFirstCellReplaced(cell);

        // 表格標題列的文字須與表格定義一致，不列入
        return cell.Worksheet.Range(cell.FormulaReference).Cells()
            .Where(x => IsInSameArray(x, cell)
                || (hasFirstCell && !x.HasFormula && !x.Worksheet.Tables.Any(y => IsOutsideTableData(y, x))));
    }

    /// <summary>
    /// 判斷陣列公式的第一格是否已改放其他內容。ClosedXML 只由第一格寫出陣列公式，並以它建立相依關係。
    /// </summary>
    /// <param name="cell">要判斷的公式儲存格。</param>
    /// <returns>若為陣列公式且第一格已不屬於該公式則為 <see langword="true"/>；否則為 <see langword="false"/>。</returns>
    public static bool IsFirstCellReplaced(IXLCell cell) {
        return cell.HasArrayFormula
            && !IsInSameArray(cell.Worksheet.Cell(cell.FormulaReference.FirstAddress), cell);
    }

    /// <summary>
    /// 找出須隔離的公式，並以暫代公式取代。
    /// </summary>
    /// <param name="workbook">即將存檔的活頁簿。</param>
    /// <param name="evaluatesFormulas">若存檔時要計算公式則為 <see langword="true"/>；否則為 <see langword="false"/>。</param>
    /// <param name="rejected">設定時就被拒絕的公式。</param>
    /// <returns>隔離結果；沒有須隔離的公式時為 <see langword="null"/>。</returns>
    public static UnparsableFormulaIsolation? Isolate(
        XLWorkbook workbook, bool evaluatesFormulas, RejectedFormulas rejected
    ) {
        if (!evaluatesFormulas && rejected.Count == 0 && !HasTables(workbook)) {
            return null;
        }

        List<IsolatedFormula> isolated = FindFormulasToIsolate(workbook, evaluatesFormulas, rejected);
        if (isolated.Count == 0) {
            return null;
        }

        if (evaluatesFormulas) {
            isolated.AddRange(FindUntrackedFormulas(workbook, isolated, rejected));
        }

        // ClosedXML 只要遇到一個無法解析的公式，整份活頁簿的公式都不會有結果，因此存檔期間改用可解析的公式暫代
        UnparsableFormulaIsolation result = new();
        result.Add(isolated);

        return result;
    }

    /// <summary>
    /// 隔離結果無法存檔的公式。
    /// </summary>
    /// <param name="workbook">即將存檔的活頁簿。</param>
    /// <param name="current">目前的隔離結果；沒有隔離時為 <see langword="null"/>。</param>
    /// <param name="cells">結果無法存檔的公式儲存格。</param>
    /// <param name="rejected">設定時就被拒絕的公式。</param>
    /// <returns>加入指定公式後的隔離結果。</returns>
    public static UnparsableFormulaIsolation IsolateResults(
        XLWorkbook workbook, UnparsableFormulaIsolation? current, IReadOnlyList<IXLCell> cells,
        RejectedFormulas rejected
    ) {
        // 陣列公式的結果會寫入整個範圍，已改放其他公式的儲存格也不例外，因此已隔離的儲存格要找出寫入結果的陣列公式
        IXLCell[] overwritten = [.. cells.Where(x => current?.Contains(x) == true)];
        IEnumerable<IXLCell> sources = cells.Except(overwritten).Concat(
            overwritten.SelectMany(
                x => GetFormulaCells(x.Worksheet)
                    .Where(y => y.HasArrayFormula && y.FormulaReference.Contains(x.Address))
            )
        );

        // 陣列公式的多個儲存格指向同一個公式，改由第一格建立
        List<IsolatedFormula> isolated = [
            .. sources
                .Select(x => x.HasArrayFormula ? GetFirstArrayCell(x) : x)
                .DistinctBy(x => ToPosition(x.Worksheet, x.Address))
                .Select(x => CreateIsolatedFormula(x, rejected, FormulaDiagnosticStatus.NotCalculated))
                .OfType<IsolatedFormula>()
        ];

        if (current is null) {
            current = new UnparsableFormulaIsolation();
            isolated.AddRange(FindUntrackedFormulas(workbook, isolated, rejected));
        }

        current.Add(isolated);
        foreach (IXLCell cell in overwritten) {
            SetFormula(cell, cell.FormulaA1);
        }

        return current;
    }

    /// <summary>
    /// 判斷儲存格是否位於被隔離的公式範圍內。
    /// </summary>
    /// <param name="cell">要判斷的儲存格。</param>
    /// <returns>若位於隔離範圍內則為 <see langword="true"/>；否則為 <see langword="false"/>。</returns>
    public bool Contains(IXLCell cell) {
        return statuses.ContainsKey(ToPosition(cell.Worksheet, cell.Address));
    }

    /// <summary>
    /// 取得隔離儲存格的診斷狀態。
    /// </summary>
    /// <param name="cell">要判斷的儲存格。</param>
    /// <returns>隔離儲存格的診斷狀態；儲存格不在隔離範圍內時為 <see langword="null"/>。</returns>
    public FormulaDiagnosticStatus? GetStatus(IXLCell cell) {
        return statuses.TryGetValue(ToPosition(cell.Worksheet, cell.Address), out FormulaDiagnosticStatus status)
            ? status
            : null;
    }

    /// <summary>
    /// 使直接與間接引用隔離儲存格的公式失效。須在存檔後呼叫。
    /// </summary>
    /// <param name="workbook">已存檔的活頁簿。</param>
    public void InvalidateDependents(XLWorkbook workbook) {
        foreach (IsolatedFormula formula in Formulas) {
            formula.SetPlaceholder();
        }

        InvalidateStructuredReferences(workbook);
    }

    private static List<IsolatedFormula> FindFormulasToIsolate(
        XLWorkbook workbook, bool evaluatesFormulas, RejectedFormulas rejected
    ) {
        List<IsolatedFormula> isolated = [];
        Dictionary<string, FormulaDiagnosticStatus?> checkedFormulas = new(StringComparer.Ordinal);
        using FormulaParser parser = new();
        UntrackedDefinedNames? referenceNames = evaluatesFormulas
            ? UntrackedDefinedNames.Find(workbook, NFunctionInspector.PassesReference)
            : null;

        foreach (IXLWorksheet worksheet in workbook.Worksheets) {
            foreach (IXLCell cell in GetFormulaCells(worksheet)) {
                string formula = cell.FormulaA1;
                if (!cell.HasArrayFormula && rejected.TryGetOriginal(formula, out string? original)) {
                    isolated.Add(new IsolatedFormula(cell, null, original, formula, [cell.Address]));
                    continue;
                }

                FormulaDiagnosticStatus? status;
                if (!evaluatesFormulas) {
                    // 不計算公式時，存檔只需要解析表格內的公式，用來判斷整欄的公式是否一致
                    status = !IsInTable(cell) || CanConvertToR1C1(cell)
                        ? null
                        : FormulaDiagnosticStatus.UnparsableFormula;
                } else if (!checkedFormulas.TryGetValue(formula, out status)) {
                    status = !parser.CanParse(formula)
                        ? FormulaDiagnosticStatus.UnparsableFormula
                        : NFunctionInspector.PassesReference(formula) || referenceNames?.IsReferencedBy(formula) == true
                            ? FormulaDiagnosticStatus.NotCalculated
                            : null;
                    checkedFormulas.Add(formula, status);
                }

                if (status is FormulaDiagnosticStatus isolatedStatus
                    && CreateIsolatedFormula(cell, rejected, isolatedStatus) is IsolatedFormula found
                ) {
                    isolated.Add(found);
                }
            }
        }

        return isolated;
    }

    private void Add(IReadOnlyList<IsolatedFormula> added) {
        // 欄公式須在任何一格換成暫代公式之前記錄；無法解析的公式不寫回欄公式
        foreach (IsolatedFormula formula in added.Where(x => x.Status == FormulaDiagnosticStatus.NotCalculated)) {
            foreach (IXLAddress address in formula.Addresses) {
                RecordColumnFormula(formula.Cell.Worksheet.Cell(address));
            }
        }

        foreach (IsolatedFormula formula in added) {
            formulas.Add(formula);
            foreach (IXLAddress address in formula.Addresses) {
                // 沒有公式的儲存格可能同時位於兩個陣列公式的範圍
                statuses[ToPosition(formula.Cell.Worksheet, address)] = formula.Status;
            }

            formula.SetPlaceholder();
        }
    }

    private void RecordColumnFormula(IXLCell cell) {
        if (!cell.HasFormula) {
            return;
        }

        IXLTable? table = cell.Worksheet.Tables.FirstOrDefault(x => x.Contains(cell));
        if (table is null) {
            return;
        }

        int fieldIndex = cell.Address.ColumnNumber - table.RangeAddress.FirstAddress.ColumnNumber;
        // 與 ClosedXML 寫出表格範圍的方式相同，以絕對位址建立的表格也能比對
        string tableRange = $"{table.RangeAddress.FirstAddress}:{table.RangeAddress.LastAddress}";
        ColumnPosition position = new(cell.Worksheet.Name, tableRange, fieldIndex);
        if (columnFormulas.ContainsKey(position)) {
            return;
        }

        IXLCell[] dataCells = [.. table.Field(fieldIndex).DataCells];
        // 只有總計列被隔離時，欄公式由 ClosedXML 依資料列寫出，不需另外記錄
        if (!dataCells.Any(x => x.Address.RowNumber == cell.Address.RowNumber)) {
            return;
        }

        bool isConsistent = dataCells.All(CanConvertToR1C1)
            && dataCells.Select(x => x.FormulaR1C1).Distinct(StringComparer.Ordinal).Count() == 1;
        columnFormulas.Add(position, isConsistent ? dataCells[0].FormulaA1 : null);
    }

    private static bool HasTables(XLWorkbook workbook) {
        return workbook.Worksheets.Any(x => x.Tables.Any());
    }

    private static bool IsInTable(IXLCell cell) {
        // 陣列公式以整個範圍隔離，因此第一格在表格外時，仍須檢查範圍內的其他儲存格
        return cell.Worksheet.Tables.Any(x => cell.HasArrayFormula
            ? x.RangeAddress.Intersects(cell.FormulaReference)
            : x.Contains(cell));
    }

    private static bool CanConvertToR1C1(IXLCell cell) {
        try {
            _ = cell.FormulaR1C1;
            return true;
        } catch (Exception ex) when (ex is not OutOfMemoryException) {
            return false;
        }
    }

    private static List<IsolatedFormula> FindUntrackedFormulas(
        XLWorkbook workbook, IReadOnlyList<IsolatedFormula> unparsable, RejectedFormulas rejected
    ) {
        HashSet<CellPosition> known = [
            .. unparsable.SelectMany(x => x.Addresses, (x, address) => ToPosition(x.Cell.Worksheet, address))
        ];
        List<IsolatedFormula> isolated = [];
        bool hasTables = HasTables(workbook);
        UntrackedDefinedNames names = UntrackedDefinedNames.Find(workbook, hasTables);

        // 公式讀取的儲存格不在相依關係內時，設定暫代公式無法讓它失效，因此一併隔離
        foreach (IXLWorksheet worksheet in workbook.Worksheets) {
            foreach (IXLCell cell in GetFormulaCells(worksheet)) {
                if (!known.Contains(ToPosition(worksheet, cell.Address))
                    && MayReadUntrackedCells(cell, names, hasTables)
                    && CreateIsolatedFormula(cell, rejected, FormulaDiagnosticStatus.NotCalculated)
                        is IsolatedFormula found
                ) {
                    isolated.Add(found);
                }
            }
        }

        return isolated;
    }

    private static bool MayReadUntrackedCells(IXLCell cell, UntrackedDefinedNames names, bool hasTables) {
        string formula = cell.FormulaA1;
        if (IsFirstCellReplaced(cell) || SumIfRangeInspector.MayReadOutside(formula)) {
            return true;
        }

        if (hasTables && formula.Contains('[')) {
            // 含結構化參照的一般公式在存檔後才移除結果，不需要隔離
            return cell.HasArrayFormula;
        }

        return names.IsReferencedBy(formula);
    }

    private static IsolatedFormula? CreateIsolatedFormula(
        IXLCell cell, RejectedFormulas rejected, FormulaDiagnosticStatus status
    ) {
        if (!cell.HasArrayFormula) {
            return new IsolatedFormula(
                cell, null, cell.FormulaA1, rejected.CreatePlaceholder(), [cell.Address], status
            );
        }

        // 陣列公式以整個範圍隔離，只在第一格建立一次
        return GetFirstArrayCell(cell).Address.Equals(cell.Address)
            ? new IsolatedFormula(
                cell, cell.FormulaReference, cell.FormulaA1, rejected.CreatePlaceholder(),
                [.. GetArrayCells(cell).Select(x => x.Address)], status
            )
            : null;
    }

    private static IXLCell GetFirstArrayCell(IXLCell cell) {
        return cell.Worksheet.Range(cell.FormulaReference).Cells().First(x => IsInSameArray(x, cell));
    }

    private static bool IsInSameArray(IXLCell cell, IXLCell arrayCell) {
        return cell.HasArrayFormula && cell.FormulaReference.Equals(arrayCell.FormulaReference);
    }

    private static bool IsOutsideTableData(IXLTable table, IXLCell cell) {
        return table.Contains(cell) && !table.DataRange.Contains(cell);
    }

    private static CellPosition ToPosition(IXLWorksheet worksheet, IXLAddress address) {
        return new CellPosition(worksheet.Name, address.RowNumber, address.ColumnNumber);
    }

    private static void InvalidateStructuredReferences(XLWorkbook workbook) {
        if (!HasTables(workbook)) {
            return;
        }

        // ClosedXML 的相依關係不含結構化參照，無法判斷是否引用到隔離的儲存格，一律視為沒有結果
        foreach (IXLWorksheet worksheet in workbook.Worksheets) {
            IXLCell[] candidates = [
                .. GetFormulaCells(worksheet).Where(x => !x.HasArrayFormula
                    && !x.NeedsRecalculation
                    && x.FormulaA1.Contains('['))
            ];
            foreach (IXLCell cell in candidates) {
                SetFormula(cell, cell.FormulaA1);
            }
        }
    }

    private static void SetFormula(IXLCell cell, string formula) {
        if (cell.IsMerged() && cell.MergedRange() is IXLRange merged && !merged.FirstCell().Equals(cell)) {
            // ClosedXML 不接受設定合併範圍內其他儲存格的公式，因此先解除合併，設定後再復原
            merged.Unmerge();
            SetFormula(cell, formula);
            merged.Merge(false);
            return;
        }

        try {
            cell.FormulaA1 = formula;
        } catch (InvalidOperationException) {
            // 先前的公式引用不存在的工作表時，ClosedXML 換上新公式後才在移除相依關係時拋出例外，
            // 此時該公式已不在相依關係內，再設定一次即可完成
            cell.FormulaA1 = formula;
        }
    }

    private readonly record struct CellPosition(string SheetName, int Row, int Column);

    private readonly record struct ColumnPosition(string SheetName, string TableRange, int FieldIndex);

    /// <summary>
    /// 一個被隔離的公式。
    /// </summary>
    /// <param name="Cell">公式所在的儲存格，陣列公式為範圍內仍屬於該公式的第一格。</param>
    /// <param name="ArrayRange">陣列公式的範圍；一般公式為 <see langword="null"/>。</param>
    /// <param name="Formula">寫回檔案的原公式。</param>
    /// <param name="Placeholder">存檔期間使用的暫代公式。</param>
    /// <param name="Addresses">以暫代公式取代的儲存格位址，陣列公式含範圍內沒有公式的儲存格。</param>
    /// <param name="Status">診斷狀態。</param>
    internal sealed record IsolatedFormula(
        IXLCell Cell, IXLRangeAddress? ArrayRange, string Formula, string Placeholder,
        IReadOnlyList<IXLAddress> Addresses,
        FormulaDiagnosticStatus Status = FormulaDiagnosticStatus.UnparsableFormula
    ) {
        /// <summary>
        /// 以暫代公式取代目前的公式。
        /// </summary>
        public void SetPlaceholder() {
            // 範圍含合併儲存格或位於表格內時，ClosedXML 不接受陣列公式，因此逐格設定
            foreach (IXLAddress address in Addresses) {
                SetFormula(Cell.Worksheet.Cell(address), Placeholder);
            }
        }
    }

    private sealed class FormulaParser : IDisposable {
        // ClosedXML 建立相依關係的成本隨公式數量呈二次成長，因此固定數量後改用新的活頁簿
        private const int FormulasPerWorkbook = 250;
        private XLWorkbook? workbook;
        private IXLWorksheet? worksheet;
        private int count;

        public bool CanParse(string formula) {
            if (worksheet is null || count == FormulasPerWorkbook) {
                CreateWorksheet();
            }

            // 第 1 列保留給建立相依關係用的公式；不重用儲存格，因為移除先前的公式也可能拋出例外
            count++;
            try {
                worksheet.Cell(count + 1, 1).FormulaA1 = formula;
                return true;
            } catch (Exception ex) when (ex is not OutOfMemoryException) {
                return false;
            }
        }

        public void Dispose() {
            workbook?.Dispose();
        }

        [MemberNotNull(nameof(worksheet))]
        private void CreateWorksheet() {
            workbook?.Dispose();
            workbook = new XLWorkbook();
            worksheet = workbook.AddWorksheet("Formulas");
            count = 0;

            IXLCell first = worksheet.Cell(1, 1);
            first.FormulaA1 = "0";
            // 讀取一次結果讓 ClosedXML 建立相依關係，之後設定公式時才會立即解析
            _ = first.Value;
        }
    }
}
