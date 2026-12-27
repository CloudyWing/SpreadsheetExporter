using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

/// <summary>
/// 內容符合指定條件的定義名稱，以及直接或間接引用它們的定義名稱。
/// </summary>
/// <remarks>
/// ClosedXML 會計算定義名稱的內容，但相依關係不含 <c>SUMIF</c> 超出公式文字的部分，也不含結構化參照。
/// </remarks>
internal sealed partial class UntrackedDefinedNames {
    private readonly HashSet<string> identifiers = new(StringComparer.OrdinalIgnoreCase);
    private readonly List<string> irregularNames = [];

    private UntrackedDefinedNames() { }

    /// <summary>
    /// 找出活頁簿中內容可能讀取相依關係以外儲存格的定義名稱。
    /// </summary>
    /// <param name="workbook">要檢查的活頁簿。</param>
    /// <param name="hasTables">
    /// 若活頁簿有 Excel 表格則為 <see langword="true"/>；否則為 <see langword="false"/>。
    /// </param>
    /// <returns>符合條件的定義名稱，含間接引用這類名稱的名稱。</returns>
    public static UntrackedDefinedNames Find(XLWorkbook workbook, bool hasTables) {
        return Find(workbook, x => SumIfRangeInspector.MayReadOutside(x) || (hasTables && x.Contains('[')));
    }

    /// <summary>
    /// 找出活頁簿中內容符合條件的定義名稱。
    /// </summary>
    /// <param name="workbook">要檢查的活頁簿。</param>
    /// <param name="matches">判斷名稱內容是否符合的條件。</param>
    /// <returns>符合條件的定義名稱，含間接引用這類名稱的名稱。</returns>
    public static UntrackedDefinedNames Find(XLWorkbook workbook, Func<string, bool> matches) {
        UntrackedDefinedNames result = new();
        // 活頁簿與各工作表可以有同名的名稱，不分辨公式引用的是哪一個，一律視為同名
        List<IXLDefinedName> remaining = [
            .. workbook.DefinedNames, .. workbook.Worksheets.SelectMany(x => x.DefinedNames)
        ];
        List<IXLDefinedName> found = remaining.FindAll(x => matches(x.RefersTo));

        // 每一輪都會移除找到的名稱，名稱互相引用時仍會結束
        while (found.Count > 0) {
            found.ForEach(x => result.Add(x.Name));
            remaining.RemoveAll(found.Contains);
            found = remaining.FindAll(x => result.IsReferencedBy(x.RefersTo));
        }

        return result;
    }

    /// <summary>
    /// 判斷公式是否引用任一個名稱。
    /// </summary>
    /// <param name="formula">公式文字。</param>
    /// <returns>若公式可能引用任一個名稱則為 <see langword="true"/>；否則為 <see langword="false"/>。</returns>
    public bool IsReferencedBy(string formula) {
        return irregularNames.Exists(x => formula.Contains(x, StringComparison.OrdinalIgnoreCase))
            || (identifiers.Count > 0 && GetIdentifiers(formula).Any(identifiers.Contains));
    }

    private void Add(string name) {
        if (GetIdentifiers(name).Contains(name)) {
            identifiers.Add(name);
        } else {
            // ClosedXML 只限制名稱的第一個字元，名稱含其他符號時無法整個取出，改以公式文字是否含有該名稱判斷
            irregularNames.Add(name);
        }
    }

    private static IEnumerable<string> GetIdentifiers(string formula) {
        // 字串、中括號、單引號內的工作表名稱，以及後面緊接 ( 或 ! 的函式與工作表名稱先整段比對，其餘才是識別字
        return Tokens().Matches(formula)
            .Select(x => x.Groups["identifier"])
            .Where(x => x.Success)
            .Select(x => x.Value);
    }

    [GeneratedRegex(
        @"""(?:[^""]|"""")*""|\[(?:'.|[^'\]])*\]|'(?:[^']|'')*'"
            + @"|[\p{L}\p{M}\p{N}_.\\$]+[(!]|(?<identifier>[\p{L}\p{M}\p{N}_.\\$]+)",
        RegexOptions.CultureInvariant
    )]
    private static partial Regex Tokens();
}
