using System;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

/// <summary>
/// 判斷 <c>SUMIF</c> 是否可能讀取公式文字範圍以外的儲存格。
/// </summary>
/// <remarks>
/// 加總範圍小於條件範圍時，<c>SUMIF</c> 依條件範圍的大小讀取儲存格，ClosedXML 的相依關係不含超出公式文字的部分。
/// </remarks>
internal static partial class SumIfRangeInspector {
    private const string Reference = @"(?:(?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?"
        + @"(?<range>\$?[A-Z]{1,3}\$?[0-9]{1,7}(?::\$?[A-Z]{1,3}\$?[0-9]{1,7})?"
        + @"|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?[0-9]{1,7}:\$?[0-9]{1,7})";
    // 字串與工作表名稱須整段比對，其中的括號與逗號才不會被當成引數的結尾。
    // 結尾的引號之後不得再有引號，否則連續的引號有多種拆法，比對時間會隨引號數量倍增
    private const string Criteria =
        @"(?:[^,()""'{}\[\]]|""(?:[^""]|"""")*""(?!"")|'(?:[^']|'')*'(?!'))*";

    /// <summary>
    /// 判斷公式中的 <c>SUMIF</c> 是否可能讀取公式文字範圍以外的儲存格。
    /// </summary>
    /// <param name="formula">公式文字。</param>
    /// <returns>
    /// 若任一個 <c>SUMIF</c> 的兩個範圍大小不同或寫法無法判斷則為 <see langword="true"/>；否則為 <see langword="false"/>。
    /// </returns>
    public static bool MayReadOutside(string formula) {
        // 字串、中括號與工作表名稱先整段比對，其中的 SUMIF 才不會被當成函式呼叫。中括號內的單引號是跳脫字元，不是工作表名稱的開頭。
        // ClosedXML 計算時會忽略 _xlfn. 前綴，因此加上前綴的 SUMIF 也要檢查
        foreach (Match call in SumIfCall().Matches(formula).Where(x => x.Groups["call"].Success)) {
            Match arguments = SimpleArguments().Match(formula, call.Index + call.Length);
            if (!arguments.Success) {
                return true;
            }

            // 超出工作表上限的位址是定義名稱，無法得知範圍大小
            (int Rows, int Columns)?[] sizes = [.. arguments.Groups["range"].Captures.Select(x => GetSize(x.Value))];
            if (sizes.Any(x => x is null || x != sizes[0])) {
                return true;
            }
        }

        return false;
    }

    [GeneratedRegex(
        @"""(?:[^""]|"""")*""|\[(?:'.|[^'\]])*\]|'(?:[^']|'')*'"
            + @"|(?<call>(?<![\p{L}\p{N}_.])(?:_xlfn\.)?SUMIF\s*\()",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex SumIfCall();

    [GeneratedRegex(
        @"\G\s*" + Reference + @"\s*," + Criteria + @"(?:,\s*" + Reference + @"\s*)?\)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex SimpleArguments();

    private static (int Rows, int Columns)? GetSize(string range) {
        string[] ends = range.Replace("$", "", StringComparison.Ordinal).Split(':');
        if (!ends.All(IsWithinWorksheet)) {
            return null;
        }

        (int? Row, int? Column) first = ParseEnd(ends[0]);
        (int? Row, int? Column) last = ParseEnd(ends[^1]);

        // 整欄的列數與整列的欄數以工作表的上限計算
        return (
            first.Row is int firstRow && last.Row is int lastRow
                ? Math.Abs(firstRow - lastRow) + 1
                : XLHelper.MaxRowNumber,
            first.Column is int firstColumn && last.Column is int lastColumn
                ? Math.Abs(firstColumn - lastColumn) + 1
                : XLHelper.MaxColumnNumber
        );
    }

    private static bool IsWithinWorksheet(string end) {
        int letterCount = end.TakeWhile(char.IsAsciiLetter).Count();

        return (letterCount == 0 || XLHelper.IsValidColumn(end[..letterCount].ToUpperInvariant()))
            && (letterCount == end.Length
                || (int.TryParse(end.AsSpan(letterCount), CultureInfo.InvariantCulture, out int row)
                    && row is >= 1 and <= XLHelper.MaxRowNumber));
    }

    private static (int? Row, int? Column) ParseEnd(string end) {
        int letterCount = end.TakeWhile(char.IsAsciiLetter).Count();

        return (
            letterCount == end.Length ? null : int.Parse(end.AsSpan(letterCount), CultureInfo.InvariantCulture),
            letterCount == 0 ? null : XLHelper.GetColumnNumberFromLetter(end[..letterCount].ToUpperInvariant())
        );
    }
}
