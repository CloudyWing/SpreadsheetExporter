using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using ClosedXML.Excel;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

/// <summary>
/// 設定 template 公式，ClosedXML 拒絕時改設暫代公式並保留原公式。
/// </summary>
internal sealed class RejectedFormulas {
    private readonly Dictionary<string, string> originals = new(StringComparer.Ordinal);
    private readonly string placeholderPrefix = FormattableString.Invariant($"unparsable-formula-{Guid.NewGuid():N}");
    private int placeholderCount;

    /// <summary>
    /// 取得被拒絕的公式數量。
    /// </summary>
    public int Count => originals.Count;

    /// <summary>
    /// 產生不重複的暫代公式。
    /// </summary>
    /// <returns>計算結果為 <c>#N/A</c> 的暫代公式。</returns>
    public string CreatePlaceholder() {
        // 每次產生不同的文字，儲存格被移動或複製後仍能以公式文字找回原公式。含隨機識別碼，不會與使用者的公式相同
        placeholderCount++;
        return FormattableString.Invariant($"NA()&\"{placeholderPrefix}-{placeholderCount}\"");
    }

    /// <summary>
    /// 取得暫代公式所代替的原公式。
    /// </summary>
    /// <param name="placeholder">儲存格目前的公式文字。</param>
    /// <param name="original">原公式。</param>
    /// <returns>若公式文字是被拒絕公式的暫代公式則為 <see langword="true"/>；否則為 <see langword="false"/>。</returns>
    public bool TryGetOriginal(string placeholder, [NotNullWhen(true)] out string? original) {
        return originals.TryGetValue(placeholder, out original);
    }

    /// <summary>
    /// 設定儲存格公式。
    /// </summary>
    /// <param name="cell">要設定公式的儲存格。</param>
    /// <param name="formula">原公式。</param>
    public void SetFormula(IXLCell cell, string formula) {
        try {
            cell.FormulaA1 = formula;
        } catch (Exception ex) when (ex is not OutOfMemoryException) {
            // 公式文字含較新函式的名稱片段而無法解析時，ClosedXML 在設定公式當下就拋出例外
            string placeholder = CreatePlaceholder();
            cell.FormulaA1 = placeholder;
            originals.Add(placeholder, Normalize(formula));
        }
    }

    private static string Normalize(string formula) {
        // 與 ClosedXML 的 FormulaA1 setter 採相同的正規化，寫回的文字才會與可解析的公式一致
        string trimmed = formula.Trim();
        return trimmed.Length > 1 && trimmed[0] == '=' ? trimmed[1..].TrimStart() : formula;
    }
}
