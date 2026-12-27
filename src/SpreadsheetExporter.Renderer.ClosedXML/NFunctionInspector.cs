using System;
using System.Collections.Generic;
using System.Globalization;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML;

/// <summary>
/// 判斷公式是否把參照傳給 <c>N</c>。
/// </summary>
/// <remarks>
/// ClosedXML 的 <c>N</c> 收到參照時，以引數的列號當欄號讀取儲存格，結果可能是其他儲存格的值。
/// </remarks>
internal static class NFunctionInspector {
    private static readonly string[] ErrorLiterals = [
        "#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"
    ];

    /// <summary>
    /// 判斷公式中是否有任一個 <c>N</c> 的引數可能是參照。
    /// </summary>
    /// <param name="formula">公式文字。</param>
    /// <returns>若任一個 <c>N</c> 的引數可能是參照則為 <see langword="true"/>；否則為 <see langword="false"/>。</returns>
    public static bool PassesReference(string formula) {
        if (!formula.Contains('(') || !formula.Contains('N', StringComparison.OrdinalIgnoreCase)) {
            return false;
        }

        // 以堆疊記錄巢狀的括號，整段文字只走訪一次，處理時間不因引號或括號數量倍增
        Stack<Frame> frames = new();
        Frame current = new("");
        int index = 0;
        while (index < formula.Length) {
            char character = formula[index];
            switch (character) {
                case '"':
                    index = SkipQuoted(formula, index);
                    current.AddOperand(false);
                    break;
                case '\'':
                    // 單引號工作表名稱之後接著位址，由位址判定為參照
                    index = SkipQuoted(formula, index);
                    break;
                case '[':
                    index = SkipBrackets(formula, index);
                    current.AddOperand(true);
                    break;
                case '{':
                    index = SkipArrayConstant(formula, index);
                    current.AddOperand(false);
                    break;
                case '#':
                    int length = GetErrorLiteralLength(formula, index);
                    if (length > 0) {
                        current.AddOperand(false);
                    }

                    index += Math.Max(length, 1);
                    break;
                case '(':
                    frames.Push(current);
                    current = new Frame("");
                    index++;
                    break;
                case ',':
                    current.EndArgument();
                    index++;
                    break;
                case ')':
                    index++;
                    if (frames.Count == 0) {
                        break;
                    }

                    current.EndArgument();
                    if (current.PassesReferenceToN) {
                        return true;
                    }

                    bool isReference = current.IsReference;
                    current = frames.Pop();
                    current.AddOperand(isReference);
                    break;
                case '+':
                    // 開頭的 + 不改變引數是否為參照
                    current.HasValueOperator |= current.HasOperand;
                    index++;
                    break;
                case '-' or '*' or '/' or '^' or '&' or '=' or '<' or '>' or '%':
                    current.HasValueOperator = true;
                    index++;
                    break;
                default:
                    if (!IsWordCharacter(character)) {
                        index++;
                        break;
                    }

                    int start = index;
                    while (index < formula.Length && IsWordCharacter(formula[index])) {
                        index++;
                    }

                    ReadOnlySpan<char> word = formula.AsSpan(start, index - start);
                    int next = index;
                    while (next < formula.Length && char.IsWhiteSpace(formula[next])) {
                        next++;
                    }

                    if (next < formula.Length && formula[next] == '(') {
                        // 範圍運算子可以直接接函式呼叫，例如 A1:INDEX(…)
                        int colon = word.LastIndexOf(':');
                        if (colon >= 0) {
                            current.AddOperand(true);
                        }

                        frames.Push(current);
                        current = new Frame(word[(colon + 1)..].ToString());
                        index = next + 1;
                    } else {
                        current.AddOperand(!IsValue(word));
                    }

                    break;
            }
        }

        return false;
    }

    private static bool IsWordCharacter(char character) {
        return char.IsLetterOrDigit(character) || character is '_' or '.' or '$' or '\\' or '!' or '?' or ':'
            || char.GetUnicodeCategory(character) is UnicodeCategory.NonSpacingMark
                or UnicodeCategory.SpacingCombiningMark;
    }

    private static bool IsValue(ReadOnlySpan<char> word) {
        // 名稱可以是 NaN 或 Infinity，因此數字須以數字或小數點開頭
        return word.Equals("TRUE", StringComparison.OrdinalIgnoreCase)
            || word.Equals("FALSE", StringComparison.OrdinalIgnoreCase)
            || ((char.IsAsciiDigit(word[0]) || word[0] == '.')
                && double.TryParse(word, NumberStyles.Float, CultureInfo.InvariantCulture, out _));
    }

    private static int SkipQuoted(string formula, int start) {
        char quote = formula[start];
        int index = start + 1;
        while (index < formula.Length) {
            if (formula[index++] != quote) {
                continue;
            }

            if (index >= formula.Length || formula[index] != quote) {
                break;
            }

            // 連續兩個引號代表一個引號字元
            index++;
        }

        return index;
    }

    private static int SkipBrackets(string formula, int start) {
        int depth = 0;
        int index = start;
        while (index < formula.Length) {
            char character = formula[index++];
            if (character == '\'') {
                // 結構化參照的欄名以單引號跳脫特殊字元
                index++;
            } else if (character == '[') {
                depth++;
            } else if (character == ']' && --depth == 0) {
                break;
            }
        }

        return Math.Min(index, formula.Length);
    }

    private static int SkipArrayConstant(string formula, int start) {
        int index = start + 1;
        while (index < formula.Length && formula[index] != '}') {
            index = formula[index] == '"' ? SkipQuoted(formula, index) : index + 1;
        }

        return Math.Min(index + 1, formula.Length);
    }

    private static int GetErrorLiteralLength(string formula, int start) {
        foreach (string literal in ErrorLiterals) {
            if (formula.AsSpan(start).StartsWith(literal, StringComparison.OrdinalIgnoreCase)) {
                return literal.Length;
            }
        }

        return 0;
    }

    private sealed class Frame {
        private const string ExtensionPrefix = "_xlfn.";
        private readonly string function;
        private bool hasReferenceOperand;
        private int argumentIndex;
        private int referenceArgumentCount;

        public Frame(string name) {
            function = name.StartsWith(ExtensionPrefix, StringComparison.OrdinalIgnoreCase)
                ? name[ExtensionPrefix.Length..]
                : name;
        }

        public bool HasOperand { get; private set; }

        public bool HasValueOperator { get; set; }

        public bool PassesReferenceToN => Is("N") && referenceArgumentCount > 0;

        // 括號本身與聯集保留參照；函式中只有 IF 與 INDEX 會把引數的參照當成結果傳回
        public bool IsReference => (function.Length == 0 || Is("IF") || Is("INDEX")) && referenceArgumentCount > 0;

        public void AddOperand(bool isReference) {
            HasOperand = true;
            hasReferenceOperand |= isReference;
        }

        public void EndArgument() {
            // IF 的條件與 INDEX 的列號、欄號不會成為結果
            bool canBeResult = (!Is("IF") || argumentIndex > 0) && (!Is("INDEX") || argumentIndex == 0);
            if (canBeResult && hasReferenceOperand && !HasValueOperator) {
                referenceArgumentCount++;
            }

            argumentIndex++;
            hasReferenceOperand = false;
            HasValueOperator = false;
            HasOperand = false;
        }

        private bool Is(string name) {
            return function.Equals(name, StringComparison.OrdinalIgnoreCase);
        }
    }
}
