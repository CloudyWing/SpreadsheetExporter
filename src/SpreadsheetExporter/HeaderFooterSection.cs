using System;
using System.Text;
using CloudyWing.SpreadsheetExporter.Util;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents one section (left, center, or right) of a page header or footer.
/// </summary>
public sealed class HeaderFooterSection {
    private readonly StringBuilder formatCode = new();
    private bool isEndingWithField;

    internal HeaderFooterSection() {
    }

    /// <summary>
    /// Gets the Excel format code of this section, without the section prefix.
    /// </summary>
    /// <value>
    /// The format code, or an empty string when the section is empty.
    /// </value>
    public string FormatCode => formatCode.ToString();

    /// <summary>
    /// Appends text. The text is printed as is, and line breaks start a new line.
    /// </summary>
    /// <param name="text">The text to append. An empty string appends nothing.</param>
    /// <returns>The current <see cref="HeaderFooterSection"/> instance.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="text"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">
    /// <paramref name="text"/> contains characters that XML 1.0 does not allow.
    /// </exception>
    public HeaderFooterSection AddText(string text) {
        ArgumentNullException.ThrowIfNull(text);
        if (!XmlTextUtils.IsValid(text)) {
            throw new ArgumentException("The text contains characters that XML does not allow.", nameof(text));
        }

        if (text.Length == 0) {
            return this;
        }

        string encoded = text
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace('\r', '\n')
            .Replace("&", "&&", StringComparison.Ordinal);

        // Excel 把緊接在頁碼控制碼後的 - 與 + 當成運算子，以開啟後立即關閉粗體的 &B&B 隔開
        if (isEndingWithField && encoded[0] is '-' or '+') {
            formatCode.Append("&B&B");
        }

        formatCode.Append(encoded);
        isEndingWithField = false;
        return this;
    }

    /// <summary>
    /// Appends the page number.
    /// </summary>
    /// <returns>The current <see cref="HeaderFooterSection"/> instance.</returns>
    public HeaderFooterSection AddPageNumber() {
        return AddField("&P");
    }

    /// <summary>
    /// Appends the total number of pages.
    /// </summary>
    /// <returns>The current <see cref="HeaderFooterSection"/> instance.</returns>
    public HeaderFooterSection AddTotalPages() {
        return AddField("&N");
    }

    /// <summary>
    /// Removes the content of this section.
    /// </summary>
    /// <returns>The current <see cref="HeaderFooterSection"/> instance.</returns>
    public HeaderFooterSection Clear() {
        formatCode.Clear();
        isEndingWithField = false;
        return this;
    }

    private HeaderFooterSection AddField(string code) {
        formatCode.Append(code);
        isEndingWithField = true;
        return this;
    }
}
