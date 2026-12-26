using System.Text;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents the page header or footer of a sheet.
/// </summary>
public sealed class PageHeaderFooter {
    internal PageHeaderFooter() {
    }

    /// <summary>
    /// Gets the left section.
    /// </summary>
    public HeaderFooterSection Left { get; } = new();

    /// <summary>
    /// Gets the center section.
    /// </summary>
    public HeaderFooterSection Center { get; } = new();

    /// <summary>
    /// Gets the right section.
    /// </summary>
    public HeaderFooterSection Right { get; } = new();

    /// <summary>
    /// Gets the Excel format code of all sections.
    /// </summary>
    /// <value>
    /// The non-empty sections prefixed with <c>&amp;L</c>, <c>&amp;C</c>, or <c>&amp;R</c>, or an empty string when all
    /// sections are empty. Excel limits this code to 255 characters.
    /// </value>
    public string FormatCode {
        get {
            StringBuilder builder = new();
            Append(builder, "&L", Left);
            Append(builder, "&C", Center);
            Append(builder, "&R", Right);
            return builder.ToString();
        }
    }

    private static void Append(StringBuilder builder, string prefix, HeaderFooterSection section) {
        string code = section.FormatCode;
        if (code.Length > 0) {
            builder.Append(prefix).Append(code);
        }
    }
}
