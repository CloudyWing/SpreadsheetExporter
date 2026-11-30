using System.Drawing;

namespace CloudyWing.SpreadsheetExporter.Config;

/// <summary>
/// Represents the default cell style configuration used across the spreadsheet.
/// </summary>
public sealed class CellStyleConfiguration {
    private const string DefaultFontName = "新細明體";
    private const short DefaultFontSize = 10;

    /// <summary>
    /// Initializes a new instance of the <see cref="CellStyleConfiguration"/> class with default styles.
    /// </summary>
    public CellStyleConfiguration() {
        CellStyle cellStyle = new(
            HorizontalAlignment.Center,
            VerticalAlignment.Middle,
            false, false,
            default,
            new CellFont(DefaultFontName, DefaultFontSize, default, FontStyles.None),
            null,
            false
        );

        CellFont headerFont = cellStyle.Font with {
            Style = cellStyle.Font.Style | FontStyles.Bold
        };

        CellStyle = cellStyle;
        GridCellStyle = cellStyle;
        HeaderStyle = cellStyle with {
            HorizontalAlignment = HorizontalAlignment.Center,
            HasBorder = true,
            Font = headerFont
        };
        FieldStyle = cellStyle with {
            HorizontalAlignment = HorizontalAlignment.Center,
            HasBorder = true
        };
        HyperlinkStyle = cellStyle with {
            Font = cellStyle.Font with {
                Color = Color.FromArgb(0x05, 0x63, 0xC1),
                Style = cellStyle.Font.Style | FontStyles.Underline
            }
        };
    }

    /// <summary>
    /// Gets the base cell style applied to general cells.
    /// </summary>
    public CellStyle CellStyle { get; init; }

    /// <summary>
    /// Gets the cell style applied to grid template cells.
    /// </summary>
    public CellStyle GridCellStyle { get; init; }

    /// <summary>
    /// Gets the cell style applied to column headers.
    /// </summary>
    public CellStyle HeaderStyle { get; init; }

    /// <summary>
    /// Gets the cell style applied to data fields.
    /// </summary>
    public CellStyle FieldStyle { get; init; }

    /// <summary>
    /// Gets the cell style intended for cells that carry a hyperlink: blue text with an underline and no border.
    /// </summary>
    /// <remarks>
    /// This style is not applied automatically. Assign it to the cells that carry a hyperlink, or combine it with
    /// another style, for example <c>FieldStyle with { Font = HyperlinkStyle.Font }</c> to keep the border.
    /// </remarks>
    public CellStyle HyperlinkStyle { get; init; }
}
