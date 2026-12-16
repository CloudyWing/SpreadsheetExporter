using System;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// The page settings.
/// </summary>
public class PageSettings {
    /// <summary>
    /// Gets or sets the page orientation. The default is <c>Portrait</c>.
    /// </summary>
    /// <value>
    /// The page orientation.
    /// </value>
    public PageOrientation PageOrientation { get; set; } = PageOrientation.Portrait;

    /// <summary>
    /// Gets or sets the paper size.
    /// </summary>
    /// <value>
    /// The paper size. The default is <c>A4</c>.
    /// </value>
    public PaperSize PaperSize { get; set; } = PaperSize.A4;

    /// <summary>
    /// Gets or sets the number of pages the sheet width is scaled to fit. The height is not limited.
    /// </summary>
    /// <value>
    /// The number of pages wide, or <see langword="null"/> to leave the print scale unchanged. The default is <see langword="null"/>.
    /// </value>
    /// <exception cref="ArgumentOutOfRangeException">The value is less than 1.</exception>
    public int? FitToPagesWide {
        get;
        set {
            if (value < 1) {
                throw new ArgumentOutOfRangeException(
                    nameof(value),
                    value,
                    "FitToPagesWide must be greater than or equal to 1, or null to leave the print scale unchanged."
                );
            }

            field = value;
        }
    }
}
