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

    /// <summary>
    /// Gets the page header. The default is empty.
    /// </summary>
    public PageHeaderFooter Header { get; } = new();

    /// <summary>
    /// Gets the page footer. The default is empty.
    /// </summary>
    public PageHeaderFooter Footer { get; } = new();

    /// <summary>
    /// Gets or sets the top page margin in inches.
    /// </summary>
    /// <value>
    /// The margin, or <see langword="null"/> to use the renderer default. The default is <see langword="null"/>.
    /// </value>
    /// <exception cref="ArgumentOutOfRangeException">The value is negative, not a number, or infinite.</exception>
    public double? TopMargin {
        get;
        set => field = ValidateMargin(value, nameof(TopMargin));
    }

    /// <summary>
    /// Gets or sets the bottom page margin in inches.
    /// </summary>
    /// <value>
    /// The margin, or <see langword="null"/> to use the renderer default. The default is <see langword="null"/>.
    /// </value>
    /// <exception cref="ArgumentOutOfRangeException">The value is negative, not a number, or infinite.</exception>
    public double? BottomMargin {
        get;
        set => field = ValidateMargin(value, nameof(BottomMargin));
    }

    /// <summary>
    /// Gets or sets the left page margin in inches.
    /// </summary>
    /// <value>
    /// The margin, or <see langword="null"/> to use the renderer default. The default is <see langword="null"/>.
    /// </value>
    /// <exception cref="ArgumentOutOfRangeException">The value is negative, not a number, or infinite.</exception>
    public double? LeftMargin {
        get;
        set => field = ValidateMargin(value, nameof(LeftMargin));
    }

    /// <summary>
    /// Gets or sets the right page margin in inches.
    /// </summary>
    /// <value>
    /// The margin, or <see langword="null"/> to use the renderer default. The default is <see langword="null"/>.
    /// </value>
    /// <exception cref="ArgumentOutOfRangeException">The value is negative, not a number, or infinite.</exception>
    public double? RightMargin {
        get;
        set => field = ValidateMargin(value, nameof(RightMargin));
    }

    /// <summary>
    /// Gets or sets a value indicating whether the sheet is centered horizontally on the printed page.
    /// </summary>
    /// <value>
    /// <see langword="true"/> to center the sheet horizontally; otherwise, <see langword="false"/>.
    /// The default is <see langword="false"/>.
    /// </value>
    public bool IsHorizontallyCentered { get; set; }

    private static double? ValidateMargin(double? value, string propertyName) {
        return value is double margin && (!double.IsFinite(margin) || margin < 0)
            ? throw new ArgumentOutOfRangeException(
                propertyName, margin, $"{propertyName} must be a finite number greater than or equal to 0."
            )
            : value;
    }
}
