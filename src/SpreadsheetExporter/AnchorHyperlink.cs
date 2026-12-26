using System;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents a hyperlink to a cell that declares an anchor name anywhere in the same document.
/// </summary>
/// <remarks>
/// <para>
/// Anchor names are declared by <see cref="Cell.AnchorName"/> and compared case-sensitively.
/// </para>
/// <para>
/// <see cref="SpreadsheetDocument"/> replaces this link with a <see cref="WorkbookHyperlink"/> that points to the
/// declaring cell before rendering, so a renderer does not receive it when the document is exported.
/// </para>
/// </remarks>
public sealed class AnchorHyperlink : CellHyperlink {
    /// <summary>
    /// Initializes a new instance of the <see cref="AnchorHyperlink"/> class.
    /// </summary>
    /// <param name="anchorName">The name of the target anchor.</param>
    /// <param name="tooltip">The tooltip text, or <see langword="null"/> for no tooltip.</param>
    /// <exception cref="ArgumentNullException"><paramref name="anchorName"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException"><paramref name="anchorName"/> is blank.</exception>
    public AnchorHyperlink(string anchorName, string? tooltip = null)
        : base(tooltip) {
        ArgumentNullException.ThrowIfNull(anchorName);

        if (string.IsNullOrWhiteSpace(anchorName)) {
            throw new ArgumentException("The anchor name cannot be empty or whitespace.", nameof(anchorName));
        }

        AnchorName = anchorName;
    }

    /// <summary>
    /// Gets the name of the target anchor.
    /// </summary>
    /// <value>
    /// The anchor name.
    /// </value>
    public string AnchorName { get; }
}
