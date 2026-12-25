using System;

namespace CloudyWing.SpreadsheetExporter;

/// <summary>
/// Represents a PNG or JPEG image anchored to a cell. Sizes and offsets are in pixels at 96 DPI.
/// </summary>
/// <remarks>
/// <para>
/// Instances are immutable and can be shared by multiple cells and sheets.
/// </para>
/// <para>
/// The original size is the pixel count stored in the file header, and one image pixel is drawn as one screen pixel.
/// The DPI of the file and the EXIF orientation of a JPEG are ignored.
/// </para>
/// <para>
/// Only the file structure is checked and the pixel data is not decoded, so a file with a valid header and damaged
/// pixel data is accepted.
/// </para>
/// <para>
/// Excel limits the offsets to the width of the first column and the height of the first row of the anchor cell,
/// also for a merged cell. An image with a larger offset stops at the right edge of that column or the bottom edge
/// of that row.
/// </para>
/// </remarks>
public sealed class CellImage {
    private readonly byte[] content;

    /// <summary>
    /// Initializes a new instance of the <see cref="CellImage"/> class.
    /// </summary>
    /// <param name="content">The bytes of a PNG or JPEG file. The array is copied.</param>
    /// <exception cref="ArgumentNullException"><paramref name="content"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">
    /// <paramref name="content"/> is not a PNG or JPEG image, or contains no image data.
    /// </exception>
    public CellImage(byte[] content) {
        ArgumentNullException.ThrowIfNull(content);

        this.content = (byte[])content.Clone();
        if (!ImageHeaderReader.TryRead(this.content, out CellImageFormat format, out int width, out int height)) {
            throw new ArgumentException(
                "The content is not a PNG or JPEG image, or contains no image data.", nameof(content)
            );
        }

        Format = format;
        OriginalWidth = width;
        OriginalHeight = height;
    }

    /// <summary>
    /// Gets the width in pixels.
    /// </summary>
    /// <value>
    /// The width, or <see langword="null"/> to derive it from <see cref="Height"/> with the original aspect ratio,
    /// or to use the original width when <see cref="Height"/> is also <see langword="null"/>.
    /// </value>
    /// <exception cref="ArgumentOutOfRangeException">The value is less than 1.</exception>
    public int? Width {
        get;
        init {
            if (value < 1) {
                throw new ArgumentOutOfRangeException(nameof(Width), value, "Width must be at least 1.");
            }

            field = value;
        }
    }

    /// <summary>
    /// Gets the height in pixels.
    /// </summary>
    /// <value>
    /// The height, or <see langword="null"/> to derive it from <see cref="Width"/> with the original aspect ratio,
    /// or to use the original height when <see cref="Width"/> is also <see langword="null"/>.
    /// </value>
    /// <exception cref="ArgumentOutOfRangeException">The value is less than 1.</exception>
    public int? Height {
        get;
        init {
            if (value < 1) {
                throw new ArgumentOutOfRangeException(nameof(Height), value, "Height must be at least 1.");
            }

            field = value;
        }
    }

    /// <summary>
    /// Gets the horizontal offset in pixels from the left edge of the anchor cell.
    /// </summary>
    /// <value>
    /// The offset. Default is 0.
    /// </value>
    /// <exception cref="ArgumentOutOfRangeException">The value is negative.</exception>
    public int OffsetX {
        get;
        init {
            if (value < 0) {
                throw new ArgumentOutOfRangeException(nameof(OffsetX), value, "Offset must not be negative.");
            }

            field = value;
        }
    }

    /// <summary>
    /// Gets the vertical offset in pixels from the top edge of the anchor cell.
    /// </summary>
    /// <value>
    /// The offset. Default is 0.
    /// </value>
    /// <exception cref="ArgumentOutOfRangeException">The value is negative.</exception>
    public int OffsetY {
        get;
        init {
            if (value < 0) {
                throw new ArgumentOutOfRangeException(nameof(OffsetY), value, "Offset must not be negative.");
            }

            field = value;
        }
    }

    /// <summary>
    /// Gets the file format detected from the content.
    /// </summary>
    public CellImageFormat Format { get; }

    /// <summary>
    /// Gets the width in pixels stored in the file.
    /// </summary>
    public int OriginalWidth { get; }

    /// <summary>
    /// Gets the height in pixels stored in the file.
    /// </summary>
    public int OriginalHeight { get; }

    /// <summary>
    /// Gets the width in pixels that the image is drawn with.
    /// </summary>
    public int RenderedWidth => Width
        ?? (Height.HasValue ? Scale(OriginalWidth, Height.Value, OriginalHeight) : OriginalWidth);

    /// <summary>
    /// Gets the height in pixels that the image is drawn with.
    /// </summary>
    public int RenderedHeight => Height
        ?? (Width.HasValue ? Scale(OriginalHeight, Width.Value, OriginalWidth) : OriginalHeight);

    /// <summary>
    /// Gets the bytes of the image file.
    /// </summary>
    public ReadOnlyMemory<byte> Content => content;

    private static int Scale(int originalOtherSide, int specified, int originalSameSide) {
        double scaled = Math.Round(
            originalOtherSide * (double)specified / originalSameSide, MidpointRounding.AwayFromZero
        );

        return (int)Math.Clamp(scaled, 1d, int.MaxValue);
    }
}
