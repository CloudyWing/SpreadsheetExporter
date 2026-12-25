using System.Buffers.Binary;
using System.Runtime.InteropServices;
using System.Text;

namespace CloudyWing.SpreadsheetExporter.Tests;

[TestFixture]
internal class CellImageTests {
    // 1x1 單一色彩元件的 SOF0 段，以及後面帶 1 位元組影像資料的 SOS 段
    private static readonly byte[] JpegFrame = [0xFF, 0xC0, 0x00, 0x0B, 8, 0, 1, 0, 1, 1, 1, 0x11, 0];
    private static readonly byte[] JpegScan = [0xFF, 0xDA, 0x00, 0x08, 1, 1, 0, 0, 0x3F, 0, 0x00];

    private static IEnumerable<TestCaseData> JpegVariants() {
        yield return new TestCaseData(TestImages.JpegJfif).SetArgDisplayNames("Jfif");
        yield return new TestCaseData(TestImages.JpegExif).SetArgDisplayNames("Exif");
        yield return new TestCaseData(TestImages.JpegAdobe).SetArgDisplayNames("Adobe");
        yield return new TestCaseData(TestImages.JpegComment).SetArgDisplayNames("Comment");
        yield return new TestCaseData(TestImages.JpegQuantizationTable).SetArgDisplayNames("QuantizationTable");
    }

    [Test]
    public void Constructor_Png_ShouldReadFormatAndSize() {
        CellImage sut = new(TestImages.Png);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.Format, Is.EqualTo(CellImageFormat.Png));
            Assert.That((sut.OriginalWidth, sut.OriginalHeight), Is.EqualTo((40, 20)));
        }
    }

    [TestCaseSource(nameof(JpegVariants))]
    public void Constructor_Jpeg_ShouldReadFormatAndSize(byte[] content) {
        CellImage sut = new(content);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.Format, Is.EqualTo(CellImageFormat.Jpeg));
            Assert.That((sut.OriginalWidth, sut.OriginalHeight), Is.EqualTo((40, 20)));
        }
    }

    private static IEnumerable<TestCaseData> MinimalJpegs() {
        yield return new TestCaseData(CreateJpeg(JpegFrame, JpegScan)).SetArgDisplayNames("Baseline");
        yield return new TestCaseData(CreateJpeg([0xFF, 0xC1, .. JpegFrame[2..]], JpegScan))
            .SetArgDisplayNames("ExtendedSequential");
        yield return new TestCaseData(CreateJpeg([0xFF, 0xC2, .. JpegFrame[2..]], JpegScan))
            .SetArgDisplayNames("Progressive");
        yield return new TestCaseData(CreateJpeg(JpegFrame, [0xFF, 0xFF], JpegScan))
            .SetArgDisplayNames("FillBytesAfterFrame");
        yield return new TestCaseData(CreateJpeg(JpegFrame, JpegScan[..^1], [0xFF, 0x00]))
            .SetArgDisplayNames("ScanDataStartingWithEscapedFf");
    }

    [TestCaseSource(nameof(MinimalJpegs))]
    public void Constructor_MinimalJpeg_ShouldReadSize(byte[] content) {
        CellImage sut = new(content);

        Assert.That((sut.OriginalWidth, sut.OriginalHeight), Is.EqualTo((1, 1)));
    }

    [Test]
    public void Constructor_Null_ShouldThrowArgumentNullException() {
        Assert.That(() => new CellImage(null!), Throws.TypeOf<ArgumentNullException>());
    }

    private static IEnumerable<TestCaseData> InvalidContents() {
        byte[] png = TestImages.Png;
        yield return new TestCaseData(Array.Empty<byte>()).SetArgDisplayNames("Empty");
        yield return new TestCaseData(Encoding.ASCII.GetBytes("plain text")).SetArgDisplayNames("Text");
        yield return new TestCaseData(TestImages.Gif).SetArgDisplayNames("Gif");
        yield return new TestCaseData(TestImages.Bmp).SetArgDisplayNames("Bmp");
        yield return new TestCaseData(png[..^1]).SetArgDisplayNames("PngWithoutCompleteIend");
        yield return new TestCaseData(png[..40]).SetArgDisplayNames("TruncatedPng");
        byte[] pngWithoutImageData = RemovePngChunk(png, "IDAT");
        yield return new TestCaseData(pngWithoutImageData).SetArgDisplayNames("PngWithoutImageData");
        // IEND 固定為最後 12 位元組，在它之前插入長度為 0 的 IDAT
        yield return new TestCaseData((byte[])[
            .. pngWithoutImageData[..^12], 0, 0, 0, 0, .. "IDAT"u8, 0x35, 0xAF, 0x06, 0x1E, .. png[^12..]
        ]).SetArgDisplayNames("PngWithEmptyImageData");
        yield return new TestCaseData(new byte[] { 0xFF, 0xD8, 0xFF, 0xD9, 0x00, 0x00 }).SetArgDisplayNames("JpegEoi");
        yield return new TestCaseData(new byte[] { 0xFF, 0xD8, 0xFF, 0xDA, 0x00, 0x02 }).SetArgDisplayNames("JpegSosFirst");
        yield return new TestCaseData(new byte[] { 0xFF, 0xD8, 0xFF, 0xFE, 0x00, 0x04, 0x41, 0x42 })
            .SetArgDisplayNames("JpegWithoutSof");
        yield return new TestCaseData(new byte[] { 0xFF, 0xD8, 0xFF, 0xC3, 0x00, 0x08, 8, 0, 1, 0, 1, 0 })
            .SetArgDisplayNames("JpegLosslessSof");
        yield return new TestCaseData(new byte[] { 0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x40, 0x41, 0x42 })
            .SetArgDisplayNames("JpegSegmentBeyondContent");
        yield return new TestCaseData(new byte[] { 0xFF, 0xD8, 0xFF, 0xC0, 0x00, 0x07, 8, 0, 1, 0, 1 })
            .SetArgDisplayNames("JpegSofWithoutComponentCount");
        yield return new TestCaseData(CreateJpeg([0xFF, 0xC0, 0x00, 0x08, 8, 0, 1, 0, 1, 0], JpegScan))
            .SetArgDisplayNames("JpegSofWithZeroComponents");
        yield return new TestCaseData(CreateJpeg([0xFF, 0xC0, 0x00, 0x0B, 8, 0, 1, 0, 1, 3, 1, 0x11, 0], JpegScan))
            .SetArgDisplayNames("JpegSofWithMissingComponents");
        yield return new TestCaseData(CreateJpeg(JpegFrame)).SetArgDisplayNames("JpegWithoutScan");
        yield return new TestCaseData(CreateJpeg(JpegFrame, JpegScan[..^1])).SetArgDisplayNames("JpegWithoutScanData");
        yield return new TestCaseData(CreateJpeg(JpegFrame, JpegScan[..^1], [0xFF, 0xD9]))
            .SetArgDisplayNames("JpegScanFollowedByEoi");
        yield return new TestCaseData(CreateJpeg(JpegFrame, [0xFF, 0xDA, 0x00, 0x06, 1, 0, 0x3F, 0, 0x00]))
            .SetArgDisplayNames("JpegScanWithMissingComponents");
        yield return new TestCaseData(CreateJpeg(JpegFrame, [0xFF, 0xDA, 0x00, 0x02]))
            .SetArgDisplayNames("JpegScanWithoutFields");
        yield return new TestCaseData(CreateJpeg(JpegFrame, [0xFF, 0xDA, 0x00, 0x06, 0, 0, 0x3F, 0, 0x00]))
            .SetArgDisplayNames("JpegScanWithZeroComponents");
        yield return new TestCaseData(
            CreateJpeg(JpegFrame, [0xFF, 0xDA, 0x00, 0x0A, 2, 1, 0, 2, 0, 0, 0x3F, 0, 0x00])
        ).SetArgDisplayNames("JpegScanWithMoreComponentsThanFrame");
        yield return new TestCaseData(CreateJpeg(JpegFrame, JpegScan[..^1], [0xFF]))
            .SetArgDisplayNames("JpegScanDataWithOnlyFf");
        yield return new TestCaseData(CreateJpeg(JpegScan, JpegFrame)).SetArgDisplayNames("JpegScanBeforeFrame");
        yield return new TestCaseData(CreateJpeg(JpegFrame, JpegFrame, JpegScan)).SetArgDisplayNames("JpegTwoFrames");
        yield return new TestCaseData(CreateJpeg([0xFF, 0xFF], JpegFrame, JpegScan))
            .SetArgDisplayNames("JpegFillBytesBeforeFrame");
    }

    private static byte[] RemovePngChunk(byte[] png, string type) {
        List<byte> result = [.. png[..8]];
        int position = 8;
        while (position < png.Length) {
            int end = position + 12 + (int)BinaryPrimitives.ReadUInt32BigEndian(png.AsSpan(position));
            if (Encoding.ASCII.GetString(png, position + 4, 4) != type) {
                result.AddRange(png[position..end]);
            }

            position = end;
        }

        return [.. result];
    }

    private static byte[] CreateJpeg(params byte[][] segments) {
        return [0xFF, 0xD8, .. segments.SelectMany(x => x)];
    }

    [TestCaseSource(nameof(InvalidContents))]
    public void Constructor_UnsupportedContent_ShouldThrowArgumentException(byte[] content) {
        Assert.That(() => new CellImage(content), Throws.TypeOf<ArgumentException>());
    }

    [TestCase(null, null, 40, 20)]
    [TestCase(100, null, 100, 50)]
    [TestCase(null, 50, 100, 50)]
    [TestCase(10, 90, 10, 90)]
    [TestCase(1, null, 1, 1)]
    [TestCase(5, null, 5, 3)]
    public void RenderedSize_ShouldKeepAspectRatioWhenOnlyOneSideIsSet(
        int? width, int? height, int expectedWidth, int expectedHeight
    ) {
        CellImage sut = new(TestImages.Png) { Width = width, Height = height };

        Assert.That((sut.RenderedWidth, sut.RenderedHeight), Is.EqualTo((expectedWidth, expectedHeight)));
    }

    [Test]
    public void Init_WidthLessThanOne_ShouldThrowArgumentOutOfRangeException() {
        Assert.That(() => new CellImage(TestImages.Png) { Width = 0 }, Throws.TypeOf<ArgumentOutOfRangeException>());
    }

    [Test]
    public void Init_HeightLessThanOne_ShouldThrowArgumentOutOfRangeException() {
        Assert.That(() => new CellImage(TestImages.Png) { Height = 0 }, Throws.TypeOf<ArgumentOutOfRangeException>());
    }

    [Test]
    public void Init_NegativeOffsetX_ShouldThrowArgumentOutOfRangeException() {
        Assert.That(() => new CellImage(TestImages.Png) { OffsetX = -1 }, Throws.TypeOf<ArgumentOutOfRangeException>());
    }

    [Test]
    public void Init_NegativeOffsetY_ShouldThrowArgumentOutOfRangeException() {
        Assert.That(() => new CellImage(TestImages.Png) { OffsetY = -1 }, Throws.TypeOf<ArgumentOutOfRangeException>());
    }

    [Test]
    public void Content_AfterSourceArrayIsModified_ShouldNotChange() {
        byte[] source = TestImages.Png;
        CellImage sut = new(source);

        Array.Clear(source);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.Content.ToArray(), Is.EqualTo(TestImages.Png));
            Assert.That(MemoryMarshal.TryGetArray(sut.Content, out ArraySegment<byte> segment), Is.True);
            Assert.That(segment.Array, Is.Not.SameAs(source));
        }
    }

    [Test]
    public void GetImage_ShouldPassCellPositionToTheGenerator() {
        (int Column, int Row) actual = default;
        Cell cell = new() {
            Point = new System.Drawing.Point(2, 3),
            ImageGenerator = (column, row) => {
                actual = (column, row);
                return new CellImage(TestImages.Png);
            }
        };

        CellImage? image = cell.GetImage();

        using (Assert.EnterMultipleScope()) {
            Assert.That(image, Is.Not.Null);
            Assert.That(actual, Is.EqualTo((2, 3)));
        }
    }
}
