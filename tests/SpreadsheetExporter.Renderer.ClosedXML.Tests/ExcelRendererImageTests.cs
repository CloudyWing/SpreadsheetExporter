using System.IO.Compression;
using ClosedXML.Excel;
using ClosedXML.Excel.Drawings;
using CloudyWing.SpreadsheetExporter.Templates.Grid;
using CloudyWing.SpreadsheetExporter.Templates.RecordSet;
using CloudyWing.SpreadsheetExporter.Tests;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class ExcelRendererImageTests {
    private static IEnumerable<TestCaseData> JpegVariants() {
        byte[] jfif = TestImages.JpegJfif;
        int scanIndex = jfif.AsSpan().IndexOf((ReadOnlySpan<byte>)[0xFF, 0xDA, 0x00, 0x0C]);
        yield return new TestCaseData((byte[])[.. jfif[..scanIndex], 0xFF, 0xFF, .. jfif[scanIndex..]])
            .SetArgDisplayNames("FillBytesAfterFrame");
        yield return new TestCaseData(TestImages.JpegJfif).SetArgDisplayNames("Jfif");
        yield return new TestCaseData(TestImages.JpegExif).SetArgDisplayNames("Exif");
        yield return new TestCaseData(TestImages.JpegAdobe).SetArgDisplayNames("Adobe");
        yield return new TestCaseData(TestImages.JpegComment).SetArgDisplayNames("Comment");
        yield return new TestCaseData(TestImages.JpegQuantizationTable).SetArgDisplayNames("QuantizationTable");
    }

    [TestCaseSource(nameof(JpegVariants))]
    public void Export_JpegImage_ShouldBeReadBack(byte[] content) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Images").AddTemplate(
            new GridTemplate().CreateRow().CreateCell(cell => cell.ImageGenerator = (_, _) => new CellImage(content))
        );

        using XLWorkbook workbook = new(new MemoryStream(document.Export()));
        IXLPicture picture = workbook.Worksheet(1).Pictures.Single();

        using (Assert.EnterMultipleScope()) {
            Assert.That(picture.Format, Is.EqualTo(XLPictureFormat.Jpeg));
            Assert.That((picture.Width, picture.Height), Is.EqualTo((40, 20)));
        }
    }

    private static IEnumerable<TestCaseData> JpegWithoutKnownFirstSegment() {
        // 索引 17 是 Adobe 段的 transform，0 表示像素以 RGB 儲存
        byte[] adobeRgb = TestImages.JpegAdobe;
        adobeRgb[17] = 0;
        yield return new TestCaseData(adobeRgb).SetArgDisplayNames("AdobeRgb");
        yield return new TestCaseData(TestImages.JpegComment).SetArgDisplayNames("Comment");
        yield return new TestCaseData(TestImages.JpegQuantizationTable).SetArgDisplayNames("QuantizationTable");
    }

    [TestCaseSource(nameof(JpegWithoutKnownFirstSegment))]
    public void Export_JpegWithoutJfifOrExif_ShouldOnlyInsertAnEmptyExifSegment(byte[] content) {
        byte[] exifSegment = [
            0xFF, 0xE1, 0x00, 0x16, 0x45, 0x78, 0x69, 0x66, 0x00, 0x00, 0x49, 0x49,
            0x2A, 0x00, 0x08, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00
        ];

        byte[] media = ExportAndReadMedia(content);

        using (Assert.EnterMultipleScope()) {
            Assert.That(media.AsSpan().IndexOf("JFIF\0"u8), Is.EqualTo(-1));
            Assert.That(media, Is.EqualTo((byte[])[.. content[..2], .. exifSegment, .. content[2..]]));
        }
    }

    private static IEnumerable<TestCaseData> JpegWithKnownFirstSegment() {
        yield return new TestCaseData(TestImages.JpegJfif).SetArgDisplayNames("Jfif");
        yield return new TestCaseData(TestImages.JpegExif).SetArgDisplayNames("Exif");
    }

    [TestCaseSource(nameof(JpegWithKnownFirstSegment))]
    public void Export_JpegStartingWithJfifOrExif_ShouldWriteTheContentUnchanged(byte[] content) {
        byte[] media = ExportAndReadMedia(content);

        Assert.That(media, Is.EqualTo(content));
    }

    [TestCase(3)]
    [TestCase(300)]
    public void Export_ImagesAroundRecords_ShouldStayOnTheirOwnCells(int recordCount) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        SheetDefinition sheet = document.CreateSheet("Images");
        sheet.AddTemplate(CreateImageRow(new CellImage(TestImages.Png) { Width = 80 }));
        RecordSetTemplate<Tuple<int>> records = new(Enumerable.Range(1, recordCount).Select(x => Tuple.Create(x)));
        records.Columns.Add("Id", x => x.Item1);
        sheet.AddTemplate(records);
        sheet.AddTemplate(CreateImageRow(new CellImage(TestImages.Png) { Height = 10, OffsetX = 3, OffsetY = 2 }));

        using XLWorkbook workbook = new(new MemoryStream(document.Export()));
        IXLPicture[] pictures = [.. workbook.Worksheet(1).Pictures.OrderBy(x => x.TopLeftCell.Address.RowNumber)];

        using (Assert.EnterMultipleScope()) {
            Assert.That(pictures, Has.Length.EqualTo(2));
            Assert.That(pictures[0].TopLeftCell.Address.ToString(), Is.EqualTo("A1"));
            Assert.That((pictures[0].Width, pictures[0].Height), Is.EqualTo((80, 40)));
            Assert.That(pictures[0].Placement, Is.EqualTo(XLPicturePlacement.Move));
            Assert.That(pictures[1].TopLeftCell.Address.ToString(), Is.EqualTo($"A{recordCount + 3}"));
            Assert.That((pictures[1].Width, pictures[1].Height), Is.EqualTo((20, 10)));
            Assert.That(pictures[1].GetOffset(XLMarkerPosition.TopLeft), Is.EqualTo(new System.Drawing.Point(3, 2)));
        }
    }

    [Test]
    public void Export_ImagesWithOtherSettings_ShouldKeepCountAndPosition() {
        SpreadsheetDocument document = new(new ExcelRenderer(new ExcelRendererOptions { EvaluateFormulas = true })) {
            DefaultFont = new CellFont("Arial", 14)
        };
        CellImage shared = new(TestImages.Png);
        SheetDefinition sheet = document.CreateSheet("Images");
        sheet.SetPassword("password");
        sheet.AddTemplate(
            new GridTemplate()
                .CreateRow()
                .CreateCell(cell => {
                    cell.ImageGenerator = (_, _) => shared;
                    cell.FormulaGenerator = (_, _) => "1+1";
                    cell.HyperlinkGenerator = (_, _) => new ExternalHyperlink("https://example.com");
                }, 2, 3)
                .CreateCell(cell => cell.ImageGenerator = (_, _) => shared)
                .CreateRow()
                .CreateCell(cell => cell.ImageGenerator = (_, _) => null)
        );
        document.CreateSheet("Second").AddTemplate(CreateImageRow(shared));

        using XLWorkbook workbook = new(new MemoryStream(document.Export()));

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                workbook.Worksheet(1).Pictures.Select(x => x.TopLeftCell.Address.ToString()),
                Is.EquivalentTo(new[] { "A1", "C1" })
            );
            Assert.That(workbook.Worksheet(2).Pictures.Single().TopLeftCell.Address.ToString(), Is.EqualTo("A1"));
            Assert.That(workbook.Worksheet(1).Cell("A1").CachedValue.GetNumber(), Is.EqualTo(2));
        }
    }

    [Test]
    public void Export_WithoutImages_ShouldNotWriteMediaOrDrawings() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Images").AddTemplate(new GridTemplate().CreateRow().CreateCell("x"));

        using ZipArchive archive = new(new MemoryStream(document.Export()));

        Assert.That(
            archive.Entries.Select(x => x.FullName),
            Has.None.StartsWith("xl/media").And.None.StartsWith("xl/drawings")
        );
    }

    private static byte[] ExportAndReadMedia(byte[] content) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Images").AddTemplate(CreateImageRow(new CellImage(content)));

        using ZipArchive archive = new(new MemoryStream(document.Export()));
        using Stream entry = archive.Entries.Single(x => x.FullName.StartsWith("xl/media/")).Open();
        using MemoryStream buffer = new();
        entry.CopyTo(buffer);
        return buffer.ToArray();
    }

    private static GridTemplate CreateImageRow(CellImage image) {
        return new GridTemplate().CreateRow().CreateCell(cell => cell.ImageGenerator = (_, _) => image);
    }
}
