using System.Drawing;
using System.IO.Compression;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter.Config;
using CloudyWing.SpreadsheetExporter.Exceptions;
using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class ExcelRendererHyperlinkTests {
    private static readonly string[] SheetNames = ["Main", "dbo.Orders", "my sheet", "O'Brien"];

    private static readonly CellStyle PlainStyle = new(
        HorizontalAlignment.Center, VerticalAlignment.Middle, true
    );

    [Test]
    public void Export_AnchorHyperlink_ShouldWriteInternalAddressOfTheAnchor() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Main").AddTemplate(new TestTemplate(
            [CreateCell(0, 0, "go", new AnchorHyperlink("target", "tip"))]
        ));
        Cell target = CreateCell(2, 4, "here", null);
        target.AnchorName = "target";
        document.CreateSheet("dbo.Orders").AddTemplate(new TestTemplate([target]));

        using XLWorkbook workbook = Load(document.Export());
        XLHyperlink link = workbook.Worksheet("Main").Cell("A1").GetHyperlink();

        using (Assert.EnterMultipleScope()) {
            Assert.That(link.InternalAddress, Is.EqualTo("'dbo.Orders'!C5"));
            Assert.That(link.Tooltip, Is.EqualTo("tip"));
        }
    }

    [Test]
    public void Render_UnresolvedAnchorHyperlink_ShouldThrowNotSupportedException() {
        SheetDefinition sheet = new SpreadsheetDocument(new ExcelRenderer()).CreateSheet("Main");
        sheet.AddTemplate(new TestTemplate([CreateCell(0, 0, "go", new AnchorHyperlink("target"))]));
        using MemoryStream stream = new();

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                () => new ExcelRenderer().Render([new SheetLayout(sheet)], stream),
                Throws.TypeOf<NotSupportedException>().With.Message.Contains(nameof(SpreadsheetDocument))
            );
            Assert.That(stream.Length, Is.Zero);
        }
    }

    [Test]
    public void Render_WorkbookHyperlink_ShouldWriteInternalAddressAndTooltip() {
        byte[] bytes = Export(
            CreateCell(1, 1, "to Orders", new WorkbookHyperlink("dbo.Orders", tooltip: "前往明細")),
            CreateCell(1, 2, "to my sheet", new WorkbookHyperlink("my sheet")),
            CreateCell(1, 3, "to O'Brien", new WorkbookHyperlink("O'Brien")),
            CreateCell(1, 4, "to range", new WorkbookHyperlink("Main", "C3:D4"))
        );

        using XLWorkbook workbook = Load(bytes);
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            XLHyperlink orders = worksheet.Cell("B2").GetHyperlink();
            Assert.That(orders.IsExternal, Is.False);
            Assert.That(orders.InternalAddress, Is.EqualTo("'dbo.Orders'!A1"));
            Assert.That(orders.Tooltip, Is.EqualTo("前往明細"));
            Assert.That(worksheet.Cell("B3").GetHyperlink().InternalAddress, Is.EqualTo("'my sheet'!A1"));
            Assert.That(worksheet.Cell("B4").GetHyperlink().InternalAddress, Is.EqualTo("'O''Brien'!A1"));
            Assert.That(worksheet.Cell("B5").GetHyperlink().InternalAddress, Is.EqualTo("'Main'!C3:D4"));
            Assert.That(worksheet.Cell("B3").GetHyperlink().Tooltip, Is.Empty);
        }
    }

    [Test]
    public void Render_ExternalHyperlink_ShouldWriteExternalAddress() {
        byte[] bytes = Export(
            CreateCell(1, 1, "web", new ExternalHyperlink("https://example.com/a?b=1&c=2", "開啟網站")),
            CreateCell(1, 2, "mail", new ExternalHyperlink("mailto:a@b.com"))
        );

        using XLWorkbook workbook = Load(bytes);
        IXLWorksheet worksheet = workbook.Worksheet("Main");
        XLHyperlink web = worksheet.Cell("B2").GetHyperlink();
        XLHyperlink mail = worksheet.Cell("B3").GetHyperlink();

        using (Assert.EnterMultipleScope()) {
            Assert.That(web.IsExternal, Is.True);
            Assert.That(web.ExternalAddress.AbsoluteUri, Is.EqualTo("https://example.com/a?b=1&c=2"));
            Assert.That(web.Tooltip, Is.EqualTo("開啟網站"));
            Assert.That(mail.IsExternal, Is.True);
            Assert.That(mail.ExternalAddress.OriginalString, Is.EqualTo("mailto:a@b.com"));
        }
    }

    [Test]
    public void Render_LinkedAndPlainCellWithSameStyle_ShouldHaveSameFont() {
        byte[] bytes = Export(
            CreateCell(1, 1, "linked", new WorkbookHyperlink("dbo.Orders"), PlainStyle),
            CreateCell(1, 2, "plain", null, PlainStyle)
        );

        AssertSameFont(bytes);
        AssertSameFont(Resave(bytes));

        static void AssertSameFont(byte[] data) {
            using XLWorkbook workbook = Load(data);
            IXLWorksheet worksheet = workbook.Worksheet("Main");
            IXLFont linked = worksheet.Cell("B2").Style.Font;
            IXLFont plain = worksheet.Cell("B3").Style.Font;

            using (Assert.EnterMultipleScope()) {
                Assert.That(worksheet.Cell("B2").HasHyperlink, Is.True);
                Assert.That(worksheet.Cell("B3").HasHyperlink, Is.False);
                Assert.That(linked.FontColor.ColorType, Is.Not.EqualTo(XLColorType.Theme));
                Assert.That(linked.FontColor, Is.EqualTo(plain.FontColor));
                Assert.That(linked.Underline, Is.EqualTo(XLFontUnderlineValues.None));
                Assert.That(linked.Underline, Is.EqualTo(plain.Underline));
            }
        }
    }

    [Test]
    public void Render_HyperlinkStyle_ShouldApplyBlueUnderline() {
        CellStyle style = new CellStyleConfiguration().HyperlinkStyle;

        byte[] bytes = Export(CreateCell(1, 1, "linked", new WorkbookHyperlink("dbo.Orders"), style));

        using XLWorkbook workbook = Load(bytes);
        IXLFont font = workbook.Worksheet("Main").Cell("B2").Style.Font;

        using (Assert.EnterMultipleScope()) {
            Assert.That(font.FontColor.Color.ToArgb() & 0xFFFFFF, Is.EqualTo(0x0563C1));
            Assert.That(font.Underline, Is.EqualTo(XLFontUnderlineValues.Single));
        }
    }

    [Test]
    public void Render_RedFontWithoutUnderline_ShouldKeepRedAndNoUnderline() {
        CellStyle style = PlainStyle with { Font = new CellFont("Arial", 10, Color.Red, FontStyles.None) };

        byte[] bytes = Export(CreateCell(1, 1, "linked", new ExternalHyperlink("https://example.com"), style));

        using XLWorkbook workbook = Load(bytes);
        IXLFont font = workbook.Worksheet("Main").Cell("B2").Style.Font;

        using (Assert.EnterMultipleScope()) {
            Assert.That(font.FontColor.Color.ToArgb(), Is.EqualTo(Color.Red.ToArgb()));
            Assert.That(font.Underline, Is.EqualTo(XLFontUnderlineValues.None));
        }
    }

    [Test]
    public void Render_DefaultFontWithColor_ShouldKeepSameColorAsPlainCell() {
        byte[] bytes = Export(
            new CellFont("Arial", 11, Color.DarkGreen, FontStyles.None),
            CreateCell(1, 1, "linked", new WorkbookHyperlink("dbo.Orders"), CellStyle.Empty),
            CreateCell(1, 2, "plain", null, CellStyle.Empty)
        );

        using XLWorkbook workbook = Load(bytes);
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("B3").Style.Font.FontColor.Color.ToArgb(), Is.EqualTo(Color.DarkGreen.ToArgb()));
            Assert.That(
                worksheet.Cell("B2").Style.Font.FontColor.Color.ToArgb(),
                Is.EqualTo(worksheet.Cell("B3").Style.Font.FontColor.Color.ToArgb())
            );
            Assert.That(worksheet.Cell("B2").Style.Font.Underline, Is.EqualTo(XLFontUnderlineValues.None));
        }
    }

    [Test]
    public void Render_DateTimeValueWithHyperlink_ShouldKeepAutomaticNumberFormat() {
        DateTime value = new(2026, 1, 2);

        byte[] bytes = Export(
            CreateCell(1, 1, value, new WorkbookHyperlink("dbo.Orders"), CellStyle.Empty),
            CreateCell(1, 2, value, null, CellStyle.Empty)
        );

        using XLWorkbook workbook = Load(bytes);
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("B3").Style.NumberFormat.NumberFormatId, Is.Not.Zero);
            Assert.That(
                worksheet.Cell("B2").Style.NumberFormat.NumberFormatId,
                Is.EqualTo(worksheet.Cell("B3").Style.NumberFormat.NumberFormatId)
            );
            Assert.That(
                worksheet.Cell("B2").Style.NumberFormat.Format,
                Is.EqualTo(worksheet.Cell("B3").Style.NumberFormat.Format)
            );
        }
    }

    [Test]
    public void Render_FormulaWithHyperlink_ShouldKeepBoth() {
        Cell cell = new() {
            Point = new Point(0, 2),
            FormulaGenerator = (_, _) => "1+1",
            HyperlinkGenerator = (_, _) => new WorkbookHyperlink("dbo.Orders"),
            CellStyleGenerator = (_, _) => PlainStyle
        };

        byte[] bytes = Export(cell);

        using XLWorkbook workbook = Load(bytes);
        IXLCell actual = workbook.Worksheet("Main").Cell("A3");

        using (Assert.EnterMultipleScope()) {
            Assert.That(actual.FormulaA1, Is.EqualTo("1+1"));
            Assert.That(actual.HasHyperlink, Is.True);
            Assert.That(actual.GetHyperlink().InternalAddress, Is.EqualTo("'dbo.Orders'!A1"));
        }
    }

    [Test]
    public void Render_MergedCellWithHyperlink_ShouldWriteSingleHyperlinkAtTopLeft() {
        Cell cell = CreateCell(1, 1, "merged", new WorkbookHyperlink("dbo.Orders"), PlainStyle);
        cell.Size = new Size(3, 2);

        byte[] bytes = Export(cell);

        using XLWorkbook workbook = Load(bytes);
        IXLWorksheet worksheet = workbook.Worksheet("Main");
        string sheetXml = ReadSheetXml(bytes, 1);
        MatchCollection refs = Regex.Matches(sheetXml, "<(?:\\w+:)?hyperlink ref=\"([^\"]+)\"");

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("B2").MergedRange().RangeAddress.ToString(), Is.EqualTo("B2:D3"));
            Assert.That(refs, Has.Count.EqualTo(1));
            Assert.That(refs[0].Groups[1].Value, Is.EqualTo("B2"));
            Assert.That(worksheet.Cell("C2").HasHyperlink, Is.False);
            Assert.That(worksheet.Cell("B2").Style.Font.Underline, Is.EqualTo(XLFontUnderlineValues.None));
        }
    }

    [Test]
    public void Export_WorkbookHyperlinkToMissingSheet_ShouldWriteLinkUnlessLayoutIsValidated() {
        SpreadsheetDocument document = CreateDocument(
            null,
            CreateCell(1, 1, "broken", new WorkbookHyperlink("dbo.Orderz"), PlainStyle)
        );

        SpreadsheetLayoutException? exception = Assert.Throws<SpreadsheetLayoutException>(() => document.ValidateLayout());
        byte[] bytes = document.Export();

        using XLWorkbook workbook = Load(bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                exception!.Diagnostics.Select(x => x.Code),
                Has.Member(LayoutDiagnosticCodes.HyperlinkTargetSheetNotFound)
            );
            Assert.That(
                workbook.Worksheet("Main").Cell("B2").GetHyperlink().InternalAddress,
                Is.EqualTo("'dbo.Orderz'!A1")
            );
        }
    }

    [Test]
    public void Render_NullOrMissingHyperlink_ShouldNotWriteHyperlink() {
        Cell nullLink = CreateCell(1, 1, "null link", null, PlainStyle);
        nullLink.HyperlinkGenerator = (_, _) => null;
        Cell missing = CreateCell(1, 2, "missing", null, PlainStyle);

        byte[] bytes = Export(nullLink, missing);

        using XLWorkbook workbook = Load(bytes);
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("B2").HasHyperlink, Is.False);
            Assert.That(worksheet.Cell("B3").HasHyperlink, Is.False);
            Assert.That(worksheet.Cell("B2").Style.Font.FontColor.ColorType, Is.Not.EqualTo(XLColorType.Theme));
            Assert.That(worksheet.Cell("B2").Style.Font.Underline, Is.EqualTo(XLFontUnderlineValues.None));
            Assert.That(ReadSheetXml(bytes, 1), Does.Not.Contain("hyperlink"));
        }
    }

    private static byte[] Export(params Cell[] cells) {
        return Export(null, cells);
    }

    private static byte[] Export(CellFont? defaultFont, params Cell[] cells) {
        return CreateDocument(defaultFont, cells).Export();
    }

    private static SpreadsheetDocument CreateDocument(CellFont? defaultFont, params Cell[] cells) {
        SpreadsheetDocument document = new(new ExcelRenderer()) {
            DefaultFont = defaultFont
        };

        foreach (string name in SheetNames) {
            SheetDefinition sheet = document.CreateSheet(name);

            if (name == "Main") {
                sheet.AddTemplate(new TestTemplate(cells));
            }
        }

        return document;
    }

    private static Cell CreateCell(int column, int row, object? value, CellHyperlink? hyperlink, CellStyle? style = null) {
        return new Cell {
            Point = new Point(column, row),
            ValueGenerator = (_, _) => value,
            HyperlinkGenerator = hyperlink is null ? null : (_, _) => hyperlink,
            CellStyleGenerator = (_, _) => style ?? PlainStyle
        };
    }

    private static XLWorkbook Load(byte[] bytes) {
        return new XLWorkbook(new MemoryStream(bytes));
    }

    private static byte[] Resave(byte[] bytes) {
        using XLWorkbook workbook = Load(bytes);
        using MemoryStream output = new();
        workbook.SaveAs(output);
        return output.ToArray();
    }

    private static string ReadSheetXml(byte[] bytes, int sheetNumber) {
        using ZipArchive archive = new(new MemoryStream(bytes));
        ZipArchiveEntry entry = archive.GetEntry($"xl/worksheets/sheet{sheetNumber}.xml")!;
        using StreamReader reader = new(entry.Open());
        return reader.ReadToEnd();
    }

    private sealed class TestTemplate : ISheetTemplate {
        private readonly IReadOnlyList<Cell> cells;

        public TestTemplate(IReadOnlyList<Cell> cells) {
            this.cells = cells;
        }

        public int ColumnSpan => cells.Count == 0 ? 0 : cells.Max(x => x.Point.X + x.Size.Width);

        public int RowSpan => cells.Count == 0 ? 0 : cells.Max(x => x.Point.Y + x.Size.Height);

        public TemplateLayout GetLayout() {
            return new TemplateLayout([.. cells], RowSpan, new Dictionary<int, double?>());
        }
    }
}
