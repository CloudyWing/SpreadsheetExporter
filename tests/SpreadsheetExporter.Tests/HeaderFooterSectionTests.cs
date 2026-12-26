using CloudyWing.SpreadsheetExporter.Exceptions;
using CloudyWing.SpreadsheetExporter.Templates.Grid;

using static CloudyWing.SpreadsheetExporter.Tests.AnchorHyperlinkTests;

namespace CloudyWing.SpreadsheetExporter.Tests;

[TestFixture]
internal class HeaderFooterSectionTests {
    [Test]
    public void AddText_WithAmpersandAndLineBreaks_ShouldEncode() {
        HeaderFooterSection sut = new PageSettings().Header.Left;

        sut.AddText("A&B\r\nC\rD").AddText("");

        Assert.That(sut.FormatCode, Is.EqualTo("A&&B\nC\nD"));
    }

    [TestCase("-1", "&P&B&B-1")]
    [TestCase("+1", "&P&B&B+1")]
    [TestCase("-A", "&P&B&B-A")]
    [TestCase("1", "&P1")]
    [TestCase(" -1", "&P -1")]
    public void AddText_AfterPageNumber_ShouldSeparateOnlyOperators(string text, string expected) {
        HeaderFooterSection sut = new PageSettings().Header.Left;

        sut.AddPageNumber().AddText(text);

        Assert.That(sut.FormatCode, Is.EqualTo(expected));
    }

    [Test]
    public void AddText_AfterTotalPagesAndEmptyText_ShouldSeparateOperator() {
        HeaderFooterSection sut = new PageSettings().Header.Left;

        sut.AddTotalPages().AddText("").AddText("-").AddText("-");

        Assert.That(sut.FormatCode, Is.EqualTo("&N&B&B--"));
    }

    [Test]
    public void AddText_BeforePageNumber_ShouldNotSeparate() {
        HeaderFooterSection sut = new PageSettings().Header.Left;

        sut.AddText("-").AddPageNumber().AddTotalPages();

        Assert.That(sut.FormatCode, Is.EqualTo("-&P&N"));
    }

    [Test]
    public void Clear_ShouldRemoveContentAndFieldState() {
        HeaderFooterSection sut = new PageSettings().Header.Left;

        sut.AddPageNumber().Clear().AddText("-1");

        Assert.That(sut.FormatCode, Is.EqualTo("-1"));
    }

    [Test]
    public void AddText_Null_ShouldThrowArgumentNullException() {
        HeaderFooterSection sut = new PageSettings().Header.Left;

        Assert.That(() => sut.AddText(null!), Throws.TypeOf<ArgumentNullException>());
    }

    // 不成對的代理字元無法放進 TestCase 引數
    [Test]
    public void AddText_WithCharactersNotAllowedByXml_ShouldThrowArgumentException() {
        HeaderFooterSection sut = new PageSettings().Header.Left;

        using (Assert.EnterMultipleScope()) {
            Assert.That(() => sut.AddText("\u0001"), Throws.TypeOf<ArgumentException>());
            Assert.That(() => sut.AddText("a\uD800"), Throws.TypeOf<ArgumentException>());
            Assert.That(() => sut.AddText("\uDC00\uD800"), Throws.TypeOf<ArgumentException>());
            Assert.That(() => sut.AddText("\U0001F600"), Throws.Nothing);
            Assert.That(sut.FormatCode, Is.EqualTo("\U0001F600"));
        }
    }

    [Test]
    public void FormatCode_ShouldPrefixOnlyNonEmptySections() {
        PageSettings settings = new();

        settings.Footer.Right.AddPageNumber();
        settings.Footer.Left.AddText("x");

        using (Assert.EnterMultipleScope()) {
            Assert.That(settings.Footer.FormatCode, Is.EqualTo("&Lx&R&P"));
            Assert.That(settings.Header.FormatCode, Is.Empty);
        }
    }

    private static IEnumerable<TestCaseData> ExportMethods() {
        return AnchorHyperlinkTests.ExportMethods();
    }

    [TestCaseSource(nameof(ExportMethods))]
    public async Task Export_HeaderTooLong_ShouldThrowBeforeRenderingAsync(
        Func<SpreadsheetDocument, Stream, string, Task> export
    ) {
        RecordingRenderer renderer = new();
        SpreadsheetDocument sut = new(renderer);
        SheetDefinition sheet = sut.CreateSheet("Main");
        sheet.AddTemplate(new GridTemplate().CreateRow().CreateCell("x"));
        // 加上 &L 前綴後為 256 字
        sheet.PageSettings.Header.Left.AddText(new string('a', 254));
        using MemoryStream stream = new();
        string path = Path.Combine(TestContext.CurrentContext.WorkDirectory, $"{Guid.NewGuid():N}.test");

        SpreadsheetLayoutException? exception = await Assert.ThrowsAsync<SpreadsheetLayoutException>(
            async () => await export(sut, stream, path)
        );

        using (Assert.EnterMultipleScope()) {
            LayoutDiagnostic diagnostic = exception!.Diagnostics.Single();
            Assert.That(diagnostic.Code, Is.EqualTo(LayoutDiagnosticCodes.HeaderFooterTooLong));
            Assert.That(diagnostic.Message, Does.Contain("Main").And.Contain("header").And.Contain("256"));
            Assert.That(diagnostic.Source!.Path, Is.EqualTo("Sheets[0].PageSettings.Header"));
            Assert.That(diagnostic.Range, Is.Null);
            Assert.That(renderer.RenderCount, Is.Zero);
            Assert.That(stream.Length, Is.Zero);
            Assert.That(File.Exists(path), Is.False);
        }
    }

    [Test]
    public void GetLayoutDiagnostics_WithFooterAtAndBeyondLimit_ShouldReportOnlyBeyond() {
        SpreadsheetDocument sut = new(new RecordingRenderer());
        sut.CreateSheet("Fits").PageSettings.Footer.Left.AddText(new string('a', 253));
        sut.CreateSheet("TooLong").PageSettings.Footer.Left.AddText(new string('a', 254));

        IReadOnlyList<LayoutDiagnostic> diagnostics = sut.GetLayoutDiagnostics();

        Assert.That(
            diagnostics.Select(x => x.Source!.Path), Is.EqualTo(new[] { "Sheets[1].PageSettings.Footer" })
        );
    }

    [Test]
    public void FromJson_WithHeaderFooterAndMargins_ShouldMatchCodeConfiguration() {
        SpreadsheetDocument expected = new(new RecordingRenderer());
        PageSettings settings = expected.CreateSheet().PageSettings;
        settings.TopMargin = 1;
        settings.BottomMargin = 0;
        settings.LeftMargin = 0.5;
        settings.IsHorizontallyCentered = true;
        settings.Header.Left.AddText("A&B");
        settings.Footer.Center.AddText("p ").AddPageNumber().AddText("-").AddTotalPages();
        SpreadsheetManager.SetRenderer(() => new RecordingRenderer());

        SpreadsheetDocument sut = SpreadsheetDocument.FromJson("""
            [
              {
                "PageSettings": {
                  "TopMargin": 1,
                  "BottomMargin": "0",
                  "LeftMargin": 0.5,
                  "RightMargin": null,
                  "IsHorizontallyCentered": true,
                  "Header": { "Left": "A&B", "Center": null },
                  "Footer": {
                    "Center": [ "p ", { "Field": "pagenumber" }, "-", { "Field": "TotalPages" } ]
                  }
                },
                "Templates": []
              }
            ]
            """);

        PageSettings actual = sut.GetSheet(0).PageSettings;
        using (Assert.EnterMultipleScope()) {
            Assert.That(actual.Header.FormatCode, Is.EqualTo(settings.Header.FormatCode));
            Assert.That(actual.Footer.FormatCode, Is.EqualTo(settings.Footer.FormatCode));
            Assert.That(
                (actual.TopMargin, actual.BottomMargin, actual.LeftMargin, actual.RightMargin),
                Is.EqualTo((settings.TopMargin, settings.BottomMargin, settings.LeftMargin, settings.RightMargin))
            );
            Assert.That(actual.IsHorizontallyCentered, Is.True);
        }
    }

    [TestCase("""{ "TopMargin": -1 }""", "SE-JSON-003")]
    [TestCase("""{ "LeftMargin": "NaN" }""", "SE-JSON-003")]
    [TestCase("""{ "RightMargin": "Infinity" }""", "SE-JSON-003")]
    [TestCase("""{ "BottomMargin": "abc" }""", "SE-JSON-001")]
    [TestCase("""{ "Header": "x" }""", "SE-JSON-001")]
    [TestCase("""{ "Header": { "Left": 1 } }""", "SE-JSON-001")]
    [TestCase("""{ "Header": { "Left": [ 1 ] } }""", "SE-JSON-001")]
    [TestCase("""{ "Header": { "Left": [ {} ] } }""", "SE-JSON-002")]
    [TestCase("""{ "Header": { "Left": [ { "Field": "Date" } ] } }""", "SE-JSON-003")]
    [TestCase("""{ "Header": { "Left": "\u0001" } }""", "SE-JSON-003")]
    public void FromJson_WithInvalidPageSettings_ShouldThrowWithCode(string pageSettings, string code) {
        SpreadsheetManager.SetRenderer(() => new RecordingRenderer());
        string json = $$"""[ { "PageSettings": {{pageSettings}}, "Templates": [] } ]""";

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(exception!.Message, Does.Contain(code));
    }

    [TestCase("""{ "Header": { "Left": "\uD800" } }""", "PageSettings.Header.Left")]
    [TestCase("""{ "Footer": { "Right": [ "a", "\uDC00" ] } }""", "PageSettings.Footer.Right[1]")]
    [TestCase("""{ "Header": { "Left": [ { "Field": "\uD800" } ] } }""", "PageSettings.Header.Left[0].Field")]
    [TestCase("""{ "TopMargin": "\uD800" }""", "PageSettings.TopMargin")]
    [TestCase("""{ "BottomMargin": "\uD800" }""", "PageSettings.BottomMargin")]
    [TestCase("""{ "LeftMargin": "\uD800" }""", "PageSettings.LeftMargin")]
    [TestCase("""{ "RightMargin": "\uD800" }""", "PageSettings.RightMargin")]
    [TestCase("""{ "IsHorizontallyCentered": "\uD800" }""", "PageSettings.IsHorizontallyCentered")]
    public void FromJson_WithUnpairedSurrogate_ShouldThrowInvalidValueWithPath(string pageSettings, string path) {
        SpreadsheetManager.SetRenderer(() => new RecordingRenderer());
        string json = $$"""[ { "PageSettings": {{pageSettings}}, "Templates": [] } ]""";

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(exception!.Message, Does.StartWith("SE-JSON-003").And.Contain(path));
    }

    [Test]
    public void FromJson_WithHeaderTooLong_ShouldThrowInvalidValue() {
        SpreadsheetManager.SetRenderer(() => new RecordingRenderer());
        string json = $$"""
            [ { "PageSettings": { "Header": { "Left": "{{new string('a', 254)}}" } }, "Templates": [] } ]
            """;

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(exception!.Message, Does.Contain("SE-JSON-003").And.Contain("PageSettings.Header"));
    }
}
