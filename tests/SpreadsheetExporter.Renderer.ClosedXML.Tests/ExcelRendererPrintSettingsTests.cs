using System.IO.Compression;
using System.Xml.Linq;
using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter.Templates;
using CloudyWing.SpreadsheetExporter.Templates.Grid;
using CloudyWing.SpreadsheetExporter.Templates.RecordSet;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class ExcelRendererPrintSettingsTests {
    private static readonly XNamespace MainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Test]
    public void Render_FitToPagesWideIsOne_ShouldWriteFitToPageAndUnlimitedHeight() {
        byte[] bytes = Export(sheet => sheet.ConfigurePageSettings(x => x.FitToPagesWide = 1));

        XElement? pageSetUpPr = GetSheetPart(bytes).Root!.Element(MainNamespace + "sheetPr")?.Element(MainNamespace + "pageSetUpPr");
        XElement pageSetup = GetPageSetup(bytes);
        using XLWorkbook workbook = Load(bytes);
        IXLPageSetup pageSetupApi = workbook.Worksheet(1).PageSetup;

        using (Assert.EnterMultipleScope()) {
            Assert.That(pageSetUpPr?.Attribute("fitToPage")?.Value, Is.EqualTo("1"));
            Assert.That(pageSetup.Attribute("fitToHeight")?.Value, Is.EqualTo("0"));
            Assert.That(pageSetupApi.PagesWide, Is.EqualTo(1));
            Assert.That(pageSetupApi.PagesTall, Is.EqualTo(0));
        }
    }

    [Test]
    public void Render_FitToPagesWideIsTwo_ShouldWriteFitToWidth() {
        byte[] bytes = Export(sheet => sheet.ConfigurePageSettings(x => x.FitToPagesWide = 2));

        XElement pageSetup = GetPageSetup(bytes);
        using XLWorkbook workbook = Load(bytes);
        IXLPageSetup pageSetupApi = workbook.Worksheet(1).PageSetup;

        using (Assert.EnterMultipleScope()) {
            Assert.That(pageSetup.Attribute("fitToWidth")?.Value, Is.EqualTo("2"));
            Assert.That(pageSetup.Attribute("fitToHeight")?.Value, Is.EqualTo("0"));
            Assert.That(pageSetupApi.PagesWide, Is.EqualTo(2));
            Assert.That(pageSetupApi.PagesTall, Is.EqualTo(0));
        }
    }

    [Test]
    public void Render_FitToPagesWideWithLandscape_ShouldKeepOrientation() {
        byte[] bytes = Export(sheet => sheet.ConfigurePageSettings(x => {
            x.PageOrientation = PageOrientation.Landscape;
            x.FitToPagesWide = 1;
        }));

        XElement pageSetup = GetPageSetup(bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(pageSetup.Attribute("orientation")?.Value, Is.EqualTo("landscape"));
            Assert.That(pageSetup.Attribute("fitToHeight")?.Value, Is.EqualTo("0"));
        }
    }

    [Test]
    public void Render_FitToPagesWideNotSet_ShouldKeepDefaultScale() {
        byte[] bytes = Export(_ => { });

        XElement? pageSetUpPr = GetSheetPart(bytes).Root!.Element(MainNamespace + "sheetPr")?.Element(MainNamespace + "pageSetUpPr");
        XElement pageSetup = GetPageSetup(bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(pageSetUpPr?.Attribute("fitToPage"), Is.Null);
            Assert.That(pageSetup.Attribute("scale")?.Value, Is.EqualTo("100"));
            Assert.That(pageSetup.Attribute("fitToHeight"), Is.Null);
            Assert.That(pageSetup.Attribute("fitToWidth"), Is.Null);
        }
    }

    [Test]
    public void Render_FitToPagesWideFromJson_ShouldMatchCodeConfiguration() {
        SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());
        string json = """
            [
              {
                "SheetName": "Sheet1",
                "PageSettings": { "PageOrientation": "Landscape", "FitToPagesWide": 2 },
                "Templates": [ { "Type": "Grid", "Rows": [ { "Cells": [ { "Value": "Title" } ] } ] } ]
              }
            ]
            """;

        byte[] fromJson = SpreadsheetDocument.FromJson(json).Export();
        byte[] fromCode = Export(sheet => sheet.ConfigurePageSettings(x => {
            x.PageOrientation = PageOrientation.Landscape;
            x.FitToPagesWide = 2;
        }));

        using (Assert.EnterMultipleScope()) {
            Assert.That(GetPageSetup(fromJson).Attribute("fitToWidth")?.Value, Is.EqualTo("2"));
            Assert.That(GetPageSetupAttributes(fromJson), Is.EqualTo(GetPageSetupAttributes(fromCode)));
            Assert.That(GetFitToPage(fromJson), Is.EqualTo(GetFitToPage(fromCode)));
        }
    }

    [Test]
    public void Render_RepeatHeaderRowsInferredFromTable_ShouldWritePrintTitlesAfterTitleRows() {
        byte[] bytes = ExportDocument(document => {
            SheetDefinition sheet = document.CreateSheet("Sheet1");
            sheet.AddTemplate(CreateGrid(2)).AddTemplate(CreateTwoLevelRecordSet()).SetRepeatHeaderRowsEnabled();
        });

        XElement printTitles = GetPrintTitles(bytes).Single();
        using XLWorkbook workbook = Load(bytes);
        IXLPageSetup pageSetup = workbook.Worksheet(1).PageSetup;

        using (Assert.EnterMultipleScope()) {
            Assert.That(printTitles.Attribute("localSheetId")?.Value, Is.EqualTo("0"));
            Assert.That(printTitles.Value, Does.Match(@"^Sheet1!\$?3:\$?4$"));
            Assert.That(pageSetup.FirstRowToRepeatAtTop, Is.EqualTo(3));
            Assert.That(pageSetup.LastRowToRepeatAtTop, Is.EqualTo(4));
        }
    }

    [Test]
    public void Render_RepeatHeaderRowsSpecified_ShouldWriteSpecifiedRows() {
        byte[] bytes = ExportDocument(document => {
            SheetDefinition sheet = document.CreateSheet("Sheet1");
            sheet.AddTemplate(CreateGrid(2)).AddTemplate(CreateRecordSet()).SetRepeatHeaderRows(new RowRange(1, 2));
        });

        using XLWorkbook workbook = Load(bytes);
        IXLPageSetup pageSetup = workbook.Worksheet(1).PageSetup;

        using (Assert.EnterMultipleScope()) {
            Assert.That(GetPrintTitles(bytes), Has.Count.EqualTo(1));
            Assert.That(pageSetup.FirstRowToRepeatAtTop, Is.EqualTo(2));
            Assert.That(pageSetup.LastRowToRepeatAtTop, Is.EqualTo(3));
        }
    }

    [Test]
    public void Render_RepeatHeaderRowsOnSecondSheet_ShouldScopePrintTitlesToThatSheet() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("First").AddTemplate(CreateRecordSet());
            document.CreateSheet("Second").AddTemplate(CreateRecordSet()).SetRepeatHeaderRowsEnabled();
        });

        using XLWorkbook workbook = Load(bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(GetPrintTitles(bytes).Single().Attribute("localSheetId")?.Value, Is.EqualTo("1"));
            Assert.That(workbook.Worksheet("First").PageSetup.FirstRowToRepeatAtTop, Is.Zero);
            Assert.That(workbook.Worksheet("Second").PageSetup.FirstRowToRepeatAtTop, Is.EqualTo(1));
        }
    }

    [Test]
    public void Render_RepeatHeaderRowsNotEnabled_ShouldNotWritePrintTitles() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("Sheet1").AddTemplate(CreateRecordSet());
        });

        Assert.That(GetPrintTitles(bytes), Is.Empty);
    }

    [Test]
    public void Render_RepeatHeaderRowsEnabledWithoutTableInSheet_ShouldNotWritePrintTitles() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("Sheet1").AddTemplate(CreateGrid(1)).SetRepeatHeaderRowsEnabled();
        });

        Assert.That(GetPrintTitles(bytes), Is.Empty);
    }

    [Test]
    public void Render_RepeatHeaderRowsEnabledWithTableInsideMergedTemplate_ShouldNotWritePrintTitles() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("Sheet1")
                .AddTemplate(new MergedTemplate([CreateRecordSet()]))
                .SetRepeatHeaderRowsEnabled();
        });

        Assert.That(GetPrintTitles(bytes), Is.Empty);
    }

    [Test]
    public void Render_RepeatHeaderRowsEnabledWithRecordSetWithoutColumns_ShouldNotWritePrintTitles() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("Sheet1")
                .AddTemplate(new RecordSetTemplate<(int Id, string Name)>([(1, "A")]))
                .SetRepeatHeaderRowsEnabled();
        });

        Assert.That(GetPrintTitles(bytes), Is.Empty);
    }

    [TestCase(-1, 1)]
    [TestCase(0, 0)]
    public void Render_RepeatHeaderRowsInvalidRange_ShouldSkipPrintTitlesWithoutThrowing(int row, int rowSpan) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Sheet1").AddTemplate(CreateRecordSet()).SetRepeatHeaderRows(new RowRange(row, rowSpan));

        byte[]? bytes = null;
        Assert.DoesNotThrow(() => bytes = document.Export());

        Assert.That(GetPrintTitles(bytes!), Is.Empty);
    }

    [Test]
    public void Render_RepeatHeaderRowsFromJson_ShouldMatchCodeConfiguration() {
        SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());
        string json = """
            [
              {
                "SheetName": "Sheet1",
                "RepeatHeaderRows": { "Row": 1, "RowSpan": 2 },
                "Templates": [ { "Type": "Grid", "Rows": [ { "Cells": [ { "Value": "Title", "RowSpan": 3 } ] } ] } ]
              }
            ]
            """;

        byte[] fromJson = SpreadsheetDocument.FromJson(json).Export();
        byte[] fromCode = ExportDocument(document => {
            document.CreateSheet("Sheet1")
                .AddTemplate(CreateGrid(3))
                .SetRepeatHeaderRows(new RowRange(1, 2));
        });

        using (Assert.EnterMultipleScope()) {
            Assert.That(GetPrintTitles(fromJson).Single().Value, Does.Match(@"^Sheet1!\$?2:\$?3$"));
            Assert.That(GetPrintTitles(fromJson).Single().Value, Is.EqualTo(GetPrintTitles(fromCode).Single().Value));
        }
    }

    [Test]
    public void Render_TemplatesStartOnNewPage_ShouldWriteManualRowBreaksBeforeMarkedTemplates() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("Sheet1")
                .AddTemplate(CreateGrid(2))
                .AddTemplate(CreateGrid(5), true)
                .AddTemplate(CreateGrid(4), true);
        });

        XElement rowBreaks = GetRowBreaks(bytes)!;
        using XLWorkbook workbook = Load(bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(rowBreaks.Attribute("count")?.Value, Is.EqualTo("2"));
            Assert.That(rowBreaks.Attribute("manualBreakCount")?.Value, Is.EqualTo("2"));
            Assert.That(
                rowBreaks.Elements(MainNamespace + "brk").Select(x => x.Attribute("id")?.Value),
                Is.EqualTo(new[] { "2", "7" })
            );
            Assert.That(rowBreaks.Elements(MainNamespace + "brk").Select(x => x.Attribute("man")?.Value), Is.All.EqualTo("1"));
            Assert.That(workbook.Worksheet(1).PageSetup.RowBreaks, Is.EqualTo(new[] { 2, 7 }));
        }
    }

    [Test]
    public void Render_RecordSetsStartOnNewPage_ShouldBreakAtExpandedFirstRowOfEachRecordSet() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("Sheet1")
                .AddTemplate(CreateGrid(2))
                .AddTemplate(CreateRecordSet(), true)
                .AddTemplate(CreateRecordSet(), true);
        });

        using XLWorkbook workbook = Load(bytes);

        // 標題 Grid 2 列，每個 RecordSet 為 1 列標題加 2 列資料
        Assert.That(workbook.Worksheet(1).PageSetup.RowBreaks, Is.EqualTo(new[] { 2, 5 }));
    }

    [Test]
    public void Render_OnlyFirstTemplateStartsOnNewPage_ShouldNotWriteRowBreaks() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("Sheet1").AddTemplate(CreateGrid(2), true).AddTemplate(CreateGrid(2));
        });

        Assert.That(GetRowBreaks(bytes), Is.Null);
    }

    [Test]
    public void Render_NoTemplateStartsOnNewPage_ShouldNotWriteRowBreaks() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("Sheet1").AddTemplate(CreateGrid(2)).AddTemplate(CreateGrid(2));
        });

        Assert.That(GetRowBreaks(bytes), Is.Null);
    }

    [Test]
    public void Render_EmptyTemplateAtTheEndStartsOnNewPage_ShouldNotWriteRowBreaks() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("Sheet1").AddTemplate(CreateGrid(2)).AddTemplate(new GridTemplate(), true);
        });

        Assert.That(GetRowBreaks(bytes), Is.Null);
    }

    [Test]
    public void Render_AdjacentMarkedTemplatesOnSameRow_ShouldWriteSingleBreak() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("Sheet1")
                .AddTemplate(CreateGrid(2))
                .AddTemplate(new GridTemplate(), true)
                .AddTemplate(CreateGrid(2), true);
        });

        XElement rowBreaks = GetRowBreaks(bytes)!;

        using (Assert.EnterMultipleScope()) {
            Assert.That(rowBreaks.Attribute("count")?.Value, Is.EqualTo("1"));
            Assert.That(rowBreaks.Elements(MainNamespace + "brk"), Has.Exactly(1).Items);
        }
    }

    [Test]
    public void Render_ManyPageBreaksOverLimit_ShouldWriteAllBreaksWithoutThrowing() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        SheetDefinition sheet = document.CreateSheet("Sheet1");
        for (int i = 0; i < 1025; i++) {
            sheet.AddTemplate(CreateGrid(1), i > 0);
        }

        byte[]? bytes = null;
        Assert.DoesNotThrow(() => bytes = document.Export());

        Assert.That(GetRowBreaks(bytes!)!.Attribute("count")?.Value, Is.EqualTo("1024"));
    }

    [Test]
    public void Render_PageBreaksFromJson_ShouldMatchCodeConfiguration() {
        SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());
        string json = """
            [
              {
                "SheetName": "Sheet1",
                "Templates": [
                  { "Type": "Grid", "Rows": [ { "Cells": [ { "Value": "A", "RowSpan": 2 } ] } ] },
                  { "Type": "Grid", "StartsOnNewPage": true, "Rows": [ { "Cells": [ { "Value": "B", "RowSpan": 5 } ] } ] },
                  { "Type": "Grid", "StartsOnNewPage": true, "Rows": [ { "Cells": [ { "Value": "C", "RowSpan": 4 } ] } ] }
                ]
              }
            ]
            """;

        byte[] fromJson = SpreadsheetDocument.FromJson(json).Export();
        byte[] fromCode = ExportDocument(document => {
            document.CreateSheet("Sheet1")
                .AddTemplate(CreateGrid(2))
                .AddTemplate(CreateGrid(5), true)
                .AddTemplate(CreateGrid(4), true);
        });

        using (Assert.EnterMultipleScope()) {
            Assert.That(GetRowBreakIds(fromJson), Is.EqualTo(new[] { "2", "7" }));
            Assert.That(GetRowBreakIds(fromJson), Is.EqualTo(GetRowBreakIds(fromCode)));
        }
    }

    [Test]
    public void Render_PageBreaksWithFitToPagesWide_ShouldWriteBothSettings() {
        byte[] bytes = ExportDocument(document => {
            SheetDefinition sheet = document.CreateSheet("Sheet1");
            sheet.AddTemplate(CreateGrid(2)).AddTemplate(CreateGrid(2), true);
            sheet.ConfigurePageSettings(x => x.FitToPagesWide = 1);
        });

        using (Assert.EnterMultipleScope()) {
            Assert.That(GetRowBreakIds(bytes), Is.EqualTo(new[] { "2" }));
            Assert.That(GetFitToPage(bytes), Is.EqualTo("1"));
        }
    }

    [TestCase(0, 0, 3, 10, "$A$1:$C$10")]
    [TestCase(1, 1, 1, 1, "$B$2:$B$2")]
    [TestCase(16383, 1048575, 1, 1, "$XFD$1048576:$XFD$1048576")]
    [TestCase(0, 0, 4, 1048576, "$A$1:$D$1048576")]
    [TestCase(0, 0, 16384, 5, "$A$1:$XFD$5")]
    public void Render_PrintArea_ShouldWriteDefinedName(
        int column, int row, int columnSpan, int rowSpan, string expected
    ) {
        byte[] bytes = Export(sheet => sheet.SetPrintArea(new CellRange(column, row, columnSpan, rowSpan)));

        Assert.That(GetPrintAreas(bytes).Single().Value, Is.EqualTo($"Sheet1!{expected}"));
    }

    [Test]
    public void Render_PrintAreaNotSet_ShouldNotWriteDefinedName() {
        byte[] bytes = Export(_ => { });

        Assert.That(GetPrintAreas(bytes), Is.Empty);
    }

    [Test]
    public void Render_PrintAreaOnTwoSheets_ShouldScopeEachDefinedNameToItsSheet() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("First").AddTemplate(CreateGrid(2)).SetPrintArea(new CellRange(0, 0, 1, 1));
            document.CreateSheet("Second").AddTemplate(CreateGrid(2)).SetPrintArea(new CellRange(0, 0, 2, 2));
        });

        Assert.That(
            GetPrintAreas(bytes).Select(x => (x.Attribute("localSheetId")?.Value, x.Value)),
            Is.EquivalentTo(new[] { ("0", "First!$A$1:$A$1"), ("1", "Second!$A$1:$B$2") })
        );
    }

    [Test]
    public void Render_PrintAreaOnSheetNameWithSpaceAndApostrophe_ShouldEscapeSheetName() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("W B'S").AddTemplate(CreateGrid(2)).SetPrintArea(new CellRange(0, 0, 3, 10));
        });

        Assert.That(GetPrintAreas(bytes).Single().Value, Is.EqualTo("'W B''S'!$A$1:$C$10"));
    }

    [Test]
    public void Render_PrintAreaWithOtherPrintSettings_ShouldKeepEverySetting() {
        byte[] bytes = ExportDocument(document => {
            SheetDefinition sheet = document.CreateSheet("Sheet1");
            sheet.AddTemplate(CreateRecordSet()).AddTemplate(CreateGrid(2), true);
            sheet.SetRepeatHeaderRows(new RowRange(0, 1))
                .SetAutoFilterRange(new CellRange(0, 0, 2, 3))
                .SetPrintArea(new CellRange(0, 1, 2, 4))
                .ConfigurePageSettings(x => x.FitToPagesWide = 1);
        });

        using XLWorkbook workbook = Load(bytes);
        IXLWorksheet worksheet = workbook.Worksheet(1);

        using (Assert.EnterMultipleScope()) {
            Assert.That(GetPrintAreas(bytes).Single().Value, Is.EqualTo("Sheet1!$A$2:$B$5"));
            Assert.That(worksheet.PageSetup.FirstRowToRepeatAtTop, Is.EqualTo(1));
            Assert.That(worksheet.PageSetup.LastRowToRepeatAtTop, Is.EqualTo(1));
            Assert.That(worksheet.PageSetup.PagesWide, Is.EqualTo(1));
            Assert.That(worksheet.PageSetup.RowBreaks, Is.EqualTo(new[] { 3 }));
            Assert.That(worksheet.AutoFilter.Range.RangeAddress.ToString(), Is.EqualTo("A1:B3"));
        }
    }

    [TestCase(16383, 0, 2, 1)]
    [TestCase(0, 1048575, 1, 2)]
    [TestCase(-1, 0, 1, 1)]
    [TestCase(0, -1, 1, 1)]
    [TestCase(0, 0, 0, 1)]
    [TestCase(0, 0, 1, 0)]
    public void Render_PrintAreaInvalidRange_ShouldSkipPrintAreaAndKeepOtherSettings(
        int column, int row, int columnSpan, int rowSpan
    ) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Sheet1")
            .AddTemplate(CreateRecordSet())
            .SetRepeatHeaderRows(new RowRange(0, 1))
            .SetPrintArea(new CellRange(column, row, columnSpan, rowSpan));

        byte[]? bytes = null;
        Assert.DoesNotThrow(() => bytes = document.Export());

        using XLWorkbook workbook = Load(bytes!);

        using (Assert.EnterMultipleScope()) {
            Assert.That(GetPrintAreas(bytes!), Is.Empty);
            Assert.That(GetPrintTitles(bytes!), Has.Count.EqualTo(1));
            Assert.That(workbook.Worksheets, Has.Count.EqualTo(1));
        }
    }

    [Test]
    public void Render_PrintAreaFromJson_ShouldMatchCodeConfiguration() {
        SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());
        string json = """
            [
              {
                "SheetName": "Sheet1",
                "PrintArea": { "Row": 1, "Column": 0, "RowSpan": 3, "ColumnSpan": 2 },
                "Templates": [ { "Type": "Grid", "Rows": [ { "Cells": [ { "Value": "Title" } ] } ] } ]
              }
            ]
            """;

        byte[] fromJson = SpreadsheetDocument.FromJson(json).Export();
        byte[] fromCode = Export(sheet => sheet.SetPrintArea(new CellRange(0, 1, 2, 3)));

        using (Assert.EnterMultipleScope()) {
            Assert.That(GetPrintAreas(fromJson).Single().Value, Is.EqualTo("Sheet1!$A$2:$B$4"));
            Assert.That(GetPrintAreas(fromJson).Single().Value, Is.EqualTo(GetPrintAreas(fromCode).Single().Value));
        }
    }

    [Test]
    public void Export_PrintAreaWithAnchorHyperlink_ShouldWriteBoth() {
        byte[] bytes = ExportDocument(document => {
            document.CreateSheet("Main")
                .AddTemplate(new SingleCellTemplate(new Cell {
                    ValueGenerator = (_, _) => "go",
                    HyperlinkGenerator = (_, _) => new AnchorHyperlink("target")
                }))
                .SetPrintArea(new CellRange(0, 0, 1, 1));
            document.CreateSheet("Other")
                .AddTemplate(new SingleCellTemplate(new Cell { AnchorName = "target", ValueGenerator = (_, _) => "here" }));
        });

        using XLWorkbook workbook = Load(bytes);

        using (Assert.EnterMultipleScope()) {
            Assert.That(GetPrintAreas(bytes).Single().Value, Is.EqualTo("Main!$A$1:$A$1"));
            Assert.That(workbook.Worksheet("Main").Cell("A1").GetHyperlink().InternalAddress, Does.EndWith("!A1"));
        }
    }

    private static List<XElement> GetPrintAreas(byte[] bytes) {
        return [.. GetSheetPart(bytes, "xl/workbook.xml").Descendants(MainNamespace + "definedName")
            .Where(x => x.Attribute("name")?.Value == "_xlnm.Print_Area")];
    }

    private static XElement? GetRowBreaks(byte[] bytes) {
        return GetSheetPart(bytes).Root!.Element(MainNamespace + "rowBreaks");
    }

    private static string?[] GetRowBreakIds(byte[] bytes) {
        return [.. GetRowBreaks(bytes)?.Elements(MainNamespace + "brk").Select(x => x.Attribute("id")?.Value) ?? []];
    }

    private static byte[] ExportDocument(Action<SpreadsheetDocument> configure) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        configure(document);
        return document.Export();
    }

    private static GridTemplate CreateGrid(int rowCount) {
        return new GridTemplate().CreateCell("Title", columnSpan: 2, rowSpan: rowCount);
    }

    private static RecordSetTemplate<(int Id, string Name)> CreateRecordSet() {
        RecordSetTemplate<(int Id, string Name)> template = new([(1, "A"), (2, "B")]);
        template.Columns
            .Add("Id", x => x.Id)
            .Add("Name", x => x.Name);
        return template;
    }

    private static RecordSetTemplate<(int Id, string Name)> CreateTwoLevelRecordSet() {
        RecordSetTemplate<(int Id, string Name)> template = new([(1, "A"), (2, "B")]);
        template.Columns.Add("Group");
        template.Columns.GetLastColumn().ChildColumns
            .Add("Id", x => x.Id)
            .Add("Name", x => x.Name);
        return template;
    }

    private static List<XElement> GetPrintTitles(byte[] bytes) {
        return [.. GetSheetPart(bytes, "xl/workbook.xml").Descendants(MainNamespace + "definedName")
            .Where(x => x.Attribute("name")?.Value == "_xlnm.Print_Titles")];
    }

    private static byte[] Export(Action<SheetDefinition> configure) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        SheetDefinition sheet = document.CreateSheet("Sheet1");
        sheet.AddTemplate(new GridTemplate().CreateCell("Title"));
        configure(sheet);
        return document.Export();
    }

    private static XDocument GetSheetPart(byte[] bytes, string partName = "xl/worksheets/sheet1.xml") {
        using MemoryStream stream = new(bytes);
        using ZipArchive archive = new(stream, ZipArchiveMode.Read);
        ZipArchiveEntry entry = archive.GetEntry(partName)
            ?? throw new InvalidOperationException($"Part '{partName}' was not found in the workbook.");
        using Stream entryStream = entry.Open();
        return XDocument.Load(entryStream);
    }

    private static XElement GetPageSetup(byte[] bytes) {
        return GetSheetPart(bytes).Root!.Element(MainNamespace + "pageSetup")
            ?? throw new InvalidOperationException("The worksheet does not contain pageSetup.");
    }

    private static string[] GetPageSetupAttributes(byte[] bytes) {
        return [.. GetPageSetup(bytes).Attributes().Select(x => $"{x.Name.LocalName}={x.Value}").Order()];
    }

    private static string? GetFitToPage(byte[] bytes) {
        return GetSheetPart(bytes).Root!
            .Element(MainNamespace + "sheetPr")?
            .Element(MainNamespace + "pageSetUpPr")?
            .Attribute("fitToPage")?.Value;
    }

    private static XLWorkbook Load(byte[] bytes) {
        return new XLWorkbook(new MemoryStream(bytes));
    }

    [Test]
    public void Render_HeaderFooter_ShouldWriteFormatCodeAndDistances() {
        string header = "";
        byte[] bytes = Export(sheet => {
            sheet.PageSettings.Header.Left.AddText("A&B");
            sheet.PageSettings.Header.Right.AddPageNumber().AddText("-1");
            sheet.PageSettings.Footer.Center.AddPageNumber().AddText("/").AddTotalPages();
            header = sheet.PageSettings.Header.FormatCode;
        });

        XElement headerFooter = GetSheetPart(bytes).Root!.Element(MainNamespace + "headerFooter")!;
        using XLWorkbook workbook = Load(bytes);
        IXLMargins margins = workbook.Worksheet(1).PageSetup.Margins;

        using (Assert.EnterMultipleScope()) {
            Assert.That(headerFooter.Element(MainNamespace + "oddHeader")!.Value, Is.EqualTo(header));
            Assert.That(headerFooter.Element(MainNamespace + "oddHeader")!.Value, Is.EqualTo("&LA&&B&R&P&B&B-1"));
            Assert.That(headerFooter.Element(MainNamespace + "oddFooter")!.Value, Is.EqualTo("&C&P/&N"));
            Assert.That(headerFooter.Element(MainNamespace + "evenFooter")!.Value, Is.EqualTo("&C&P/&N"));
            Assert.That(margins.Header, Is.EqualTo(0.3));
            Assert.That(margins.Footer, Is.EqualTo(0.3));
        }
    }

    [Test]
    public void Render_HeaderWithMaximumLength_ShouldReadBackUnchanged() {
        string expected = "&L" + new string('a', 253);
        byte[] bytes = Export(sheet => sheet.PageSettings.Header.Left.AddText(new string('a', 253)));

        XElement headerFooter = GetSheetPart(bytes).Root!.Element(MainNamespace + "headerFooter")!;

        Assert.That(headerFooter.Element(MainNamespace + "oddHeader")!.Value, Is.EqualTo(expected));
    }

    [Test]
    public void Render_Margins_ShouldWriteValuesAndClampHeaderFooterDistance() {
        byte[] bytes = Export(sheet => {
            sheet.PageSettings.TopMargin = 0.1;
            sheet.PageSettings.BottomMargin = 0;
            sheet.PageSettings.LeftMargin = 1;
            sheet.PageSettings.RightMargin = 2;
            sheet.PageSettings.IsHorizontallyCentered = true;
            sheet.PageSettings.Header.Left.AddText("h");
            sheet.PageSettings.Footer.Left.AddText("f");
        });

        using XLWorkbook workbook = Load(bytes);
        IXLPageSetup pageSetup = workbook.Worksheet(1).PageSetup;

        using (Assert.EnterMultipleScope()) {
            Assert.That(
                (pageSetup.Margins.Top, pageSetup.Margins.Bottom, pageSetup.Margins.Left, pageSetup.Margins.Right),
                Is.EqualTo((0.1, 0d, 1d, 2d))
            );
            Assert.That((pageSetup.Margins.Header, pageSetup.Margins.Footer), Is.EqualTo((0.1, 0d)));
            Assert.That(pageSetup.CenterHorizontally, Is.True);
        }
    }

    [Test]
    public void Render_HeaderTooLongWithoutDocument_ShouldThrowInvalidOperationException() {
        SheetDefinition sheet = new SpreadsheetDocument(new ExcelRenderer()).CreateSheet();
        sheet.PageSettings.Header.Left.AddText(new string('a', 254));
        SheetLayout layout = new(sheet);

        Assert.That(() => new ExcelRenderer().Render([layout]), Throws.TypeOf<InvalidOperationException>());
    }

    private sealed class SingleCellTemplate(Cell cell) : ISheetTemplate {
        public int ColumnSpan => 1;

        public int RowSpan => 1;

        public TemplateLayout GetLayout() => new([cell], 1, new Dictionary<int, double?>());
    }
}
