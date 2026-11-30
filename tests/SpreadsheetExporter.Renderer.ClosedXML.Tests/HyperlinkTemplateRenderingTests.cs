using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter.Templates.DataTable;
using CloudyWing.SpreadsheetExporter.Templates.Grid;
using CloudyWing.SpreadsheetExporter.Templates.RecordSet;
using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class HyperlinkTemplateRenderingTests {
    [Test]
    public void Grid_ConfiguratorHyperlink_ShouldRoundTrip() {
        GridTemplate template = new();
        template.CreateRow()
            .CreateCell(cell => {
                cell.ValueGenerator = (_, _) => "回到清單";
                cell.HyperlinkGenerator = (_, _) => new WorkbookHyperlink("清單");
            });

        using XLWorkbook workbook = Export(template, "清單");
        IXLCell actual = workbook.Worksheet("Main").Cell("A1");

        using (Assert.EnterMultipleScope()) {
            Assert.That(actual.GetString(), Is.EqualTo("回到清單"));
            Assert.That(actual.GetHyperlink().IsExternal, Is.False);
            Assert.That(actual.GetHyperlink().InternalAddress, Is.EqualTo("'清單'!A1"));
        }
    }

    [Test]
    public void Grid_HyperlinkWithColumnSpan_ShouldMergeAndKeepLinkOnTopLeft() {
        GridTemplate template = new();
        template.CreateRow()
            .CreateCell("first")
            .CreateCell(cell => {
                cell.ValueGenerator = (_, _) => "merged";
                cell.HyperlinkGenerator = (_, _) => new ExternalHyperlink("https://example.com", "開啟");
            }, columnSpan: 2);

        using XLWorkbook workbook = Export(template);
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("B1").MergedRange().RangeAddress.ToString(), Is.EqualTo("B1:C1"));
            Assert.That(worksheet.Cell("B1").GetHyperlink().ExternalAddress.AbsoluteUri, Is.EqualTo("https://example.com/"));
            Assert.That(worksheet.Cell("B1").GetHyperlink().Tooltip, Is.EqualTo("開啟"));
            Assert.That(worksheet.Cell("A1").HasHyperlink, Is.False);
            Assert.That(worksheet.Cell("C1").HasHyperlink, Is.False);
        }
    }

    [Test]
    public void Grid_FormulaWithHyperlink_ShouldKeepBoth() {
        GridTemplate template = new();
        template.CreateRow()
            .CreateCell(cell => {
                cell.FormulaGenerator = (_, _) => "1+1";
                cell.HyperlinkGenerator = (_, _) => new WorkbookHyperlink("Main", "B2");
            });

        using XLWorkbook workbook = Export(template);
        IXLCell actual = workbook.Worksheet("Main").Cell("A1");

        using (Assert.EnterMultipleScope()) {
            Assert.That(actual.FormulaA1, Is.EqualTo("1+1"));
            Assert.That(actual.GetHyperlink().InternalAddress, Is.EqualTo("'Main'!B2"));
        }
    }

    [Test]
    public void Grid_MultipleTemplates_ShouldWriteLinkAtShiftedRow() {
        GridTemplate first = new();
        first.CreateRow().CreateCell("title");
        GridTemplate second = new();
        second.CreateRow().CreateCell(cell => {
            cell.ValueGenerator = (_, _) => "link";
            cell.HyperlinkGenerator = (_, _) => new ExternalHyperlink("https://example.com/b");
        });

        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Main").AddTemplates(first, second);
        using XLWorkbook workbook = Load(document.Export());
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("A1").HasHyperlink, Is.False);
            Assert.That(worksheet.Cell("A2").GetHyperlink().ExternalAddress.AbsoluteUri, Is.EqualTo("https://example.com/b"));
        }
    }

    [Test]
    public void RecordSet_UseHyperlink_ShouldWriteDifferentTargetPerRecord() {
        RecordSetTemplate<SheetRecord> template = new([
            new SheetRecord("dbo.Orders", "orders"),
            new SheetRecord("my sheet", "sheet"),
            new SheetRecord("O'Brien", "brien")
        ]);
        template.Columns.Add("Name", x => x.Label, configureGenerators: x => x.UseHyperlink(
            context => new WorkbookHyperlink(context.Record.SheetName)
        ));

        using XLWorkbook workbook = Export(template, "dbo.Orders", "my sheet", "O'Brien");
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("A1").HasHyperlink, Is.False);
            Assert.That(worksheet.Cell("A2").GetString(), Is.EqualTo("orders"));
            Assert.That(worksheet.Cell("A2").GetHyperlink().InternalAddress, Is.EqualTo("'dbo.Orders'!A1"));
            Assert.That(worksheet.Cell("A3").GetHyperlink().InternalAddress, Is.EqualTo("'my sheet'!A1"));
            Assert.That(worksheet.Cell("A4").GetHyperlink().InternalAddress, Is.EqualTo("'O''Brien'!A1"));
        }
    }

    [Test]
    public void RecordSet_GeneratorReturningNull_ShouldOnlyLinkOtherRows() {
        RecordSetTemplate<SheetRecord> template = new([
            new SheetRecord("dbo.Orders", "orders"),
            new SheetRecord("", "none")
        ]);
        template.Columns.Add("Link", configureGenerators: x => {
            x.UseValue(context => context.Record.Label);
            x.UseHyperlink(context => context.Record.SheetName.Length == 0
                ? null
                : new ExternalHyperlink("https://example.com/" + context.Record.Label, "開啟"));
        });

        using XLWorkbook workbook = Export(template);
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("A2").GetHyperlink().ExternalAddress.AbsoluteUri, Is.EqualTo("https://example.com/orders"));
            Assert.That(worksheet.Cell("A2").GetHyperlink().Tooltip, Is.EqualTo("開啟"));
            Assert.That(worksheet.Cell("A3").HasHyperlink, Is.False);
        }
    }

    [Test]
    public void DataTable_FieldHyperlinkGenerator_ShouldWriteTargetFromOtherColumn() {
        System.Data.DataTable table = new();
        table.Columns.Add("Name", typeof(string));
        table.Columns.Add("Sheet", typeof(string));
        table.Rows.Add("orders", "dbo.Orders");
        table.Rows.Add("sheet", "my sheet");
        table.Rows.Add("brien", "O'Brien");

        DataTableTemplate template = new(table);
        template.Columns[0].FieldHyperlinkGenerator = context => new WorkbookHyperlink((string)context.DataRow["Sheet"]);

        using XLWorkbook workbook = Export(template, "dbo.Orders", "my sheet", "O'Brien");
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("A1").HasHyperlink, Is.False);
            Assert.That(worksheet.Cell("A2").GetHyperlink().InternalAddress, Is.EqualTo("'dbo.Orders'!A1"));
            Assert.That(worksheet.Cell("A3").GetHyperlink().InternalAddress, Is.EqualTo("'my sheet'!A1"));
            Assert.That(worksheet.Cell("A4").GetHyperlink().InternalAddress, Is.EqualTo("'O''Brien'!A1"));
            Assert.That(worksheet.Cell("B2").HasHyperlink, Is.False);
        }
    }

    [Test]
    public void DataTable_FieldHyperlinkGeneratorUsingValue_ShouldWriteExternalLinkWithTooltip() {
        System.Data.DataTable table = new();
        table.Columns.Add("Url", typeof(string));
        table.Rows.Add("https://example.com/a");
        table.Rows.Add(DBNull.Value);

        DataTableTemplate template = new(table);
        template.Columns[0].FieldHyperlinkGenerator = context => context.Value is string url
            ? new ExternalHyperlink(url, "開啟網站")
            : null;

        using XLWorkbook workbook = Export(template);
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            Assert.That(worksheet.Cell("A2").GetHyperlink().ExternalAddress.AbsoluteUri, Is.EqualTo("https://example.com/a"));
            Assert.That(worksheet.Cell("A2").GetHyperlink().Tooltip, Is.EqualTo("開啟網站"));
            Assert.That(worksheet.Cell("A3").HasHyperlink, Is.False);
        }
    }

    [Test]
    public void Json_AllTemplateTypes_ShouldRoundTripHyperlinks() {
        SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());
        string json = """
            [
              {
                "SheetName": "Main",
                "Templates": [
                  {
                    "Type": "Grid",
                    "Rows": [ { "Cells": [
                      { "Value": "to orders", "Hyperlink": { "SheetName": "dbo.Orders", "Cell": "B2", "Tooltip": "前往明細" } },
                      { "Value": "web", "Hyperlink": { "Url": "https://example.com/a?b=1" } },
                      { "Value": "plain", "Hyperlink": null }
                    ] } ]
                  },
                  {
                    "Type": "RecordSet",
                    "Columns": [ { "HeaderText": "Name", "FieldKey": "Name", "Hyperlink": { "SheetName": "my sheet" } } ],
                    "Records": [ { "Name": "r1" }, { "Name": "r2" } ]
                  },
                  {
                    "Type": "DataTable",
                    "Columns": [ { "ColumnName": "Name", "Hyperlink": { "Url": "mailto:a@b.com", "Tooltip": "寄信" } } ],
                    "Records": [ { "Name": "d1" } ]
                  }
                ]
              },
              { "SheetName": "dbo.Orders", "Templates": [] },
              { "SheetName": "my sheet", "Templates": [] }
            ]
            """;

        SpreadsheetDocument document = SpreadsheetDocument.FromJson(json);
        using XLWorkbook workbook = Load(document.Export());
        IXLWorksheet worksheet = workbook.Worksheet("Main");

        using (Assert.EnterMultipleScope()) {
            Assert.That(document.GetLayoutDiagnostics(), Is.Empty);
            Assert.That(worksheet.Cell("A1").GetHyperlink().InternalAddress, Is.EqualTo("'dbo.Orders'!B2"));
            Assert.That(worksheet.Cell("A1").GetHyperlink().Tooltip, Is.EqualTo("前往明細"));
            Assert.That(worksheet.Cell("B1").GetHyperlink().ExternalAddress.AbsoluteUri, Is.EqualTo("https://example.com/a?b=1"));
            Assert.That(worksheet.Cell("C1").HasHyperlink, Is.False);
            Assert.That(worksheet.Cell("A2").HasHyperlink, Is.False);
            Assert.That(worksheet.Cell("A3").GetHyperlink().InternalAddress, Is.EqualTo("'my sheet'!A1"));
            Assert.That(worksheet.Cell("A4").GetHyperlink().InternalAddress, Is.EqualTo("'my sheet'!A1"));
            Assert.That(worksheet.Cell("A5").HasHyperlink, Is.False);
            Assert.That(worksheet.Cell("A6").GetHyperlink().ExternalAddress.OriginalString, Is.EqualTo("mailto:a@b.com"));
            Assert.That(worksheet.Cell("A6").GetHyperlink().Tooltip, Is.EqualTo("寄信"));
        }
    }

    private sealed record SheetRecord(string SheetName, string Label);

    private static XLWorkbook Export(ISheetTemplate template, params string[] otherSheetNames) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Main").AddTemplate(template);

        foreach (string name in otherSheetNames) {
            document.CreateSheet(name);
        }

        return Load(document.Export());
    }

    private static XLWorkbook Load(byte[] bytes) {
        return new XLWorkbook(new MemoryStream(bytes));
    }
}
