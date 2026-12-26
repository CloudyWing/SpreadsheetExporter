using ClosedXML.Excel;
using CloudyWing.SpreadsheetExporter.Templates.Grid;
using CloudyWing.SpreadsheetExporter.Templates.RecordSet;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class ExcelRendererOutlineTests {
    private static readonly int[] Levels = [0, 1, 2, 2, 1, 0];

    [Test]
    public void Export_WithRecordOutlineLevels_ShouldWriteLevelsWithoutHidingRows() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        SheetDefinition sheet = document.CreateSheet("WBS");
        sheet.AddTemplate(new GridTemplate().CreateRow().CreateCell("title"));
        sheet.AddTemplate(CreateRecords(Levels));

        using XLWorkbook workbook = new(new MemoryStream(document.Export()));
        IXLWorksheet worksheet = workbook.Worksheet(1);

        using (Assert.EnterMultipleScope()) {
            for (int i = 0; i < Levels.Length; i++) {
                // 第 1 列是標題模板，第 2 列是欄位標題
                Assert.That(worksheet.Row(i + 3).OutlineLevel, Is.EqualTo(Levels[i]), $"record {i}");
                Assert.That(worksheet.Row(i + 3).IsHidden, Is.False, $"record {i}");
            }

            Assert.That(worksheet.Row(2).OutlineLevel, Is.Zero);
        }
    }

    [TestCase(OutlineSummaryPosition.Above, XLOutlineSummaryVLocation.Top)]
    [TestCase(OutlineSummaryPosition.Below, XLOutlineSummaryVLocation.Bottom)]
    public void Export_WithOutlineSummaryPosition_ShouldWriteSummaryLocation(
        OutlineSummaryPosition position, XLOutlineSummaryVLocation expected
    ) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("WBS").SetOutlineSummaryPosition(position).AddTemplate(CreateRecords(Levels));

        byte[] bytes = document.Export();

        using XLWorkbook workbook = new(new MemoryStream(bytes));
        string sheetXml = ReadSheetXml(bytes);
        using (Assert.EnterMultipleScope()) {
            Assert.That(workbook.Worksheet(1).Outline.SummaryVLocation, Is.EqualTo(expected));
            if (position == OutlineSummaryPosition.Above) {
                Assert.That(sheetXml, Does.Contain("summaryBelow=\"0\""));
            }
        }
    }

    [Test]
    public void Export_WithOutlineSelectorAndNoRecords_ShouldNotWriteOutlineLevel() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("WBS").AddTemplate(CreateRecords([]));

        string sheetXml = ReadSheetXml(document.Export());

        Assert.That(sheetXml, Does.Not.Contain("outlineLevel"));
    }

    private static RecordSetTemplate<Tuple<int>> CreateRecords(int[] levels) {
        RecordSetTemplate<Tuple<int>> records = new(levels.Select(x => Tuple.Create(x))) {
            RecordOutlineLevelSelector = x => x.Item1
        };
        records.Columns.Add("Level", x => x.Item1);
        return records;
    }

    private static string ReadSheetXml(byte[] bytes) {
        using System.IO.Compression.ZipArchive archive = new(new MemoryStream(bytes));
        using StreamReader reader = new(archive.GetEntry("xl/worksheets/sheet1.xml")!.Open());
        return reader.ReadToEnd();
    }
}
