using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter.Tests.Templates.Json;

[TestFixture]
internal class JsonUnpairedSurrogateTests {
    private const string Emoji = "\uD83D\uDE00";

    [SetUp]
    public void SetUp() {
        SpreadsheetManager.SetRenderer(() => Substitute.For<ISpreadsheetRenderer>());
    }

    [TestCase("""{ "SheetName": "\ud800" }""", "SheetName")]
    [TestCase("""{ "DefaultRowHeight": "\ud800" }""", "DefaultRowHeight")]
    [TestCase("""{ "Password": "\ud800" }""", "Password")]
    [TestCase("""{ "FreezePanes": { "Row": "\ud800", "Column": 0 } }""", "FreezePanes.Row")]
    [TestCase("""{ "IsAutoFilterEnabled": "\ud800" }""", "IsAutoFilterEnabled")]
    [TestCase(
        """{ "PrintArea": { "Row": 0, "Column": "\ud800", "RowSpan": 1, "ColumnSpan": 1 } }""",
        "PrintArea.Column"
    )]
    [TestCase("""{ "ColumnWidths": { "0": "\ud800" } }""", "ColumnWidths.0")]
    [TestCase("""{ "ColumnWidths": [ { "Index": 0, "Width": "\udc00" } ] }""", "ColumnWidths[0].Width")]
    [TestCase("""{ "Metadata": { "a": "\ud800" } }""", "Metadata.a")]
    [TestCase("""{ "Metadata": { "a": [ { "b": "\udc00" } ] } }""", "Metadata.a[0].b")]
    [TestCase("""{ "Styles": { "a": { "Font": { "Name": "\ud800" } } } }""", "Styles.a.Font.Name")]
    [TestCase("""{ "PageSettings": { "PageOrientation": "\ud800" } }""", "PageSettings.PageOrientation")]
    [TestCase("""{ "PageSettings": { "PaperSize": "\ud800" } }""", "PageSettings.PaperSize")]
    [TestCase("""{ "PageSettings": { "FitToPagesWide": "\ud800" } }""", "PageSettings.FitToPagesWide")]
    [TestCase("""{ "PageSettings": { "TopMargin": "\ud800" } }""", "PageSettings.TopMargin")]
    [TestCase("""{ "PageSettings": { "Header": { "Left": "\ud800" } } }""", "PageSettings.Header.Left")]
    [TestCase(
        """{ "PageSettings": { "IsHorizontallyCentered": "\ud800" } }""",
        "PageSettings.IsHorizontallyCentered"
    )]
    [TestCase("""{ "Templates": [ { "Type": "\ud800" } ] }""", "Templates[0].Type")]
    public void FromJson_UnpairedSurrogateInSheetValue_ShouldThrowInvalidValue(string sheet, string path) {
        AssertInvalidValue($"[{sheet}]", $"$[0].{path}");
    }

    [TestCase("""{ "Value": "\ud800" }""", "Value")]
    [TestCase("""{ "Value": [ "a", "\udc00" ] }""", "Value[1]")]
    [TestCase("""{ "Value": { "a": { "b": "\ud800" } } }""", "Value.a.b")]
    [TestCase("""{ "Formula": "\ud800" }""", "Formula")]
    [TestCase("""{ "ColumnSpan": "\ud800" }""", "ColumnSpan")]
    [TestCase("""{ "RowSpan": "\ud800" }""", "RowSpan")]
    [TestCase("""{ "StyleName": "\ud800" }""", "StyleName")]
    [TestCase("""{ "Style": { "HorizontalAlignment": "\ud800" } }""", "Style.HorizontalAlignment")]
    [TestCase("""{ "Style": { "TopBorderStyle": "\ud800" } }""", "Style.TopBorderStyle")]
    [TestCase("""{ "Style": { "BorderColor": "\ud800" } }""", "Style.BorderColor")]
    [TestCase("""{ "Style": { "BorderColor": { "R": "\ud800", "G": 0, "B": 0 } } }""", "Style.BorderColor.R")]
    [TestCase("""{ "Style": { "WrapText": "\ud800" } }""", "Style.WrapText")]
    [TestCase("""{ "Style": { "BackgroundColor": "\ud800" } }""", "Style.BackgroundColor")]
    [TestCase("""{ "Style": { "DataFormat": "\ud800" } }""", "Style.DataFormat")]
    [TestCase("""{ "Style": { "Font": { "Name": "\ud800" } } }""", "Style.Font.Name")]
    [TestCase("""{ "Style": { "Font": { "Size": "\ud800" } } }""", "Style.Font.Size")]
    [TestCase("""{ "Style": { "Font": { "Color": "\ud800" } } }""", "Style.Font.Color")]
    [TestCase("""{ "Style": { "Font": { "Color": { "R": 0, "G": "\udc00", "B": 0 } } } }""", "Style.Font.Color.G")]
    [TestCase("""{ "Style": { "Font": { "Style": "\ud800" } } }""", "Style.Font.Style")]
    [TestCase("""{ "Style": { "Font": { "Style": [ "Italic", "\ud800" ] } } }""", "Style.Font.Style[1]")]
    [TestCase("""{ "Hyperlink": { "Url": "\ud800" } }""", "Hyperlink.Url")]
    [TestCase("""{ "Hyperlink": { "SheetName": "\ud800" } }""", "Hyperlink.SheetName")]
    [TestCase("""{ "DataValidation": { "ValidationType": "\ud800" } }""", "DataValidation.ValidationType")]
    [TestCase("""{ "DataValidation": { "Value1": "\ud800" } }""", "DataValidation.Value1")]
    [TestCase("""{ "DataValidation": { "ListItems": [ "\ud800" ] } }""", "DataValidation.ListItems[0]")]
    [TestCase("""{ "DataValidation": { "Formula": "\ud800" } }""", "DataValidation.Formula")]
    public void FromJson_UnpairedSurrogateInCellValue_ShouldThrowInvalidValue(string cell, string path) {
        AssertInvalidValue(WrapCell(cell), $"$[0].Templates[0].Rows[0].Cells[0].{path}");
    }

    [TestCase("RecordSet", """ "Records": [ { "a": "\ud800" } ] """, "Records[0].a")]
    [TestCase("DataTable", """ "Records": [ { "a": "\ud800" } ] """, "Records[0].a")]
    [TestCase("RecordSet", """ "Columns": [ { "HeaderText": "\ud800" } ] """, "Columns[0].HeaderText")]
    [TestCase("RecordSet", """ "Columns": [ { "FieldKey": "\ud800" } ] """, "Columns[0].FieldKey")]
    [TestCase("DataTable", """ "Columns": [ { "ColumnName": "\ud800" } ] """, "Columns[0].ColumnName")]
    public void FromJson_UnpairedSurrogateInRecordTemplate_ShouldThrowInvalidValue(
        string type, string body, string path
    ) {
        AssertInvalidValue(WrapTemplate(type, body), $"$[0].Templates[0].{path}");
    }

    [TestCase("""[ { "\ud800": 1 } ]""", "$[0]")]
    [TestCase("""[ { "Templates": [ { "\udc00": 1, "Type": "Grid" } ] } ]""", "$[0].Templates[0]")]
    [TestCase(
        """[ { "Templates": [ { "Type": "Grid", "Rows": [ { "Cells": [ { "\ud800": 1 } ] } ] } ] } ]""",
        "$[0].Templates[0].Rows[0].Cells[0]"
    )]
    [TestCase("""[ { "Styles": { "\ud800": {} } } ]""", "$[0].Styles")]
    [TestCase("""[ { "FreezePanes": { "\ud800": 1 } } ]""", "$[0].FreezePanes")]
    [TestCase("""[ { "RepeatHeaderRows": { "\ud800": 1 } } ]""", "$[0].RepeatHeaderRows")]
    [TestCase("""[ { "PrintArea": { "\ud800": 1 } } ]""", "$[0].PrintArea")]
    [TestCase("""[ { "ColumnWidths": [ { "\ud800": 1 } ] } ]""", "$[0].ColumnWidths[0]")]
    [TestCase("""[ { "PageSettings": { "\ud800": 1 } } ]""", "$[0].PageSettings")]
    [TestCase("""[ { "PageSettings": { "Header": { "\ud800": 1 } } } ]""", "$[0].PageSettings.Header")]
    [TestCase(
        """[ { "PageSettings": { "Header": { "Left": [ { "\ud800": 1 } ] } } } ]""",
        "$[0].PageSettings.Header.Left[0]"
    )]
    [TestCase("""[ { "ColumnWidths": { "\ud800": 10 } } ]""", "$[0].ColumnWidths")]
    [TestCase("""[ { "Metadata": { "\ud800": 1 } } ]""", "$[0].Metadata")]
    [TestCase(
        """[ { "Templates": [ { "Type": "RecordSet", "Records": [ { "\ud800": 1 } ] } ] } ]""",
        "$[0].Templates[0].Records[0]"
    )]
    [TestCase(
        """[ { "Templates": [ { "Type": "DataTable", "Records": [ { "\ud800": 1 } ] } ] } ]""",
        "$[0].Templates[0].Records[0]"
    )]
    public void FromJson_UnpairedSurrogateInPropertyName_ShouldThrowInvalidValue(string json, string ownerPath) {
        AssertInvalidValue(json, ownerPath);
    }

    [TestCase("""{ "Style": { "\ud800": 1 } }""", "Style")]
    [TestCase("""{ "Style": { "Font": { "\ud800": 1 } } }""", "Style.Font")]
    [TestCase("""{ "Style": { "Font": { "Color": { "\ud800": 1 } } } }""", "Style.Font.Color")]
    [TestCase("""{ "DataValidation": { "\ud800": 1 } }""", "DataValidation")]
    [TestCase("""{ "Hyperlink": { "\ud800": 1 } }""", "Hyperlink")]
    public void FromJson_UnpairedSurrogateInCellPropertyName_ShouldThrowInvalidValue(string cell, string ownerPath) {
        AssertInvalidValue(WrapCell(cell), $"$[0].Templates[0].Rows[0].Cells[0].{ownerPath}");
    }

    [TestCase("Grid", """ "Rows": [ { "\ud800": 1 } ] """, "Rows[0]")]
    [TestCase("RecordSet", """ "Columns": [ { "\ud800": 1 } ] """, "Columns[0]")]
    [TestCase("RecordSet", """ "Columns": [ { "Children": [ { "\ud800": 1 } ] } ] """, "Columns[0].Children[0]")]
    [TestCase("DataTable", """ "Columns": [ { "\ud800": 1 } ] """, "Columns[0]")]
    [TestCase("Merged", """ "Templates": [ { "\ud800": 1 } ] """, "Templates[0]")]
    public void FromJson_UnpairedSurrogateInTemplatePropertyName_ShouldThrowInvalidValue(
        string type, string body, string ownerPath
    ) {
        AssertInvalidValue(WrapTemplate(type, body), $"$[0].Templates[0].{ownerPath}");
    }

    [Test]
    public void FromJson_PairedSurrogatesInSheetNameAndCellValue_ShouldParse() {
        string json = WrapCell("""{ "Value": "\ud83d\ude00" }""", """ "SheetName": "\ud83d\ude00", """);

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sheet.SheetName, Is.EqualTo(Emoji));
            Assert.That(sheet.Templates.Single().GetLayout().Cells.Single().GetValue(), Is.EqualTo(Emoji));
        }
    }

    [TestCase("RecordSet", """{ "FieldKey": "\ud83d\ude00" }""")]
    [TestCase("DataTable", """{ "ColumnName": "\ud83d\ude00" }""")]
    public void FromJson_PairedSurrogatesInRecordNameAndValue_ShouldParse(string type, string column) {
        string json = WrapTemplate(type, $$"""
            "Columns": [ {{column}} ], "Records": [ { "\ud83d\ude00": "\ud83d\ude00" } ]
            """);

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        Assert.That(sheet.Templates.Single().GetLayout().Cells.Last().GetValue(), Is.EqualTo(Emoji));
    }

    [Test]
    public void FromJson_PairedSurrogatesInStyleName_ShouldParse() {
        string json = WrapCell(
            """{ "StyleName": "\ud83d\ude00" }""",
            """ "Styles": { "\ud83d\ude00": { "WrapText": true } }, """
        );

        SheetDefinition sheet = SpreadsheetDocument.FromJson(json).GetSheet(0);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sheet.Styles.Styles.Keys, Is.EquivalentTo([Emoji]));
            Assert.That(sheet.Templates.Single().GetLayout().Cells.Single().GetCellStyle().WrapText, Is.True);
        }
    }

    [Test]
    public void FromJson_NonNumericColumnSpan_ShouldThrowInvalidType() {
        string json = WrapCell("""{ "ColumnSpan": "abc" }""");

        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(
            exception!.Message,
            Does.StartWith($"{JsonDiagnosticCodes.InvalidType}: $[0].Templates[0].Rows[0].Cells[0].ColumnSpan")
        );
    }

    private static string WrapCell(string cell, string sheetProperties = "") {
        return $$"""
            [ { {{sheetProperties}} "Templates": [ { "Type": "Grid", "Rows": [ { "Cells": [ {{cell}} ] } ] } ] } ]
            """;
    }

    private static string WrapTemplate(string type, string body) {
        return $$"""[ { "Templates": [ { "Type": "{{type}}", {{body}} } ] } ]""";
    }

    private static void AssertInvalidValue(string json, string path) {
        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(exception!.Message, Does.StartWith($"{JsonDiagnosticCodes.InvalidValue}: {path} contains"));
    }
}
