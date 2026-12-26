using System.Text;
using System.Text.Json;
using CloudyWing.SpreadsheetExporter.Sample;
using Json.Schema;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class JsonSchemaValidationTests {
    private static readonly string RepositoryRoot = FindRepositoryRoot();
    private static readonly string SchemaPath = Path.Combine(
        RepositoryRoot,
        "docs",
        "schemas",
        "spreadsheet-exporter.schema.json"
    );
    private static readonly EvaluationOptions EvaluationOptions = new() {
        OutputFormat = OutputFormat.List
    };
    private static readonly Lazy<JsonSchema> Schema = new(LoadSchemaCore);

    [Test]
    public void SpreadsheetExporterSchema_SampleJsonTemplate_ShouldBeValid() {
        JsonSchema schema = LoadSchema();
        using JsonDocument template = JsonDocument.Parse(SampleWorkbookFactory.CreateJsonTemplate());

        EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

        Assert.That(results.IsValid, Is.True, CreateFailureMessage(results));
    }

    [Test]
    public void SpreadsheetExporterSchema_DocumentWorkbookJsonBlocks_ShouldBeValid() {
        JsonSchema schema = LoadSchema();
        string documentPath = Path.Combine(RepositoryRoot, "docs", "articles", "spreadsheet-document.md");
        IReadOnlyList<string> workbookJsonBlocks = ExtractJsonBlocks(File.ReadAllText(documentPath))
            .Where(IsWorkbookJson)
            .ToArray();

        Assert.That(workbookJsonBlocks, Has.Count.GreaterThanOrEqualTo(2));
        foreach (string json in workbookJsonBlocks) {
            using JsonDocument template = JsonDocument.Parse(json);
            EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

            Assert.That(results.IsValid, Is.True, CreateFailureMessage(results));
        }
    }

    [TestCase("""
        [
          {
            "FreezePanes": { "Row": 1 },
            "Templates": []
          }
        ]
        """)]
    [TestCase("""
        [
          {
            "Templates": [
              {
                "Type": "DataTable",
                "Columns": [
                  {}
                ]
              }
            ]
          }
        ]
        """)]
    [TestCase("""
        [
          {
            "Templates": [
              {
                "Type": "Grid",
                "Rows": [
                  {
                    "Cells": [
                      { "Value": "A", "Formula": "A1" }
                    ]
                  }
                ]
              }
            ]
          }
        ]
        """)]
    public void SpreadsheetExporterSchema_InvalidJsonTemplate_ShouldFail(string json) {
        JsonSchema schema = LoadSchema();
        using JsonDocument template = JsonDocument.Parse(json);

        EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

        Assert.That(results.IsValid, Is.False);
    }

    [TestCase("""[ { "PageSettings": { "FitToPagesWide": 1 }, "Templates": [] } ]""")]
    [TestCase("""[ { "PageSettings": { "FitToPagesWide": "2" }, "Templates": [] } ]""")]
    [TestCase("""[ { "PageSettings": { "FitToPagesWide": null }, "Templates": [] } ]""")]
    [TestCase("""[ { "PageSettings": { "TopMargin": 0, "BottomMargin": "1.5", "LeftMargin": null, "IsHorizontallyCentered": true }, "Templates": [] } ]""")]
    [TestCase("""[ { "PageSettings": { "Header": { "Left": "A", "Center": null }, "Footer": null }, "Templates": [] } ]""")]
    [TestCase("""[ { "PageSettings": { "Footer": { "Right": [ "p", { "Field": "PageNumber" }, { "Field": "totalpages" } ] } }, "Templates": [] } ]""")]
    [TestCase("""[ { "IsRepeatHeaderRowsEnabled": true, "Templates": [] } ]""")]
    [TestCase("""[ { "RepeatHeaderRows": { "Row": 0, "RowSpan": 2 }, "Templates": [] } ]""")]
    [TestCase("""[ { "RepeatHeaderRows": { "Row": "1", "RowSpan": "2" }, "Templates": [] } ]""")]
    [TestCase("""[ { "RepeatHeaderRows": null, "Templates": [] } ]""")]
    [TestCase("""[ { "PrintArea": { "Row": 0, "Column": 0, "RowSpan": 120, "ColumnSpan": 4 }, "Templates": [] } ]""")]
    [TestCase("""[ { "PrintArea": { "Row": "0", "Column": "0", "RowSpan": "2", "ColumnSpan": "4" }, "Templates": [] } ]""")]
    [TestCase("""[ { "PrintArea": null, "Templates": [] } ]""")]
    [TestCase("""[ { "Templates": [ { "Type": "Grid", "StartsOnNewPage": true, "Rows": [] } ] } ]""")]
    [TestCase("""[ { "Templates": [ { "Type": "Grid", "StartsOnNewPage": "false", "Rows": [] } ] } ]""")]
    [TestCase("""[ { "Templates": [ { "Type": "RecordSet", "StartsOnNewPage": true, "Columns": [], "Records": [] } ] } ]""")]
    [TestCase("""[ { "Templates": [ { "Type": "Grid", "StartsOnNewPage": null, "Rows": [] } ] } ]""")]
    [TestCase("""[ { "Templates": [ { "Type": "Merged", "StartsOnNewPage": true, "Templates": [] } ] } ]""")]
    [TestCase("""[ { "Templates": [ { "Type": "Merged", "Templates": [ { "Type": "Grid", "StartsOnNewPage": null, "Rows": [] } ] } ] } ]""")]
    public void SpreadsheetExporterSchema_PrintSettingsJson_ShouldBeValid(string json) {
        JsonSchema schema = LoadSchema();
        using JsonDocument template = JsonDocument.Parse(json);

        EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

        Assert.That(results.IsValid, Is.True, CreateFailureMessage(results));
    }

    [TestCase("""[ { "PageSettings": { "FitToPagesWide": "abc" }, "Templates": [] } ]""")]
    [TestCase("""[ { "PageSettings": { "FitToPagesWide": true }, "Templates": [] } ]""")]
    [TestCase("""[ { "PageSettings": { "TopMargin": -1 }, "Templates": [] } ]""")]
    [TestCase("""[ { "PageSettings": { "TopMargin": "-1" }, "Templates": [] } ]""")]
    [TestCase("""[ { "PageSettings": { "Header": "x" }, "Templates": [] } ]""")]
    [TestCase("""[ { "PageSettings": { "Header": { "Left": [ {} ] } }, "Templates": [] } ]""")]
    [TestCase("""[ { "PageSettings": { "Header": { "Left": [ { "Field": "Date" } ] } }, "Templates": [] } ]""")]
    [TestCase("""[ { "RepeatHeaderRows": { "Row": 0 }, "Templates": [] } ]""")]
    [TestCase("""[ { "RepeatHeaderRows": { "RowSpan": 1 }, "Templates": [] } ]""")]
    [TestCase("""[ { "RepeatHeaderRows": true, "Templates": [] } ]""")]
    [TestCase("""[ { "IsRepeatHeaderRowsEnabled": "yes", "Templates": [] } ]""")]
    [TestCase("""[ { "PrintArea": { "Column": 0, "RowSpan": 1, "ColumnSpan": 1 }, "Templates": [] } ]""")]
    [TestCase("""[ { "PrintArea": { "Row": 0, "RowSpan": 1, "ColumnSpan": 1 }, "Templates": [] } ]""")]
    [TestCase("""[ { "PrintArea": { "Row": 0, "Column": 0, "ColumnSpan": 1 }, "Templates": [] } ]""")]
    [TestCase("""[ { "PrintArea": { "Row": 0, "Column": 0, "RowSpan": 1 }, "Templates": [] } ]""")]
    [TestCase("""[ { "PrintArea": "A1:D2", "Templates": [] } ]""")]
    [TestCase("""[ { "PrintArea": [], "Templates": [] } ]""")]
    [TestCase("""[ { "Templates": [ { "Type": "Grid", "StartsOnNewPage": "x", "Rows": [] } ] } ]""")]
    [TestCase("""[ { "Templates": [ { "Type": "Grid", "StartsOnNewPage": 1, "Rows": [] } ] } ]""")]
    [TestCase("""[ { "Templates": [ { "Type": "Merged", "Templates": [ { "Type": "Grid", "StartsOnNewPage": true, "Rows": [] } ] } ] } ]""")]
    [TestCase("""[ { "Templates": [ { "Type": "Merged", "Templates": [ { "Type": "Grid", "StartsOnNewPage": false, "Rows": [] } ] } ] } ]""")]
    public void SpreadsheetExporterSchema_InvalidPrintSettingsJson_ShouldFail(string json) {
        JsonSchema schema = LoadSchema();
        using JsonDocument template = JsonDocument.Parse(json);

        EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

        Assert.That(results.IsValid, Is.False);
    }

    [TestCase("""[ { "Styles": { "a": { "TopBorderStyle": "Thin", "BottomBorderStyle": 2 } }, "Templates": [] } ]""")]
    [TestCase("""[ { "Styles": { "a": { "LeftBorderStyle": null, "RightBorderStyle": "None" } }, "Templates": [] } ]""")]
    [TestCase("""[ { "Styles": { "a": { "BorderColor": "#1F4E79" } }, "Templates": [] } ]""")]
    [TestCase("""[ { "Styles": { "a": { "BorderColor": { "R": 1, "G": 2, "B": 3 } } }, "Templates": [] } ]""")]
    public void SpreadsheetExporterSchema_BorderSideJson_ShouldBeValid(string json) {
        JsonSchema schema = LoadSchema();
        using JsonDocument template = JsonDocument.Parse(json);

        EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

        Assert.That(results.IsValid, Is.True, CreateFailureMessage(results));
    }

    [TestCase("""[ { "Styles": { "a": { "TopBorderStyle": true } }, "Templates": [] } ]""")]
    [TestCase("""[ { "Styles": { "a": { "BorderColor": 5 } }, "Templates": [] } ]""")]
    [TestCase("""[ { "Styles": { "a": { "BorderColor": { "R": 1 } } }, "Templates": [] } ]""")]
    public void SpreadsheetExporterSchema_InvalidBorderSideJson_ShouldFail(string json) {
        JsonSchema schema = LoadSchema();
        using JsonDocument template = JsonDocument.Parse(json);

        EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

        Assert.That(results.IsValid, Is.False);
    }

    [Test]
    public void SpreadsheetExporterSchema_CustomTemplateType_ShouldBeValid() {
        JsonSchema schema = LoadSchema();
        using JsonDocument template = JsonDocument.Parse("""
            [
              {
                "Templates": [
                  {
                    "Type": "ReportHeader",
                    "Title": "Q1 Sales Report",
                    "ColumnSpan": 4
                  }
                ]
              }
            ]
            """);

        EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

        Assert.That(results.IsValid, Is.True, CreateFailureMessage(results));
    }

    [Test]
    public void SpreadsheetExporterSchema_HyperlinkDefinitions_ShouldBeDeclaredForAllTemplates() {
        using JsonDocument schemaDocument = JsonDocument.Parse(File.ReadAllText(SchemaPath));
        JsonElement defs = schemaDocument.RootElement.GetProperty("$defs");

        using (Assert.EnterMultipleScope()) {
            Assert.That(defs.TryGetProperty("hyperlink", out _), Is.True);
            Assert.That(defs.TryGetProperty("hyperlinkOrNull", out _), Is.True);

            foreach (string name in new[] { "gridCell", "recordSetColumn", "dataTableColumn" }) {
                JsonElement property = defs.GetProperty(name).GetProperty("properties").GetProperty("Hyperlink");

                Assert.That(property.GetProperty("$ref").GetString(), Is.EqualTo("#/$defs/hyperlinkOrNull"), name);
            }
        }
    }

    [TestCase("""{ "Url": "https://a.com" }""")]
    [TestCase("""{ "Url": "HTTP://a.com/x?y=1", "Tooltip": "t" }""")]
    [TestCase("""{ "Url": "mailto:a@b.com" }""")]
    [TestCase("""{ "SheetName": "dbo.Orders" }""")]
    [TestCase("""{ "SheetName": "O'Brien", "Cell": "B2", "Tooltip": null }""")]
    [TestCase("""{ "SheetName": "Main", "Cell": "$A$1:C3" }""")]
    [TestCase("""{ "SheetName": "Main", "Cell": "A01" }""")]
    [TestCase("""{ "url": "https://a.com" }""")]
    [TestCase("""{ "URL": "https://a.com", "TOOLTIP": "t" }""")]
    [TestCase("""{ "sheetname": "dbo.Orders", "CELL": "B2" }""")]
    [TestCase("""{ "SHEETNAME": "dbo.Orders", "cell": "$A$1:C3", "tooltip": null }""")]
    [TestCase("null")]
    public void SpreadsheetExporterSchema_ValidHyperlink_ShouldBeValidForAllTemplates(string hyperlinkJson) {
        foreach (string json in CreateHyperlinkWorkbooks(hyperlinkJson)) {
            JsonSchema schema = LoadSchema();
            using JsonDocument template = JsonDocument.Parse(json);

            EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

            Assert.That(results.IsValid, Is.True, CreateFailureMessage(results));
        }
    }

    [TestCase("5")]
    [TestCase("""{ "Url": "javascript:alert(1)" }""")]
    [TestCase("""{ "Url": "ftp://a.com" }""")]
    [TestCase("""{ "Url": "https://a.com", "SheetName": "x" }""")]
    [TestCase("""{ "Url": "https://a.com", "Cell": "A1" }""")]
    [TestCase("{}")]
    [TestCase("""{ "Url": 1 }""")]
    [TestCase("""{ "SheetName": "x", "Cell": "A0" }""")]
    [TestCase("""{ "SheetName": "x", "Cell": "A1:B0" }""")]
    [TestCase("""{ "SheetName": "" }""")]
    [TestCase("""{ "Tooltip": "t" }""")]
    [TestCase("""{ "Url": "https://a.com", "sheetname": "x" }""")]
    [TestCase("""{ "url": "https://a.com", "SheetName": "x" }""")]
    [TestCase("""{ "url": "https://a.com", "cell": "B2" }""")]
    [TestCase("""{ "tooltip": "t" }""")]
    [TestCase("""{ "sheetname": "x", "url": "https://a.com" }""")]
    [TestCase("""{ "url": "javascript:alert(1)" }""")]
    [TestCase("""{ "URL": 1 }""")]
    [TestCase("""{ "sheetname": "x", "cell": "A0" }""")]
    [TestCase("""{ "sheetname": "" }""")]
    public void SpreadsheetExporterSchema_InvalidHyperlink_ShouldFailForAllTemplates(string hyperlinkJson) {
        foreach (string json in CreateHyperlinkWorkbooks(hyperlinkJson)) {
            JsonSchema schema = LoadSchema();
            using JsonDocument template = JsonDocument.Parse(json);

            EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

            Assert.That(results.IsValid, Is.False, json);
        }
    }

    [TestCase("hyperlink", """{ "Url": "https://a.com" }""")]
    [TestCase("HYPERLINK", """{ "url": "https://a.com", "Tooltip": "t" }""")]
    [TestCase("hyperlink", """{ "sheetname": "dbo.Orders", "CELL": "B2" }""")]
    [TestCase("hyperlink", "null")]
    public void SpreadsheetExporterSchema_ValidHyperlinkWithAnyCaseKey_ShouldBeValidForAllTemplates(
        string propertyName, string hyperlinkJson
    ) {
        foreach (string json in CreateHyperlinkWorkbooks(hyperlinkJson, propertyName)) {
            JsonSchema schema = LoadSchema();
            using JsonDocument template = JsonDocument.Parse(json);

            EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

            Assert.That(results.IsValid, Is.True, CreateFailureMessage(results));
        }
    }

    [TestCase("hyperlink", "5")]
    [TestCase("HYPERLINK", "5")]
    [TestCase("hyperlink", """{ "url": "javascript:alert(1)" }""")]
    [TestCase("hyperlink", """{ "Url": "https://a.com", "sheetname": "x" }""")]
    [TestCase("hyperlink", "{}")]
    public void SpreadsheetExporterSchema_InvalidHyperlinkWithAnyCaseKey_ShouldFailForAllTemplates(
        string propertyName, string hyperlinkJson
    ) {
        foreach (string json in CreateHyperlinkWorkbooks(hyperlinkJson, propertyName)) {
            JsonSchema schema = LoadSchema();
            using JsonDocument template = JsonDocument.Parse(json);

            EvaluationResults results = schema.Evaluate(template.RootElement, EvaluationOptions);

            Assert.That(results.IsValid, Is.False, json);
        }
    }

    private static IEnumerable<string> CreateHyperlinkWorkbooks(
        string hyperlinkJson, string propertyName = "Hyperlink"
    ) {
        yield return $$"""
            [ { "Templates": [ { "Type": "Grid", "Rows": [ { "Cells": [ { "Value": "A", "{{propertyName}}": {{hyperlinkJson}} } ] } ] } ] } ]
            """;
        yield return $$"""
            [ { "Templates": [ { "Type": "RecordSet", "Columns": [ { "HeaderText": "H", "FieldKey": "A", "{{propertyName}}": {{hyperlinkJson}} } ] } ] } ]
            """;
        yield return $$"""
            [ { "Templates": [ { "Type": "DataTable", "Columns": [ { "ColumnName": "A", "{{propertyName}}": {{hyperlinkJson}} } ] } ] } ]
            """;
    }

    private static JsonSchema LoadSchema() {
        return Schema.Value;
    }

    private static JsonSchema LoadSchemaCore() {
        using JsonDocument schemaDocument = JsonDocument.Parse(File.ReadAllText(SchemaPath));
        return JsonSchema.Build(schemaDocument.RootElement.Clone());
    }

    private static IReadOnlyList<string> ExtractJsonBlocks(string markdown) {
        List<string> blocks = [];
        StringBuilder? currentBlock = null;

        foreach (string line in markdown.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n')) {
            if (currentBlock is null) {
                if (line.Trim().Equals("```json", StringComparison.OrdinalIgnoreCase)) {
                    currentBlock = new StringBuilder();
                }

                continue;
            }

            if (line.Trim().Equals("```", StringComparison.Ordinal)) {
                blocks.Add(currentBlock.ToString());
                currentBlock = null;
                continue;
            }

            currentBlock.AppendLine(line);
        }

        return blocks.AsReadOnly();
    }

    private static bool IsWorkbookJson(string json) {
        using JsonDocument document = JsonDocument.Parse(json);
        return document.RootElement.ValueKind == JsonValueKind.Array;
    }

    private static string CreateFailureMessage(EvaluationResults results) {
        List<string> messages = [];
        CollectFailureMessages(results, messages);

        return messages.Count == 0
            ? "JSON Schema validation failed without detailed errors."
            : string.Join(Environment.NewLine, messages);
    }

    private static void CollectFailureMessages(EvaluationResults results, List<string> messages) {
        if (!results.IsValid && results.Errors is not null) {
            foreach (KeyValuePair<string, string> error in results.Errors) {
                messages.Add($"{results.InstanceLocation}: {error.Key} - {error.Value}");
            }
        }

        if (results.Details is null) {
            return;
        }

        foreach (EvaluationResults detail in results.Details) {
            CollectFailureMessages(detail, messages);
        }
    }

    private static string FindRepositoryRoot() {
        DirectoryInfo? directory = new(TestContext.CurrentContext.TestDirectory);
        while (directory is not null) {
            string solutionPath = Path.Combine(directory.FullName, "SpreadsheetExporter.slnx");
            if (File.Exists(solutionPath)) {
                return directory.FullName;
            }

            directory = directory.Parent;
        }

        throw new DirectoryNotFoundException("Cannot find SpreadsheetExporter.slnx from the test directory.");
    }
}
