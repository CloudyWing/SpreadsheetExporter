using System.Drawing;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using CloudyWing.SpreadsheetExporter.Sample;
using CloudyWing.SpreadsheetExporter.Templates;
using CloudyWing.SpreadsheetExporter.Templates.Grid;
using CloudyWing.SpreadsheetExporter.Templates.RecordSet;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

/// <summary>
/// 比對沒有使用新功能的文件輸出與基準檔，確認每個 part 都沒有改變。
/// </summary>
[TestFixture]
[NonParallelizable]
internal sealed class OutputBaselineTests {
    private const string UpdateEnvironmentVariable = "SPREADSHEET_EXPORTER_UPDATE_BASELINE";
    private const string CorePropertiesPartName = "core-properties.psmdcp";

    private static readonly DateTimeOffset FixedGeneratedAt = new(2026, 5, 14, 10, 30, 0, TimeSpan.FromHours(8));
    private static readonly Regex RandomRelationshipIdPattern = new("^R[0-9a-f]{16}$", RegexOptions.CultureInvariant);

    [SetUp]
    public void SetUp() {
        SpreadsheetManager.DefaultCellStyles = null;
        SpreadsheetManager.SetRenderer(static () => new ExcelRenderer());
    }

    [TestCase("borders-single")]
    [TestCase("borders-merged")]
    [TestCase("record-set")]
    [TestCase("merged-template")]
    [TestCase("page-settings")]
    [TestCase("protection")]
    [TestCase("default-font")]
    [TestCase("evaluate-formulas")]
    [TestCase("json")]
    [TestCase("sample-fluent")]
    [TestCase("sample-json")]
    public void Export_DocumentWithoutNewFeatures_MatchesBaseline(string caseName) {
        SpreadsheetDocument document = CreateDocument(caseName);

        string actual = Normalize(document.Export());

        string path = GetBaselinePath(caseName + ".txt");
        if (ShouldUpdateBaseline()) {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, actual, new UTF8Encoding(false));
        }

        Assert.That(File.Exists(path), Is.True, $"Baseline file does not exist: {path}");
        string expected = File.ReadAllText(path).Replace("\r\n", "\n", StringComparison.Ordinal);
        Assert.That(actual, Is.EqualTo(expected));
    }

    private static SpreadsheetDocument CreateDocument(string caseName) {
        return caseName switch {
            "borders-single" => CreateBordersDocument(1, 1),
            "borders-merged" => CreateBordersDocument(3, 2),
            "record-set" => CreateRecordSetDocument(),
            "merged-template" => CreateMergedTemplateDocument(),
            "page-settings" => CreatePageSettingsDocument(),
            "protection" => CreateProtectionDocument(),
            "default-font" => CreateDefaultFontDocument(),
            "evaluate-formulas" => CreateEvaluateFormulasDocument(),
            "json" => SpreadsheetDocument.FromJson(CreateJson()),
            "sample-fluent" => SampleWorkbookFactory.CreateFluentDocument(FixedGeneratedAt),
            "sample-json" => SampleWorkbookFactory.CreateJsonDocument(),
            _ => throw new ArgumentOutOfRangeException(nameof(caseName), caseName, "Unknown baseline case.")
        };
    }

    private static SpreadsheetDocument CreateBordersDocument(int columnSpan, int rowSpan) {
        List<CellStyle> styles = [
            new CellStyle(),
            new CellStyle(HasBorder: true)
        ];
        BorderLineStyle[] lineStyles = [
            BorderLineStyle.Thin,
            BorderLineStyle.Medium,
            BorderLineStyle.Thick,
            BorderLineStyle.Dashed,
            BorderLineStyle.Dotted,
            BorderLineStyle.Double
        ];
        styles.AddRange(lineStyles.Select(x => new CellStyle { BorderStyle = x }));
        styles.AddRange(lineStyles.Select(x => new CellStyle(HasBorder: true) { BorderStyle = x }));

        GridTemplate template = new();
        foreach (CellStyle style in styles) {
            // 樣式之間留一列與一欄空白，避免相鄰儲存格共用框線而互相影響
            template
                .CreateRow()
                .CreateCell("x", columnSpan, rowSpan, style)
                .CreateRow();
        }

        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Borders").AddTemplate(template);
        return document;
    }

    private static SpreadsheetDocument CreateRecordSetDocument() {
        BaselineRecord[] records = [
            new BaselineRecord(1, "Alpha", 120.5m, "North"),
            new BaselineRecord(2, "Beta", 80m, "South"),
            new BaselineRecord(3, "Gamma", 42.25m, "East")
        ];
        RecordSetTemplate<BaselineRecord> template = new(records) {
            HeaderHeight = 22,
            RecordHeight = 18
        };
        template.Columns
            .Add("Order")
            .GetLastColumn().ChildColumns
                .Add("Id", static x => x.Id, 8)
                .Add(
                    "Name",
                    static x => x.Name,
                    configureGenerators: static cfg => cfg.UseHyperlink(
                        ctx => new ExternalHyperlink($"https://example.com/orders/{ctx.Record.Id}", "open")
                    )
                )
                .Parent
            .Add("Money")
            .GetLastColumn().ChildColumns
                .Add("Amount", static x => x.Amount, 16)
                .Add(
                    "Tax",
                    configureGenerators: static cfg => cfg.UseFormula(ctx => $"C{ctx.RowIndex + 1}*0.05")
                )
                .Parent
            .Add(
                "Region",
                static x => x.Region,
                configureGenerators: static cfg => {
                    cfg.UseDataValidation(_ => new DataValidation {
                        ValidationType = DataValidationType.List,
                        ListItems = ["North", "South", "East", "West"]
                    });
                    cfg.UseHyperlink(ctx => new WorkbookHyperlink("Target", $"A{ctx.Record.Id}"));
                }
            );

        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Orders")
            .SetColumnWidth(1, 24)
            .SetColumnWidth(3, Constants.HiddenColumn)
            .SetFreezePanes(1, 2)
            .SetAutoFilterEnabled()
            .AddTemplate(template);
        document.CreateSheet("Target").AddTemplate(new GridTemplate().CreateRow().CreateCell("target"));
        return document;
    }

    private static SpreadsheetDocument CreateMergedTemplateDocument() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Merged").AddTemplate(new MergedTemplate(CreateHeader(), CreateDetail(), CreateFooter()));
        document.CreateSheet("Stacked")
            .AddTemplate(CreateHeader())
            .AddTemplate(CreateDetail())
            .AddTemplate(CreateFooter());
        return document;

        static GridTemplate CreateHeader() {
            return new GridTemplate()
                .CreateRow(30)
                .CreateCell("Report", 2, cellStyle: new CellStyle(HasBorder: true))
                .CreateRow()
                .CreateCell("Department")
                .CreateCell("Sales");
        }

        static RecordSetTemplate<BaselineRecord> CreateDetail() {
            RecordSetTemplate<BaselineRecord> template = new([
                new BaselineRecord(1, "Alpha", 10m, "North"),
                new BaselineRecord(2, "Beta", 20m, "South")
            ]) {
                RecordHeight = 20
            };
            template.Columns
                .Add("Name", static x => x.Name)
                .Add("Amount", static x => x.Amount);
            return template;
        }

        static GridTemplate CreateFooter() {
            return new GridTemplate()
                .CreateRow()
                .CreateCell("Signature", cellStyle: new CellStyle { BorderStyle = BorderLineStyle.Medium })
                .CreateRow(24)
                .CreateCell("End", 2);
        }
    }

    private static SpreadsheetDocument CreatePageSettingsDocument() {
        RecordSetTemplate<BaselineRecord> template = new([new BaselineRecord(1, "Alpha", 10m, "North")]);
        template.Columns
            .Add("Name", static x => x.Name)
            .Add("Amount", static x => x.Amount);

        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Print")
            .ConfigurePageSettings(x => {
                x.PageOrientation = PageOrientation.Landscape;
                x.PaperSize = PaperSize.A3;
                x.FitToPagesWide = 1;
            })
            .SetRepeatHeaderRowsEnabled()
            .AddTemplate(template)
            .AddTemplate(new GridTemplate().CreateRow().CreateCell("second page"), startsOnNewPage: true);
        return document;
    }

    private static SpreadsheetDocument CreateProtectionDocument() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.CreateSheet("Protected")
            .SetPassword("baseline-password")
            .AddTemplate(new GridTemplate()
                .CreateRow()
                .CreateCell("locked", cellStyle: new CellStyle(IsLocked: true))
                .CreateCell("unlocked", cellStyle: new CellStyle(IsLocked: false)));
        return document;
    }

    private static SpreadsheetDocument CreateDefaultFontDocument() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.SetDefaultFont(new CellFont("Arial", 12));
        document.CreateSheet("Font")
            .SetColumnWidth(0, 20)
            .AddTemplate(new GridTemplate()
                .CreateRow()
                .CreateCell("default")
                .CreateCell("explicit", cellStyle: new CellStyle(Font: new CellFont("Calibri", 11)))
                .CreateRow()
                .CreateCell("colored", cellStyle: new CellStyle(Font: new CellFont(Color: Color.Red))));
        return document;
    }

    private static SpreadsheetDocument CreateEvaluateFormulasDocument() {
        SpreadsheetDocument document = new(new ExcelRenderer(new ExcelRendererOptions { EvaluateFormulas = true }));
        document.CreateSheet("Formulas")
            .AddTemplate(new GridTemplate()
                .CreateRow()
                .CreateCell(1)
                .CreateCell(2)
                .CreateRow()
                .CreateCell(cell => cell.FormulaGenerator = static (_, _) => "SUM(A1:B1)"));
        return document;
    }

    private static string CreateJson() => """
        [
          {
            "SheetName": "Json",
            "Styles": {
              "boxed": { "HasBorder": true, "BorderStyle": "Dashed", "BackgroundColor": "#DDEBF7" }
            },
            "PageSettings": { "PageOrientation": "Landscape", "PaperSize": "A4", "FitToPagesWide": 2 },
            "Templates": [
              {
                "Type": "Grid",
                "Rows": [
                  {
                    "Height": 24,
                    "Cells": [
                      { "Value": "named", "StyleName": "boxed" },
                      { "Value": "inline", "Style": { "BorderStyle": "Double" } },
                      { "Value": 12.5, "StyleName": "boxed", "Style": { "BorderStyle": "Thick" } }
                    ]
                  }
                ]
              }
            ]
          }
        ]
        """;

    private static string Normalize(byte[] bytes) {
        using MemoryStream stream = new(bytes);
        using ZipArchive archive = new(stream, ZipArchiveMode.Read);

        SortedDictionary<string, string> parts = new(StringComparer.Ordinal);
        foreach (ZipArchiveEntry entry in archive.Entries) {
            string name = NormalizePartName(entry.FullName);
            using Stream content = entry.Open();
            XDocument document = XDocument.Load(content);
            NormalizeVolatileValues(name, document);
            parts.Add(name, Serialize(document));
        }

        StringBuilder builder = new();
        foreach (KeyValuePair<string, string> part in parts) {
            builder.Append("=== ").Append(part.Key).Append('\n');
            builder.Append(part.Value).Append('\n');
        }

        return builder.ToString();
    }

    private static string NormalizePartName(string name) {
        return name.StartsWith("package/services/metadata/core-properties/", StringComparison.Ordinal)
            && name.EndsWith(".psmdcp", StringComparison.Ordinal)
                ? "package/services/metadata/core-properties/" + CorePropertiesPartName
                : name;
    }

    private static void NormalizeVolatileValues(string partName, XDocument document) {
        if (partName.EndsWith(CorePropertiesPartName, StringComparison.Ordinal)) {
            XNamespace dcterms = "http://purl.org/dc/terms/";
            foreach (XElement element in document.Descendants()
                .Where(x => x.Name == dcterms + "created" || x.Name == dcterms + "modified")) {
                element.Value = "<timestamp>";
            }
        }

        if (partName.EndsWith(".rels", StringComparison.Ordinal)) {
            foreach (XElement relationship in document.Descendants().Where(x => x.Name.LocalName == "Relationship")) {
                XAttribute? id = relationship.Attribute("Id");
                if (id is not null && RandomRelationshipIdPattern.IsMatch(id.Value)) {
                    id.Value = "<rid>";
                }

                XAttribute? target = relationship.Attribute("Target");
                if (target is not null && target.Value.EndsWith(".psmdcp", StringComparison.Ordinal)) {
                    target.Value = target.Value[..(target.Value.LastIndexOf('/') + 1)] + CorePropertiesPartName;
                }
            }
        }

        XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        foreach (XElement protection in document.Descendants(spreadsheet + "sheetProtection")) {
            foreach (string attributeName in new[] { "hashValue", "saltValue" }) {
                XAttribute? attribute = protection.Attribute(attributeName);
                if (attribute is not null) {
                    attribute.Value = "<random>";
                }
            }
        }
    }

    private static string Serialize(XDocument document) {
        StringBuilder builder = new();
        XmlWriterSettings settings = new() {
            Indent = true,
            NewLineChars = "\n",
            NewLineHandling = NewLineHandling.Entitize,
            OmitXmlDeclaration = true
        };
        using (XmlWriter writer = XmlWriter.Create(builder, settings)) {
            document.Save(writer);
        }

        return builder.ToString();
    }

    private static string GetBaselinePath(string fileName) {
        string? directory = TestContext.CurrentContext.TestDirectory;
        while (directory is not null) {
            string solutionPath = Path.Combine(directory, "SpreadsheetExporter.slnx");
            if (File.Exists(solutionPath)) {
                return Path.Combine(
                    directory,
                    "tests",
                    "SpreadsheetExporter.Renderer.ClosedXML.Tests",
                    "GoldenFiles",
                    "Baseline",
                    fileName
                );
            }

            directory = Directory.GetParent(directory)?.FullName;
        }

        return Path.Combine(TestContext.CurrentContext.TestDirectory, "GoldenFiles", "Baseline", fileName);
    }

    private static bool ShouldUpdateBaseline() {
        string? value = Environment.GetEnvironmentVariable(UpdateEnvironmentVariable);
        return string.Equals(value, "1", StringComparison.Ordinal)
            || string.Equals(value, "true", StringComparison.OrdinalIgnoreCase);
    }

    private sealed record BaselineRecord(int Id, string Name, decimal Amount, string Region);
}
