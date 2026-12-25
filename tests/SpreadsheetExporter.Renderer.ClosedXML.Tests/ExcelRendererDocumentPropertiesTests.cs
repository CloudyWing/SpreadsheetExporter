using System.IO.Compression;
using System.Xml.Linq;
using ClosedXML.Excel;

namespace CloudyWing.SpreadsheetExporter.Renderer.ClosedXML.Tests;

[TestFixture]
internal sealed class ExcelRendererDocumentPropertiesTests {
    [TestCase(false)]
    [TestCase(true)]
    public void Export_AllProperties_ShouldBeReadBack(bool useDefaultFont) {
        SpreadsheetDocument document = new(new ExcelRenderer());
        if (useDefaultFont) {
            document.DefaultFont = new CellFont("Arial", 14);
        }

        document.ConfigureProperties(x => {
            x.Title = "標題";
            x.Author = "作者";
            x.Company = "公司";
            x.Subject = "主旨";
        });
        document.CreateSheet("First");
        document.CreateSheet("Second");

        using XLWorkbook workbook = new(new MemoryStream(document.Export()));

        using (Assert.EnterMultipleScope()) {
            Assert.That(workbook.Properties.Title, Is.EqualTo("標題"));
            Assert.That(workbook.Properties.Author, Is.EqualTo("作者"));
            Assert.That(workbook.Properties.Company, Is.EqualTo("公司"));
            Assert.That(workbook.Properties.Subject, Is.EqualTo("主旨"));
        }
    }

    [Test]
    public void Export_OnlyTitle_ShouldNotWriteOtherElements() {
        SpreadsheetDocument document = new(new ExcelRenderer());
        document.ConfigureProperties(x => {
            x.Title = "Report";
            x.Author = "";
        });
        document.CreateSheet("Sheet1");

        using ZipArchive archive = new(new MemoryStream(document.Export()));
        string[] elements = [.. archive.Entries
            .Where(x => x.FullName.EndsWith(".psmdcp", StringComparison.Ordinal)
                || x.FullName.StartsWith("docProps/", StringComparison.Ordinal))
            .SelectMany(x => {
                using Stream stream = x.Open();
                return XDocument.Load(stream).Descendants()
                    .Select(y => y.Name.LocalName)
                    .ToArray();
            })];

        using (Assert.EnterMultipleScope()) {
            Assert.That(elements, Does.Contain("title"));
            Assert.That(elements, Has.None.EqualTo("creator").And.None.EqualTo("Company").And.None.EqualTo("subject"));
        }
    }
}
