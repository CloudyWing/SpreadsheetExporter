using static CloudyWing.SpreadsheetExporter.Tests.AnchorHyperlinkTests;

namespace CloudyWing.SpreadsheetExporter.Tests;

[TestFixture]
internal class DocumentPropertiesTests {
    [Test]
    public void Properties_ByDefault_ShouldBeNull() {
        DocumentProperties sut = new();

        Assert.That(new[] { sut.Title, sut.Author, sut.Company, sut.Subject }, Is.All.Null);
    }

    [Test]
    public void Properties_WithCharactersNotAllowedByXml_ShouldThrowArgumentException() {
        DocumentProperties sut = new();

        using (Assert.EnterMultipleScope()) {
            Assert.That(() => sut.Title = "\u0001", Throws.TypeOf<ArgumentException>());
            Assert.That(() => sut.Author = "\u0001", Throws.TypeOf<ArgumentException>());
            Assert.That(() => sut.Company = "\u0001", Throws.TypeOf<ArgumentException>());
            Assert.That(() => sut.Subject = "\u0001", Throws.TypeOf<ArgumentException>());
            Assert.That(sut.Title, Is.Null);
        }
    }

    [Test]
    public void ConfigureProperties_ShouldSetPropertiesAndReturnDocument() {
        SpreadsheetDocument sut = new(new RecordingRenderer());

        SpreadsheetDocument actual = sut.ConfigureProperties(x => x.Title = "Report");

        using (Assert.EnterMultipleScope()) {
            Assert.That(actual, Is.SameAs(sut));
            Assert.That(sut.Properties.Title, Is.EqualTo("Report"));
        }
    }

    [Test]
    public void ConfigureProperties_Null_ShouldThrowArgumentNullException() {
        SpreadsheetDocument sut = new(new RecordingRenderer());

        Assert.That(() => sut.ConfigureProperties(null!), Throws.TypeOf<ArgumentNullException>());
    }
}
