using CloudyWing.SpreadsheetExporter.Templates.Json;

namespace CloudyWing.SpreadsheetExporter.Tests.Templates.Json;

[TestFixture]
internal class JsonBlankPropertyNameTests {
    [SetUp]
    public void SetUp() {
        SpreadsheetManager.SetRenderer(() => Substitute.For<ISpreadsheetRenderer>());
    }

    [TestCase("""[ { "Metadata": { "": 1 } } ]""", "$[0].Metadata")]
    [TestCase("""[ { "Metadata": { "a": { " ": 1 } } } ]""", "$[0].Metadata.a")]
    [TestCase("""[ { "ColumnWidths": { "": 10 } } ]""", "$[0].ColumnWidths")]
    [TestCase("""[ { "ColumnWidths": { "\t": 10 } } ]""", "$[0].ColumnWidths")]
    [TestCase(
        """[ { "Templates": [ { "Type": "RecordSet", "Records": [ { "a": 1 }, { "": 1 } ] } ] } ]""",
        "$[0].Templates[0].Records[1]"
    )]
    [TestCase(
        """[ { "Templates": [ { "Type": "DataTable", "Records": [ { "": 1 } ] } ] } ]""",
        "$[0].Templates[0].Records[0]"
    )]
    [TestCase(
        """[ { "Templates": [ { "Type": "Grid", "Rows": [ { "Cells": [ { "Value": { "": 1 } } ] } ] } ] } ]""",
        "$[0].Templates[0].Rows[0].Cells[0].Value"
    )]
    public void FromJson_BlankPropertyName_ShouldThrowInvalidValueForOwner(string json, string ownerPath) {
        FormatException? exception = Assert.Throws<FormatException>(() => SpreadsheetDocument.FromJson(json));

        Assert.That(
            exception!.Message,
            Is.EqualTo($"{JsonDiagnosticCodes.InvalidValue}: {ownerPath} contains a blank property name.")
        );
    }

    [Test]
    public void FromJson_BlankNameOfUnreadProperty_ShouldBeIgnored() {
        SpreadsheetDocument document = SpreadsheetDocument.FromJson("""[ { "": 1, "SheetName": "Data" } ]""");

        Assert.That(document.GetSheet(0).SheetName, Is.EqualTo("Data"));
    }
}
