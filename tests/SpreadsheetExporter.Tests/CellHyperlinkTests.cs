namespace CloudyWing.SpreadsheetExporter.Tests;

[TestFixture]
internal class CellHyperlinkTests {
    [TestCase("https://example.com/a?b=1")]
    [TestCase("HTTP://Example.com")]
    [TestCase("mailto:a@b.com")]
    public void ExternalHyperlink_ValidUrl_ShouldKeepUrlAndParseUri(string url) {
        ExternalHyperlink hyperlink = new(url);

        using (Assert.EnterMultipleScope()) {
            Assert.That(hyperlink.Url, Is.EqualTo(url));
            Assert.That(hyperlink.Uri.IsAbsoluteUri, Is.True);
            Assert.That(hyperlink.Tooltip, Is.Null);
        }
    }

    [TestCase("")]
    [TestCase(null)]
    public void ExternalHyperlink_EmptyTooltip_ShouldBeNull(string? tooltip) {
        ExternalHyperlink hyperlink = new("https://example.com", tooltip);

        Assert.That(hyperlink.Tooltip, Is.Null);
    }

    [Test]
    public void ExternalHyperlink_Tooltip_ShouldBeKept() {
        ExternalHyperlink hyperlink = new("https://example.com", "開啟網站");

        Assert.That(hyperlink.Tooltip, Is.EqualTo("開啟網站"));
    }

    [TestCase("javascript:alert(1)")]
    [TestCase("JavaScript:alert(1)")]
    [TestCase("file:///c:/x")]
    [TestCase("//host/x")]
    [TestCase("ftp://x")]
    [TestCase("data:text/html,x")]
    [TestCase("vbscript:x")]
    [TestCase("www.example.com")]
    [TestCase("http:example.com")]
    [TestCase("http://")]
    [TestCase("mailto:")]
    [TestCase("")]
    [TestCase("   ")]
    [TestCase("https://example.com/\nx")]
    [TestCase("https://example.com/\tx")]
    public void ExternalHyperlink_InvalidUrl_ShouldThrowArgumentException(string url) {
        ArgumentException? actual = Assert.Throws<ArgumentException>(() => new ExternalHyperlink(url));

        using (Assert.EnterMultipleScope()) {
            Assert.That(actual!.GetType(), Is.EqualTo(typeof(ArgumentException)));
            Assert.That(actual.ParamName, Is.EqualTo("url"));
        }
    }

    [Test]
    public void ExternalHyperlink_NullUrl_ShouldThrowArgumentNullException() {
        Assert.Throws<ArgumentNullException>(() => new ExternalHyperlink(null!));
    }

    [Test]
    public void ExternalHyperlink_DisallowedScheme_ShouldListAllowedSchemesInMessage() {
        ArgumentException? actual = Assert.Throws<ArgumentException>(() => new ExternalHyperlink("ftp://x"));

        Assert.That(actual!.Message, Does.Contain("http, https, mailto"));
    }

    [TestCase("dbo.Orders", "A1", "'dbo.Orders'!A1", "A1")]
    [TestCase("my sheet", "b2", "'my sheet'!B2", "B2")]
    [TestCase("O'Brien", "A1:B3", "'O''Brien'!A1:B3", "A1:B3")]
    [TestCase("清單", "$a$1", "'清單'!$A$1", "$A$1")]
    [TestCase("Main", "XFD1048576", "'Main'!XFD1048576", "XFD1048576")]
    public void WorkbookHyperlink_ValidArguments_ShouldBuildQuotedReference(
        string sheetName, string cellAddress, string expectedReference, string expectedAddress
    ) {
        WorkbookHyperlink hyperlink = new(sheetName, cellAddress);

        using (Assert.EnterMultipleScope()) {
            Assert.That(hyperlink.SheetName, Is.EqualTo(sheetName));
            Assert.That(hyperlink.CellAddress, Is.EqualTo(expectedAddress));
            Assert.That(hyperlink.Reference, Is.EqualTo(expectedReference));
        }
    }

    [Test]
    public void WorkbookHyperlink_DefaultCellAddress_ShouldBeA1() {
        WorkbookHyperlink hyperlink = new("dbo.Orders");

        using (Assert.EnterMultipleScope()) {
            Assert.That(hyperlink.CellAddress, Is.EqualTo("A1"));
            Assert.That(hyperlink.Reference, Is.EqualTo("'dbo.Orders'!A1"));
        }
    }

    [Test]
    public void WorkbookHyperlink_SheetNameWithSpaces_ShouldNotBeTrimmed() {
        WorkbookHyperlink hyperlink = new(" Main ");

        using (Assert.EnterMultipleScope()) {
            Assert.That(hyperlink.SheetName, Is.EqualTo(" Main "));
            Assert.That(hyperlink.Reference, Is.EqualTo("' Main '!A1"));
        }
    }

    [Test]
    public void WorkbookHyperlink_Tooltip_ShouldNormalizeEmptyToNull() {
        using (Assert.EnterMultipleScope()) {
            Assert.That(new WorkbookHyperlink("Main", "A1", "前往明細").Tooltip, Is.EqualTo("前往明細"));
            Assert.That(new WorkbookHyperlink("Main", "A1", "").Tooltip, Is.Null);
        }
    }

    [TestCase("")]
    [TestCase("  ")]
    public void WorkbookHyperlink_BlankSheetName_ShouldThrowArgumentException(string sheetName) {
        ArgumentException? actual = Assert.Throws<ArgumentException>(() => new WorkbookHyperlink(sheetName));

        using (Assert.EnterMultipleScope()) {
            Assert.That(actual!.GetType(), Is.EqualTo(typeof(ArgumentException)));
            Assert.That(actual.ParamName, Is.EqualTo("sheetName"));
        }
    }

    [TestCase("A0")]
    [TestCase("XFE1")]
    [TestCase("A1048577")]
    [TestCase("1A")]
    [TestCase("A1:")]
    [TestCase("Sheet1!A1")]
    [TestCase("")]
    [TestCase("A1\n")]
    [TestCase("A1:B")]
    [TestCase("MyName")]
    public void WorkbookHyperlink_InvalidCellAddress_ShouldThrowArgumentException(string cellAddress) {
        ArgumentException? actual = Assert.Throws<ArgumentException>(() => new WorkbookHyperlink("Main", cellAddress));

        using (Assert.EnterMultipleScope()) {
            Assert.That(actual!.GetType(), Is.EqualTo(typeof(ArgumentException)));
            Assert.That(actual.ParamName, Is.EqualTo("cellAddress"));
        }
    }

    [Test]
    public void WorkbookHyperlink_NullArguments_ShouldThrowArgumentNullException() {
        using (Assert.EnterMultipleScope()) {
            Assert.Throws<ArgumentNullException>(() => new WorkbookHyperlink(null!));
            Assert.Throws<ArgumentNullException>(() => new WorkbookHyperlink("Main", null!));
        }
    }

    [Test]
    public void GetHyperlink_ShouldInvokeGeneratorWithPoint() {
        ExternalHyperlink hyperlink = new("https://example.com");
        int? receivedX = null;
        int? receivedY = null;
        Cell cell = new() {
            Point = new System.Drawing.Point(3, 7),
            HyperlinkGenerator = (x, y) => {
                receivedX = x;
                receivedY = y;
                return hyperlink;
            }
        };

        CellHyperlink? actual = cell.GetHyperlink();

        using (Assert.EnterMultipleScope()) {
            Assert.That(actual, Is.SameAs(hyperlink));
            Assert.That(receivedX, Is.EqualTo(3));
            Assert.That(receivedY, Is.EqualTo(7));
        }
    }

    [Test]
    public void GetHyperlink_WithoutGenerator_ShouldReturnNull() {
        Cell cell = new();

        Assert.That(cell.GetHyperlink(), Is.Null);
    }

    [Test]
    public void ShallowCopy_ShouldKeepHyperlinkGenerator() {
        Cell cell = new() {
            HyperlinkGenerator = (_, _) => new ExternalHyperlink("https://example.com")
        };

        Cell copy = cell.ShallowCopy();

        Assert.That(copy.HyperlinkGenerator, Is.SameAs(cell.HyperlinkGenerator));
    }
}
