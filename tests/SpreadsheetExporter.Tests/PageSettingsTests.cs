namespace CloudyWing.SpreadsheetExporter.Tests;

[TestFixture]
internal class PageSettingsTests {
    [Test]
    public void FitToPagesWide_ByDefault_ShouldBeNull() {
        PageSettings sut = new();

        Assert.That(sut.FitToPagesWide, Is.Null);
    }

    [TestCase(1)]
    [TestCase(3)]
    [TestCase(int.MaxValue)]
    public void FitToPagesWide_WhenValid_ShouldStoreValue(int value) {
        PageSettings sut = new();

        sut.FitToPagesWide = value;

        Assert.That(sut.FitToPagesWide, Is.EqualTo(value));
    }

    [Test]
    public void FitToPagesWide_WhenSetToNull_ShouldClearValue() {
        PageSettings sut = new() { FitToPagesWide = 2 };

        sut.FitToPagesWide = null;

        Assert.That(sut.FitToPagesWide, Is.Null);
    }

    [TestCase(0)]
    [TestCase(-1)]
    [TestCase(int.MinValue)]
    public void FitToPagesWide_WhenLessThanOne_ShouldThrowAndKeepPreviousValue(int value) {
        PageSettings sut = new() { FitToPagesWide = 2 };

        Assert.Throws<ArgumentOutOfRangeException>(() => sut.FitToPagesWide = value);

        Assert.That(sut.FitToPagesWide, Is.EqualTo(2));
    }
}
