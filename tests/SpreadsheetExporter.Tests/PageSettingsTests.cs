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

    [Test]
    public void Margins_ByDefault_ShouldBeNull() {
        PageSettings sut = new();

        Assert.That(
            new[] { sut.TopMargin, sut.BottomMargin, sut.LeftMargin, sut.RightMargin }, Is.All.Null
        );
    }

    [TestCase(-0.1)]
    [TestCase(double.NaN)]
    [TestCase(double.PositiveInfinity)]
    [TestCase(double.NegativeInfinity)]
    public void Margins_WhenInvalid_ShouldThrow(double value) {
        PageSettings sut = new();

        using (Assert.EnterMultipleScope()) {
            Assert.That(() => sut.TopMargin = value, Throws.TypeOf<ArgumentOutOfRangeException>());
            Assert.That(() => sut.BottomMargin = value, Throws.TypeOf<ArgumentOutOfRangeException>());
            Assert.That(() => sut.LeftMargin = value, Throws.TypeOf<ArgumentOutOfRangeException>());
            Assert.That(() => sut.RightMargin = value, Throws.TypeOf<ArgumentOutOfRangeException>());
        }
    }

    [Test]
    public void Margins_WhenZeroOrNull_ShouldStoreValue() {
        PageSettings sut = new() { TopMargin = 0 };

        Assert.That(sut.TopMargin, Is.Zero);
        sut.TopMargin = null;
        Assert.That(sut.TopMargin, Is.Null);
    }
}
