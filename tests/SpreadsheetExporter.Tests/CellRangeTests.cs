namespace CloudyWing.SpreadsheetExporter.Tests;

[TestFixture]
internal class CellRangeTests {
    [TestCase(0, 0, 1, 1, true)]
    [TestCase(3, 2, 2, 4, true)]
    [TestCase(-1, 0, 1, 1, false)]
    [TestCase(0, -1, 1, 1, false)]
    [TestCase(0, 0, 0, 1, false)]
    [TestCase(0, 0, 1, 0, false)]
    [TestCase(0, 0, -1, 1, false)]
    [TestCase(0, 0, 1, -1, false)]
    public void IsValid_ShouldRequireNonNegativeStartAndPositiveSpans(
        int column, int row, int columnSpan, int rowSpan, bool expected
    ) {
        CellRange sut = new(column, row, columnSpan, rowSpan);

        Assert.That(sut.IsValid, Is.EqualTo(expected));
    }

    [TestCase(16383, 1, true)]
    [TestCase(16383, 2, false)]
    [TestCase(16384, 1, false)]
    [TestCase(0, 16384, true)]
    [TestCase(0, 16385, false)]
    [TestCase(int.MaxValue, int.MaxValue, false)]
    [TestCase(1, int.MaxValue, false)]
    public void IsValid_ShouldRequireRangeToFitInExcelWorksheetColumns(int column, int columnSpan, bool expected) {
        CellRange sut = new(column, 0, columnSpan, 1);

        Assert.That(sut.IsValid, Is.EqualTo(expected));
    }

    [TestCase(1048575, 1, true)]
    [TestCase(1048575, 2, false)]
    [TestCase(1048576, 1, false)]
    [TestCase(0, 1048576, true)]
    [TestCase(0, 1048577, false)]
    [TestCase(int.MaxValue, int.MaxValue, false)]
    [TestCase(1, int.MaxValue, false)]
    public void IsValid_ShouldRequireRangeToFitInExcelWorksheetRows(int row, int rowSpan, bool expected) {
        CellRange sut = new(0, row, 1, rowSpan);

        Assert.That(sut.IsValid, Is.EqualTo(expected));
    }

    [Test]
    public void IsValid_RangeCoveringWholeWorksheet_ShouldBeValid() {
        CellRange sut = new(0, 0, 16384, 1048576);

        Assert.That(sut.IsValid, Is.True);
    }

    [Test]
    public void Intersects_OverlappingRangeBeyondWorksheetRowLimit_ShouldReturnFalse() {
        CellRange sut = new(0, 1048575, 1, 1);
        CellRange other = new(0, 1048575, 1, 2);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.Intersects(other), Is.False);
            Assert.That(other.Intersects(sut), Is.False);
        }
    }

    [Test]
    public void Intersects_OverlappingRangeBeyondWorksheetColumnLimit_ShouldReturnFalse() {
        CellRange sut = new(16383, 0, 1, 1);
        CellRange other = new(16383, 0, 2, 1);

        using (Assert.EnterMultipleScope()) {
            Assert.That(sut.Intersects(other), Is.False);
            Assert.That(other.Intersects(sut), Is.False);
        }
    }

    [Test]
    public void Intersects_OverlappingRangesWithinWorksheetLimit_ShouldReturnTrue() {
        CellRange sut = new(16383, 1048575, 1, 1);
        CellRange other = new(16383, 1048575, 1, 1);

        Assert.That(sut.Intersects(other), Is.True);
    }
}
