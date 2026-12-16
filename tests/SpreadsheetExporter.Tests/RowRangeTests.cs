namespace CloudyWing.SpreadsheetExporter.Tests;

[TestFixture]
internal class RowRangeTests {
    [TestCase(0, 1, 0)]
    [TestCase(2, 3, 4)]
    [TestCase(5, 1, 5)]
    public void LastRow_ShouldBeRowPlusRowSpanMinusOne(int row, int rowSpan, int expected) {
        RowRange sut = new(row, rowSpan);

        Assert.That(sut.LastRow, Is.EqualTo(expected));
    }

    [TestCase(0, 1, true)]
    [TestCase(3, 2, true)]
    [TestCase(-1, 1, false)]
    [TestCase(0, 0, false)]
    [TestCase(0, -1, false)]
    public void IsValid_ShouldRequireNonNegativeRowAndPositiveRowSpan(int row, int rowSpan, bool expected) {
        RowRange sut = new(row, rowSpan);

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
        RowRange sut = new(row, rowSpan);

        Assert.That(sut.IsValid, Is.EqualTo(expected));
    }

    [Test]
    public void Equals_SameValues_ShouldBeEqual() {
        Assert.That(new RowRange(1, 2), Is.EqualTo(new RowRange(1, 2)));
    }
}
