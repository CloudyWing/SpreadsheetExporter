using System.Drawing;
using CloudyWing.SpreadsheetExporter.Templates;
using CloudyWing.SpreadsheetExporter.Templates.Grid;
using CloudyWing.SpreadsheetExporter.Templates.RecordSet;

namespace CloudyWing.SpreadsheetExporter.Tests.Templates {
    [TestFixture]
    internal class MergedTemplateTests {
        [Test]
        public void GetLayout_ShouldReturnExpectedTemplateLayout() {
            Cell cell11 = new() {
                Point = new Point(0, 0),
                Size = new Size(2, 2),
                ValueGenerator = (x, y) => "A1"
            };
            Cell cell12 = new() {
                Point = new Point(0, 2),
                Size = new Size(2, 2),
                ValueGenerator = (x, y) => "C1"
            };
            int template1RowSpan = 2;
            ISheetTemplate template1 = Substitute.For<ISheetTemplate>();
            template1.GetLayout().Returns(new TemplateLayout(new[] { cell11, cell12 }, template1RowSpan, new Dictionary<int, double?> { { 0, 10 } }));

            Cell cell21 = new() {
                Point = new Point(0, 0),
                Size = new Size(3, 3),
                ValueGenerator = (x, y) => "A3"
            };
            Cell cell22 = new() {
                Point = new Point(0, 0),
                Size = new Size(3, 3),
                ValueGenerator = (x, y) => "D3"
            };
            ISheetTemplate template2 = Substitute.For<ISheetTemplate>();
            template2.GetLayout().Returns(new TemplateLayout(new[] { cell21, cell22 }, 3, new Dictionary<int, double?> { { 0, 20 } }));

            MergedTemplate mergedTemplate = new(template1, template2);

            TemplateLayout context = mergedTemplate.GetLayout();

            Cell fixedCell21 = cell21.ShallowCopy();
            fixedCell21.Point = Point.Add(cell21.Point, new Size(0, template1RowSpan));
            Cell fixedCell22 = cell22.ShallowCopy();
            fixedCell22.Point = Point.Add(cell22.Point, new Size(0, template1RowSpan));

            Assert.Multiple(() => {
                Assert.That(context.Cells.Count, Is.EqualTo(4));
                Assert.That(context.Cells[0].Point, Is.EqualTo(cell11.Point));
                Assert.That(context.Cells[0].Size, Is.EqualTo(cell11.Size));
                Assert.That(context.Cells[1].Point, Is.EqualTo(cell12.Point));
                Assert.That(context.Cells[1].Size, Is.EqualTo(cell12.Size));
                Assert.That(context.Cells[2].Point, Is.EqualTo(fixedCell21.Point));
                Assert.That(context.Cells[2].Size, Is.EqualTo(fixedCell21.Size));
                Assert.That(context.Cells[3].Point, Is.EqualTo(fixedCell22.Point));
                Assert.That(context.Cells[3].Size, Is.EqualTo(fixedCell22.Size));
                Assert.That(context.RowSpan, Is.EqualTo(5));
                Assert.That(context.RowHeights.Count, Is.EqualTo(2));
                Assert.That(context.RowHeights[0], Is.EqualTo(10));
                Assert.That(context.RowHeights[2], Is.EqualTo(20));
            });
        }

        [Test]
        public void GetLayout_WithHyperlinkGenerator_ShouldKeepGeneratorAndPassShiftedRowIndex() {
            Cell first = new() {
                Point = new Point(0, 0),
                ValueGenerator = (x, y) => "A1"
            };
            List<(int Column, int Row)> calls = [];
            Cell second = new() {
                Point = new Point(0, 0),
                HyperlinkGenerator = (x, y) => {
                    calls.Add((x, y));
                    return new ExternalHyperlink("https://example.com");
                }
            };
            ISheetTemplate template1 = Substitute.For<ISheetTemplate>();
            template1.GetLayout().Returns(new TemplateLayout(new[] { first }, 2, new Dictionary<int, double?>()));
            ISheetTemplate template2 = Substitute.For<ISheetTemplate>();
            template2.GetLayout().Returns(new TemplateLayout(new[] { second }, 1, new Dictionary<int, double?>()));
            MergedTemplate mergedTemplate = new(template1, template2);

            Cell merged = mergedTemplate.GetLayout().Cells[1];
            CellHyperlink? hyperlink = merged.GetHyperlink();

            Assert.Multiple(() => {
                Assert.That(merged.HyperlinkGenerator, Is.SameAs(second.HyperlinkGenerator));
                Assert.That(merged.Point, Is.EqualTo(new Point(0, 2)));
                Assert.That(hyperlink, Is.InstanceOf<ExternalHyperlink>());
                Assert.That(calls, Is.EqualTo(new[] { (0, 2) }));
            });
        }

        [Test]
        public void GetLayout_WithRowOutlineLevels_ShouldShiftRowIndexes() {
            RecordSetTemplate<Tuple<int>> grouped = new([Tuple.Create(1), Tuple.Create(2)]) {
                RecordOutlineLevelSelector = x => x.Item1
            };
            grouped.Columns.Add("Value", x => x.Item1);
            MergedTemplate inner = new(new GridTemplate().CreateRow().CreateCell("title"), grouped);
            MergedTemplate sut = new(new GridTemplate().CreateRow().CreateCell("head"), inner);

            TemplateLayout layout = sut.GetLayout();

            Assert.That(
                layout.RowOutlineLevels,
                Is.EquivalentTo(new Dictionary<int, int> { [3] = 1, [4] = 2 })
            );
        }
    }
}
