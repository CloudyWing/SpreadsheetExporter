using System.Drawing;
using CloudyWing.SpreadsheetExporter.Templates;

namespace CloudyWing.SpreadsheetExporter.Tests.Templates {
    [TestFixture]
    internal class TemplateLayoutTests {
        [Test]
        public void Create_ShouldReturnExpectedTemplateLayout() {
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

            TemplateLayout layout = TemplateLayout.Create(new[] { template1, template2 });

            Cell fixedCell21 = cell21.ShallowCopy();
            fixedCell21.Point = Point.Add(cell21.Point, new Size(0, template1RowSpan));
            Cell fixedCell22 = cell22.ShallowCopy();
            fixedCell22.Point = Point.Add(cell22.Point, new Size(0, template1RowSpan));

            Assert.Multiple(() => {
                Assert.That(layout.Cells.Count, Is.EqualTo(4));
                Assert.That(layout.Cells[0].Point, Is.EqualTo(cell11.Point));
                Assert.That(layout.Cells[0].Size, Is.EqualTo(cell11.Size));
                Assert.That(layout.Cells[1].Point, Is.EqualTo(cell12.Point));
                Assert.That(layout.Cells[1].Size, Is.EqualTo(cell12.Size));
                Assert.That(layout.Cells[2].Point, Is.EqualTo(fixedCell21.Point));
                Assert.That(layout.Cells[2].Size, Is.EqualTo(fixedCell21.Size));
                Assert.That(layout.Cells[3].Point, Is.EqualTo(fixedCell22.Point));
                Assert.That(layout.Cells[3].Size, Is.EqualTo(fixedCell22.Size));
                Assert.That(layout.RowSpan, Is.EqualTo(5));
                Assert.That(layout.RowHeights.Count, Is.EqualTo(2));
                Assert.That(layout.RowHeights[0], Is.EqualTo(10));
                Assert.That(layout.RowHeights[2], Is.EqualTo(20));
            });
        }

        [Test]
        public void Create_WithHyperlinkGenerator_ShouldKeepGeneratorAndPassShiftedRowIndex() {
            Cell first = new() {
                Point = new Point(0, 0),
                ValueGenerator = (x, y) => "A1"
            };
            List<(int Column, int Row)> calls = [];
            Cell second = new() {
                Point = new Point(1, 0),
                HyperlinkGenerator = (x, y) => {
                    calls.Add((x, y));
                    return new WorkbookHyperlink("Target");
                }
            };
            ISheetTemplate template1 = Substitute.For<ISheetTemplate>();
            template1.GetLayout().Returns(new TemplateLayout(new[] { first }, 2, new Dictionary<int, double?>()));
            ISheetTemplate template2 = Substitute.For<ISheetTemplate>();
            template2.GetLayout().Returns(new TemplateLayout(new[] { second }, 1, new Dictionary<int, double?>()));

            TemplateLayout layout = TemplateLayout.Create(new[] { template1, template2 });
            Cell combined = layout.Cells[1];
            CellHyperlink? hyperlink = combined.GetHyperlink();

            Assert.Multiple(() => {
                Assert.That(combined.HyperlinkGenerator, Is.SameAs(second.HyperlinkGenerator));
                Assert.That(combined.Point, Is.EqualTo(new Point(1, 2)));
                Assert.That(hyperlink, Is.InstanceOf<WorkbookHyperlink>());
                Assert.That(calls, Is.EqualTo(new[] { (1, 2) }));
            });
        }

        [Test]
        public void RowOutlineLevels_Default_ShouldBeEmpty() {
            TemplateLayout layout = new([], 1, new Dictionary<int, double?>());

            Assert.That(layout.RowOutlineLevels, Is.Empty);
        }

        [Test]
        public void RowOutlineLevels_Init_ShouldCopyTheSource() {
            Dictionary<int, int> levels = new() { [0] = 1 };
            TemplateLayout layout = new([], 1, new Dictionary<int, double?>()) { RowOutlineLevels = levels };

            levels[0] = 5;

            Assert.That(layout.RowOutlineLevels[0], Is.EqualTo(1));
        }

        [TestCase(0, -1)]
        [TestCase(0, 8)]
        [TestCase(-1, 1)]
        public void RowOutlineLevels_OutOfRange_ShouldThrowArgumentOutOfRangeException(int row, int level) {
            Assert.That(
                () => new TemplateLayout([], 1, new Dictionary<int, double?>()) {
                    RowOutlineLevels = new Dictionary<int, int> { [row] = level }
                },
                Throws.TypeOf<ArgumentOutOfRangeException>()
            );
        }
    }
}
