using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.PageSetup
{
    [TestFixture]
    public class PageLayoutTests
    {
        [Test]
        public void FirstPageNumber_can_be_negative()
        {
            TestHelper.CreateSaveLoadAssert(
                (_, ws) => ws.PageSetup.FirstPageNumber = -3,
                (_, ws) => Assert.AreEqual(-3, ws.PageSetup.FirstPageNumber),
                @"Other\PageSetup\Negative_first_page_number.xlsx");
        }

        // An insert moves or extends the titles.
        [TestCase(2, 3, 1, 2, 4, 5)]
        [TestCase(2, 3, 2, 1, 3, 4)]
        [TestCase(2, 3, 3, 2, 2, 5)]
        [TestCase(2, 3, 4, 2, 2, 3)]
        [TestCase(0, 0, 1, 2, 0, 0)]

        // A delete moves, shrinks or removes the titles.
        [TestCase(5, 7, 1, -2, 3, 5)]
        [TestCase(5, 7, 4, -2, 4, 5)]
        [TestCase(5, 7, 6, -1, 5, 6)]
        [TestCase(5, 7, 6, -3, 5, 5)]
        [TestCase(5, 7, 8, -1, 5, 7)]
        [TestCase(5, 7, 5, -3, 0, 0)]
        [TestCase(5, 7, 1, -20, 0, 0)]
        [TestCase(0, 0, 1, -2, 0, 0)]
        [Issue("183")]
        public void Print_titles_move_with_their_rows_and_columns(int first, int last, int changed, int count, int expectedFirst, int expectedLast)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            if (first > 0)
            {
                ws.PageSetup.SetRowsToRepeatAtTop(first, last);
                ws.PageSetup.SetColumnsToRepeatAtLeft(first, last);
            }

            if (count > 0)
            {
                ws.Row(changed).InsertRowsAbove(count);
                ws.Column(changed).InsertColumnsBefore(count);
            }
            else
            {
                ws.Rows(changed, changed - count - 1).Delete();
                ws.Columns(changed, changed - count - 1).Delete();
            }

            AssertTitles(ws, expectedFirst, expectedLast);
        }

        [Test]
        [Issue("183")]
        public void Print_titles_stay_when_only_some_cells_move()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.PageSetup.SetRowsToRepeatAtTop(2, 3);
            ws.PageSetup.SetColumnsToRepeatAtLeft(2, 3);

            ws.Range("A1:C1").InsertRowsAbove(1);
            ws.Range("A1:A3").InsertColumnsBefore(1);
            ws.Range("A1:C1").Delete(XLShiftDeletedCells.ShiftCellsUp);
            ws.Range("A1:A3").Delete(XLShiftDeletedCells.ShiftCellsLeft);

            AssertTitles(ws, 2, 3);
        }

        [Test]
        [Issue("183")]
        public void Insert_removes_the_part_of_the_print_titles_after_the_end_of_the_sheet()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.PageSetup.SetRowsToRepeatAtTop(XLHelper.MaxRowNumber - 1, XLHelper.MaxRowNumber);

            ws.Row(1).InsertRowsAbove(1);
            Assert.AreEqual(XLHelper.MaxRowNumber, ws.PageSetup.FirstRowToRepeatAtTop);
            Assert.AreEqual(XLHelper.MaxRowNumber, ws.PageSetup.LastRowToRepeatAtTop);

            ws.Row(1).InsertRowsAbove(1);
            Assert.AreEqual(0, ws.PageSetup.FirstRowToRepeatAtTop);
            Assert.AreEqual(0, ws.PageSetup.LastRowToRepeatAtTop);
        }

        private static void AssertTitles(IXLWorksheet ws, int first, int last)
        {
            Assert.AreEqual(first, ws.PageSetup.FirstRowToRepeatAtTop);
            Assert.AreEqual(last, ws.PageSetup.LastRowToRepeatAtTop);
            Assert.AreEqual(first, ws.PageSetup.FirstColumnToRepeatAtLeft);
            Assert.AreEqual(last, ws.PageSetup.LastColumnToRepeatAtLeft);
        }
    }
}
