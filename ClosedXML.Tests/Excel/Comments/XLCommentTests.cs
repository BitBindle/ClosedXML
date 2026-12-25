using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Comments;

[TestFixture]
internal class XLCommentTests
{
    [Test]
    [Issue("123")]
    public void New_line_of_comment_is_a_line_feed()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var comment = ws.Cell("A1").CreateComment();

        comment.AddText("a");
        comment.AddNewLine();
        comment.AddText("b");

        Assert.AreEqual("a\nb", comment.Text);
    }

    [Test]
    [Issue("123")]
    public void Signature_of_comment_ends_with_a_line_feed()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var comment = ws.Cell("A1").CreateComment().SetAuthor("Author");

        comment.AddSignature();
        comment.AddText("b");

        Assert.AreEqual("Author:\nb", comment.Text);
    }

    [Test]
    public void Copy_of_cell_copies_text_and_style_of_comment()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var source = ws.Cell("B2");
        var comment = source.CreateComment();
        comment.AddText("Bold").SetBold();
        comment.AddText(" text");
        comment.Style.ColorsAndLines.SetFillColor(XLColor.Red);

        var target = ws.Cell("D5").CopyFrom(source);

        Assert.True(target.HasComment);
        var copy = target.GetComment();
        Assert.AreNotSame(comment, copy);
        Assert.AreEqual("Bold text", copy.Text);
        Assert.True(copy.First().Bold);
        Assert.False(copy.Last().Bold);
        Assert.AreEqual(XLColor.Red, copy.Style.ColorsAndLines.FillColor);
        Assert.AreNotEqual(comment.ShapeId, copy.ShapeId);
        Assert.False(copy.HasPhonetics);
    }

    [Test]
    public void Copy_of_cell_copies_phonetics_of_comment()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var source = ws.Cell("B2");
        var comment = source.CreateComment();
        comment.AddText("東京");
        comment.Phonetics
            .SetFontSize(7)
            .SetType(XLPhoneticType.Hiragana)
            .SetAlignment(XLPhoneticAlignment.Center)
            .Add("とうきょう", 0, 2);

        var target = ws.Cell("D5").CopyFrom(source);

        var copy = target.GetComment();
        Assert.True(copy.HasPhonetics);
        Assert.AreEqual(1, copy.Phonetics.Count);
        var phonetic = copy.Phonetics.Single();
        Assert.AreEqual("とうきょう", phonetic.Text);
        Assert.AreEqual(0, phonetic.Start);
        Assert.AreEqual(2, phonetic.End);
        Assert.AreEqual(7, copy.Phonetics.FontSize);
        Assert.AreEqual(XLPhoneticType.Hiragana, copy.Phonetics.Type);
        Assert.AreEqual(XLPhoneticAlignment.Center, copy.Phonetics.Alignment);
    }

    [Test]
    public void Delete_removes_comment_from_cell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var cell = ws.Cell("B2");
        cell.CreateComment().AddText("Note");

        cell.GetComment().Delete();

        Assert.False(cell.HasComment);
    }

    [Test]
    [Issue("179")]
    public void Delete_removes_comment_after_its_cell_moved()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var comment = ws.Cell("B2").CreateComment();
        ws.Row(1).InsertRowsAbove(1);
        ws.Cell("B2").CreateComment().AddText("Other");

        comment.Delete();

        Assert.False(ws.Cell("B3").HasComment);
        Assert.AreEqual("Other", ws.Cell("B2").GetComment().Text);
    }

    [Test]
    [Issue("179")]
    public void Delete_does_not_remove_the_comment_that_replaced_the_deleted_comment()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var replaced = ws.Cell("B2").CreateComment();
        var deleted = ws.Cell("B3").CreateComment();
        ws.Cell("B2").CreateComment().AddText("New");
        ws.Row(3).Delete();
        ws.Cell("B4").CreateComment();

        replaced.Delete();
        deleted.Delete();

        Assert.AreEqual("New", ws.Cell("B2").GetComment().Text);
        Assert.True(ws.Cell("B4").HasComment);
    }

    [Test]
    [Issue("179")]
    public void Delete_does_not_remove_the_comments_of_other_cells_in_the_merged_range()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var first = ws.Cell("A1").CreateComment();
        ws.Cell("A2").CreateComment().AddText("Second");
        ws.Range("A1:A2").Merge(false);

        first.Delete();

        Assert.False(ws.Cell("A1").HasComment);
        Assert.AreEqual("Second", ws.Cell("A2").GetComment().Text);
        Assert.True(ws.Cell("A1").IsMerged());
    }

    [Test]
    [Issue("179")]
    public void Position_moves_with_the_cell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var comment = ws.Cell("D5").CreateComment();

        ws.Row(1).InsertRowsAbove(30);
        AssertPosition("D35", 34, 5);

        ws.Column(1).InsertColumnsBefore(2);
        AssertPosition("F35", 34, 7);

        ws.Rows(1, 10).Delete();
        AssertPosition("F25", 24, 7);

        ws.Column(1).Delete();
        AssertPosition("E25", 24, 6);

        ws.Range("E20:E22").Delete(XLShiftDeletedCells.ShiftCellsUp);
        AssertPosition("E22", 21, 6);

        ws.Range("C22:D22").Delete(XLShiftDeletedCells.ShiftCellsLeft);
        AssertPosition("C22", 21, 4);

        ws.Range("A22:B22").InsertColumnsAfter(1);
        AssertPosition("D22", 21, 5);

        ws.Range("D1:D2").InsertRowsAbove(2);
        AssertPosition("D24", 23, 5);

        void AssertPosition(string address, int row, int column)
        {
            Assert.AreSame(comment, ws.Cell(address).GetComment());
            Assert.AreEqual((row, column), (comment.Position.Row, comment.Position.Column));
        }
    }

    [Test]
    [Issue("179")]
    public void Sort_and_transpose_move_the_comments()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A2").Value = 3;
        ws.Cell("A3").Value = 1;
        ws.Cell("A4").Value = 2;
        var comment = ws.Cell("A2").CreateComment();
        ws.Cell("A3").CreateComment().AddText("1");
        ws.Cell("A4").CreateComment().AddText("2");

        ws.Range("A2:A4").Sort();

        Assert.AreSame(comment, ws.Cell("A4").GetComment());
        Assert.AreEqual((3, 2), (comment.Position.Row, comment.Position.Column));

        ws.Range("A2:A4").Transpose(XLTransposeOptions.ReplaceCells);

        Assert.AreSame(comment, ws.Cell("C2").GetComment());
        Assert.AreEqual((1, 4), (comment.Position.Row, comment.Position.Column));

        ws.Range("A2:C2").SortLeftToRight(XLSortOrder.Descending);

        Assert.AreSame(comment, ws.Cell("A2").GetComment());
        comment.Delete();
        Assert.False(ws.Cell("A2").HasComment);
        Assert.AreEqual("2", ws.Cell("B2").GetComment().Text);
        Assert.AreEqual("1", ws.Cell("C2").GetComment().Text);
    }

    [TestCase(XLDrawingAnchor.Absolute, 10, 8)]
    [TestCase(XLDrawingAnchor.MoveWithCells, 12, 9)]
    [TestCase(XLDrawingAnchor.MoveAndSizeWithCells, 12, 9)]
    [Issue("179")]
    public void Position_from_user_moves_unless_the_anchor_is_absolute(XLDrawingAnchor positioning, int row, int column)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var comment = ws.Cell("B2").CreateComment();
        comment.Position.SetRow(10).SetColumn(8);
        comment.Style.Properties.SetPositioning(positioning);

        ws.Row(1).InsertRowsAbove(2);
        ws.Column(1).InsertColumnsBefore(1);

        Assert.AreEqual((row, column), (comment.Position.Row, comment.Position.Column));
    }

    [Test]
    [Issue("179")]
    public void Position_stays_in_the_sheet()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var last = ws.Cell("XFD1048576").CreateComment();
        Assert.AreEqual((1048575, 16384), (last.Position.Row, last.Position.Column));

        var comment = ws.Cell("E9").CreateComment();
        comment.Position.SetRow(2).SetColumn(1);
        comment.Style.Properties.SetPositioning(XLDrawingAnchor.MoveWithCells);

        ws.Rows(1, 5).Delete();
        ws.Columns(1, 3).Delete();

        Assert.AreSame(comment, ws.Cell("B4").GetComment());
        Assert.AreEqual((1, 1), (comment.Position.Row, comment.Position.Column));
    }

    [Test]
    [Issue("179")]
    public void Default_position_is_beside_the_cell_after_a_move_from_or_to_the_edge_of_the_sheet()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.RowHeight = 20;
        var comment = ws.Cell("XFD1").CreateComment();

        ws.Column(1).Delete();
        ws.Row(1).InsertRowsAbove(4);
        Assert.AreSame(comment, ws.Cell("XFC5").GetComment());
        Assert.AreEqual((4, 13, 16384), (comment.Position.Row, comment.Position.RowOffset, comment.Position.Column));

        ws.Column(1).Delete();
        Assert.AreEqual((4, 16383), (comment.Position.Row, comment.Position.Column));

        ws.Column(1).InsertColumnsBefore(2);
        Assert.AreSame(comment, ws.Cell("XFD5").GetComment());
        Assert.AreEqual((4, 16384), (comment.Position.Row, comment.Position.Column));

        // The default position of a cell in the first row starts at the top of the row.
        var second = ws.Cell("B2").CreateComment();
        Assert.AreEqual((1, 13), (second.Position.Row, second.Position.RowOffset));
        ws.Row(1).Delete();
        Assert.AreEqual((1, 0), (second.Position.Row, second.Position.RowOffset));
    }

    [Test]
    [Issue("179")]
    public void Default_row_offset_is_in_the_row_after_a_move()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.RowHeight = 15;
        ws.Row(4).Height = 50;
        ws.Row(8).Height = 50;
        var first = ws.Cell("B5").CreateComment();
        var second = ws.Cell("C9").CreateComment();
        var positionOfUser = ws.Cell("D9").CreateComment();
        positionOfUser.Position.SetRow(20).SetRowOffset(43);

        // The delete moves the row above the second comment with its height.
        ws.Row(4).Delete();
        Assert.AreEqual((3, 8), (first.Position.Row, first.Position.RowOffset));
        Assert.AreEqual((7, 43), (second.Position.Row, second.Position.RowOffset));
        Assert.AreEqual((20, 43), (positionOfUser.Position.Row, positionOfUser.Position.RowOffset));

        // The new row gets the height of the row above it.
        ws.Row(7).InsertRowsBelow(1);
        Assert.AreEqual((8, 43), (second.Position.Row, second.Position.RowOffset));

        // The rows do not move with the cells of a range.
        ws.Range("C1:C6").Delete(XLShiftDeletedCells.ShiftCellsUp);
        Assert.AreSame(second, ws.Cell("C3").GetComment());
        Assert.AreEqual((2, 8), (second.Position.Row, second.Position.RowOffset));
    }

    [Test]
    [Issue("179")]
    public void Default_row_offset_is_in_the_row_after_a_move_of_the_cells_of_a_full_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.RowHeight = 15;
        ws.Row(4).Height = 50;

        // The rows keep their heights, because only the cells move.
        var comment = ws.Cell("B5").CreateComment();
        ws.Range("A3:XFD3").Delete(XLShiftDeletedCells.ShiftCellsUp);
        Assert.AreSame(comment, ws.Cell("B4").GetComment());
        Assert.AreEqual((3, 8), (comment.Position.Row, comment.Position.RowOffset));

        var second = ws.Cell("C5").CreateComment();
        ws.Range("A5:XFD5").InsertRowsAbove(1);
        Assert.AreSame(second, ws.Cell("C6").GetComment());
        Assert.AreEqual(15, ws.Row(5).Height);
        Assert.AreEqual((5, 8), (second.Position.Row, second.Position.RowOffset));
    }

    [Test]
    [Issue("179")]
    public void Copy_of_sheet_copies_position_and_order_of_comment()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var comment = ws.Cell("B2").CreateComment();
        comment.SetZOrder(7).Position.SetRow(10).SetRowOffset(3).SetColumn(8).SetColumnOffset(4);

        var cellCopy = ws.Cell("H50").CopyFrom("B2").GetComment();
        var sheetCopy = ws.CopyTo("Copy").Cell("B2").GetComment();

        Assert.AreEqual((49, 9), (cellCopy.Position.Row, cellCopy.Position.Column));
        Assert.AreEqual((10, 3, 8, 4), (sheetCopy.Position.Row, sheetCopy.Position.RowOffset, sheetCopy.Position.Column, sheetCopy.Position.ColumnOffset));
        Assert.AreEqual(7, sheetCopy.ZOrder);
    }

    [Test]
    [Issue("224")]
    public void Copy_of_cell_gives_the_comment_the_default_position_and_keeps_its_size()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var comment = ws.Cell("A1").CreateComment();
        comment.Position.SetRow(8).SetColumn(5);
        comment.Style.Size.SetHeight(90).Size.SetWidth(40);
        var newComment = ws.Cell("D1").CreateComment();
        var expected = (newComment.Position.Row, newComment.Position.RowOffset, newComment.Position.Column, newComment.Position.ColumnOffset);

        ws.Cell("A1").CopyTo("D1");

        var copy = ws.Cell("D1").GetComment();
        Assert.AreEqual(expected, (copy.Position.Row, copy.Position.RowOffset, copy.Position.Column, copy.Position.ColumnOffset));
        Assert.AreEqual((90, 40), (copy.Style.Size.Height, copy.Style.Size.Width));
    }

    [Test]
    [Issue("179")]
    public void Copy_of_cell_and_of_sheet_copies_author_visibility_and_alternate_text()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var comment = ws.Cell("B2").CreateComment();
        comment.SetAuthor("Joe").SetVisible().AddText("Note");
        comment.Style.Web.SetAlternateText("Alternate");

        var cellCopy = ws.Cell("H50").CopyFrom("B2").GetComment();
        var sheetCopy = ws.CopyTo("Copy").Cell("B2").GetComment();

        Assert.AreEqual(("Joe", true, "Alternate"), (cellCopy.Author, cellCopy.Visible, cellCopy.Style.Web.AlternateText));
        Assert.AreEqual(("Joe", true, "Alternate"), (sheetCopy.Author, sheetCopy.Visible, sheetCopy.Style.Web.AlternateText));
    }
}
