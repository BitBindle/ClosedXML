using System;
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    internal class XLComment : XLFormattedText<IXLComment>, IXLComment
    {
        private XLCell _cell;

        private static XLFontFormatValue DefaultCommentFont
        {
            get
            {
                // MS Excel uses Tahoma 9 Swiss no matter what current style font
                var defaultCommentFont = XLFontFormatValue.Default with
                {
                    Name = "Tahoma",
                    Size = XLFontSize.FromPoints(9),
                    Family = XLFontFamilyNumberingValues.Swiss,
                    Color = XLColor.Black
                };

                return defaultCommentFont;
            }
        }

        private XLComment(XLCell cell, XLFontFormatValue defaultFont, XLWorkbookStyles styles, XLFontFormatValue? phoneticsFont, IXLDrawingStyle? style, int? shapeId)
            : base(defaultFont, styles)
        {
            if (phoneticsFont is not null)
            {
                Debug.Assert(styles.Fonts.ContainsValue(phoneticsFont));
                Phonetics = new XLPhonetics(phoneticsFont, defaultFont, styles, OnContentChanged);
            }

            Initialize(cell, style, shapeId);
        }

        #region IXLComment Members

        public String Author { get; set; }

        public IXLComment SetAuthor(String value)
        {
            Author = value;
            return this;
        }

        public IXLRichString AddSignature()
        {
            AddText(Author + ":").SetBold();
            return AddText("\n");
        }

        public void Delete()
        {
            // The sheet does not have this comment, if the cell was deleted or got another comment.
            // The method of the cell deletes the comments of all cells of a merged range.
            if (ReferenceEquals(_cell.SliceComment, this))
                _cell.SliceComment = null;
        }

        #endregion IXLComment Members

        #region IXLDrawing

        public Int32 ShapeId { get; internal set; }
        public Boolean Visible { get; set; }

        public IXLComment SetVisible()
        {
            Visible = true;
            return this;
        }

        public IXLComment SetVisible(Boolean hidden)
        {
            Visible = hidden;
            return this;
        }

        public IXLDrawingPosition Position { get; private set; }

        public Int32 ZOrder { get; set; }

        public IXLComment SetZOrder(Int32 zOrder)
        {
            ZOrder = zOrder;
            return this;
        }

        public IXLDrawingStyle Style { get; private set; }

        #endregion IXLDrawing

        internal static XLComment Create(XLCell cell, int? shapeId)
        {
            var styles = cell.Worksheet.Workbook.Styles;
            var defaultFont = styles.RegisterFontFormat(DefaultCommentFont);
            return new XLComment(cell, defaultFont, styles, null, null, shapeId);
        }

        internal static XLComment CreateAsCopy(XLCell targetCell, XLCell sourceCell, XLComment originalComment)
        {
            // source cell could be from different workbook, so register formats
            var styles = targetCell.Worksheet.Workbook.Styles;
            var defaultFont = styles.RegisterFontFormat(sourceCell.GetFormat().Font);
            var phoneticsFont = originalComment.HasPhonetics
                ? styles.RegisterFontFormat(XLFontFormatValue.FromFontBase(originalComment.Phonetics, styles))
                : null;
            var comment = new XLComment(targetCell, defaultFont, styles, phoneticsFont, originalComment.Style, null);

            foreach (XLRichString rt in originalComment)
                comment.AddText(rt.Text, rt);

            comment.Author = originalComment.Author;
            comment.Visible = originalComment.Visible;

            // A copy at the same address looks the same. A copy at another address gets the default position.
            if (targetCell.Point == sourceCell.Point)
            {
                comment.ZOrder = originalComment.ZOrder;
                comment.Position
                    .SetRow(originalComment.Position.Row)
                    .SetRowOffset(originalComment.Position.RowOffset)
                    .SetColumn(originalComment.Position.Column)
                    .SetColumnOffset(originalComment.Position.ColumnOffset);
            }

            if (originalComment.HasPhonetics)
            {
                var originalPhonetics = originalComment.Phonetics;
                var phonetics = comment.Phonetics;
                phonetics.Type = originalPhonetics.Type;
                phonetics.Alignment = originalPhonetics.Alignment;
                foreach (var phonetic in originalPhonetics)
                    phonetics.Add(phonetic.Text, phonetic.Start, phonetic.End);
            }

            return comment;
        }

        /// <summary>
        /// Set the cell of the comment after the cell moved in the sheet.
        /// </summary>
        /// <remarks>
        /// The default position moves with the cell for each <see cref="IXLDrawingProperties.Positioning"/>. Another
        /// position stays if the positioning is <see cref="XLDrawingAnchor.Absolute"/>.
        /// </remarks>
        /// <param name="cell">The new cell.</param>
        /// <param name="areRowsMoved">Do the rows move with the cell? They do not have their new heights during the move.</param>
        internal void MoveTo(XLCell cell, Boolean areRowsMoved)
        {
            if (cell.Point == _cell.Point)
                return;

            var rowShift = cell.Point.Row - _cell.Point.Row;
            var columnShift = cell.Point.Column - _cell.Point.Column;

            // Do not compare the offsets. A save rounds them, and the default row offset depends on the height of a row.
            var hasDefaultPosition = HasDefaultPosition();
            var wasInFirstRow = _cell.Point.Row == XLHelper.MinRowNumber;
            _cell = cell;

            if (hasDefaultPosition)
            {
                // At the edge of the sheet, the distance between the cell and the default position is different.
                (Position.Row, Position.Column) = GetDefaultPosition(cell.Point);
                if (wasInFirstRow || cell.Point.Row == XLHelper.MinRowNumber)
                    Position.RowOffset = GetDefaultRowOffset(cell);
                else if (!areRowsMoved)
                    LimitDefaultRowOffset();
            }
            else if (Style.Properties.Positioning != XLDrawingAnchor.Absolute)
            {
                Position.Row = Math.Clamp(Position.Row + rowShift, XLHelper.MinRowNumber, XLHelper.MaxRowNumber);
                Position.Column = Math.Clamp(Position.Column + columnShift, XLHelper.MinColumnNumber, XLHelper.MaxColumnNumber);
            }
        }

        /// <summary>
        /// Set the default row offset again, if the comment has the default position and its row is too small for the offset.
        /// </summary>
        internal void LimitDefaultRowOffset()
        {
            if (HasDefaultPosition() && Position.RowOffset > GetRowHeight(_cell.Worksheet, Position.Row))
                Position.RowOffset = GetDefaultRowOffset(_cell);
        }

        private Boolean HasDefaultPosition()
        {
            return (Position.Row, Position.Column) == GetDefaultPosition(_cell.Point);
        }

        /// <summary>
        /// Gets the row and the column of the default position: one row above the cell and one column to the right.
        /// </summary>
        private static (Int32 Row, Int32 Column) GetDefaultPosition(Point cell)
        {
            return (Math.Max(cell.Row - 1, XLHelper.MinRowNumber), Math.Min(cell.Column + 1, XLHelper.MaxColumnNumber));
        }

        /// <summary>
        /// Gets the offset of the default position from the top of its row. The first row has no row above it.
        /// </summary>
        private static Double GetDefaultRowOffset(XLCell cell)
        {
            var rowAbove = cell.Point.Row - 1;
            if (rowAbove < XLHelper.MinRowNumber)
                return 0;

            return Math.Max(0, GetRowHeight(cell.Worksheet, rowAbove) - 7);
        }

        private static Double GetRowHeight(XLWorksheet sheet, Int32 rowNumber)
        {
            return sheet.Internals.RowsCollection.TryGetValue(rowNumber, out var row) ? row.Height : sheet.RowHeight;
        }

        [MemberNotNull(nameof(_cell), nameof(Author), nameof(Position), nameof(Style))]
        private void Initialize(XLCell cell, IXLDrawingStyle? style, int? shapeId)
        {
            style ??= XLDrawingStyle.DefaultCommentStyle;

            Author = cell.Worksheet.Author;
            Style = new XLDrawingStyle();
            var (defaultRow, defaultColumn) = GetDefaultPosition(cell.Point);
            Position = new XLDrawingPosition
            {
                Column = defaultColumn,
                ColumnOffset = 2,
                Row = defaultRow,
                RowOffset = GetDefaultRowOffset(cell)
            };

            ZOrder = cell.Worksheet.ZOrder++;
            Style
                .Margins.SetLeft(style.Margins.Left)
                .Margins.SetRight(style.Margins.Right)
                .Margins.SetTop(style.Margins.Top)
                .Margins.SetBottom(style.Margins.Bottom)
                .Margins.SetAutomatic(style.Margins.Automatic)
                .Size.SetHeight(style.Size.Height)
                .Size.SetWidth(style.Size.Width)
                .ColorsAndLines.SetLineColor(style.ColorsAndLines.LineColor)
                .ColorsAndLines.SetFillColor(style.ColorsAndLines.FillColor)
                .ColorsAndLines.SetLineDash(style.ColorsAndLines.LineDash)
                .ColorsAndLines.SetLineStyle(style.ColorsAndLines.LineStyle)
                .ColorsAndLines.SetLineWeight(style.ColorsAndLines.LineWeight)
                .ColorsAndLines.SetFillTransparency(style.ColorsAndLines.FillTransparency)
                .ColorsAndLines.SetLineTransparency(style.ColorsAndLines.LineTransparency)
                .Alignment.SetHorizontal(style.Alignment.Horizontal)
                .Alignment.SetVertical(style.Alignment.Vertical)
                .Alignment.SetDirection(style.Alignment.Direction)
                .Alignment.SetOrientation(style.Alignment.Orientation)
                .Alignment.SetAutomaticSize(style.Alignment.AutomaticSize)
                .Properties.SetPositioning(style.Properties.Positioning)
                .Protection.SetLocked(style.Protection.Locked)
                .Protection.SetLockText(style.Protection.LockText)
                .Web.SetAlternateText(style.Web.AlternateText);

            _cell = cell;
            ShapeId = shapeId ?? cell.Worksheet.Workbook.ShapeIdManager.GetNext();
        }
    }
}
