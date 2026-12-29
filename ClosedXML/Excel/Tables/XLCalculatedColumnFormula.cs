using System;
using System.Collections.Generic;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The formula that Excel writes to each new row of a table column. The formula changes with the sheet like the formula
    /// of a cell. Its structured references also follow the names of the tables and of the columns.
    /// </summary>
    internal sealed class XLCalculatedColumnFormula
    {
        private readonly XLTableField _field;
        private readonly bool _isArray;

        private string _text;

        /// <summary>
        /// The formula that all data cells have without a change by the user. It is empty if no cell has a formula. It is
        /// <c>null</c> if the cells have different formulas.
        /// </summary>
        private string? _cellText;

        /// <summary>
        /// The cell that the relative references of both texts belong to.
        /// </summary>
        private Point _origin;

        /// <summary>
        /// Must the next shift read the formulas of the data cells again? A shift can remove cells from the column and leave
        /// cells with only one formula. This is not a new formula from the user.
        /// </summary>
        private bool _readCellsAfterShift;

        private XLCalculatedColumnFormula(XLTableField field, Point origin, string text, bool isArray, string? cellText)
        {
            _field = field;
            _origin = origin;
            _text = text;
            _isArray = isArray;
            _cellText = cellText;
        }

        private XLTable Table => _field.OwnerTable;

        /// <summary>
        /// Create the formula of a loaded table.
        /// </summary>
        /// <param name="field">The field of the formula.</param>
        /// <param name="text">The A1 formula of the file. Its relative references belong to the first data cell.</param>
        /// <param name="isArray">Is the formula an array formula?</param>
        internal static XLCalculatedColumnFormula Create(XLTableField field, string text, bool isArray)
        {
            var origin = field.FirstDataPoint;
            return new XLCalculatedColumnFormula(field, origin, text, isArray, GetCellText(field.OwnerTable, GetDataRows(field), origin));
        }

        /// <summary>
        /// Create the formula that all data cells of the column have.
        /// </summary>
        /// <returns>The formula, or <c>null</c> if a data cell has no formula or a different formula.</returns>
        internal static XLCalculatedColumnFormula? CreateFromCells(XLTableField field)
        {
            var origin = field.FirstDataPoint;
            var firstCell = field.OwnerTable.Worksheet.Cell(origin.Row, origin.Column);
            if (!firstCell.HasFormula || GetCellText(field.OwnerTable, GetDataRows(field), origin) is not { Length: > 0 } text)
                return null;

            return new XLCalculatedColumnFormula(field, origin, text, firstCell.HasDynamicFormula || firstCell.HasArrayFormula, text);
        }

        /// <summary>
        /// Write the formula to data cells of the column. A formula that the parser can't read keeps the references of its cell,
        /// so the method does not write it to a different cell.
        /// </summary>
        /// <param name="firstRow">The first row that gets the formula.</param>
        /// <param name="lastRow">The last row that gets the formula.</param>
        /// <param name="onlyBlankCells">Do cells with a value or a formula keep it?</param>
        internal void WriteTo(int firstRow, int lastRow, bool onlyBlankCells = false)
        {
            if (!IsParsable(_text, _origin))
                return;

            var sheet = Table.Worksheet;
            var converter = new TextConverter();
            var formulaR1C1 = converter.ToR1C1(_text, _origin);

            var isLegacyArray = _isArray && HasLegacyArrays(sheet, firstRow);
            var source = GetFormulaAbove(firstRow, formulaR1C1, converter);
            for (var row = firstRow; row <= lastRow; ++row)
            {
                var cell = sheet.Cell(row, _origin.Column);
                if (onlyBlankCells && !cell.IsEmpty(XLCellsUsedOptions.Contents))
                    continue;

                var text = converter.ToA1(formulaR1C1, cell.Point);
                if (isLegacyArray)
                    cell.WriteArrayFormulaA1(text, source);
                else if (source is { Type: FormulaType.Normal } && source.IsDynamic == _isArray)
                    cell.WriteCopiedFormulaA1(source, text);
                else if (_isArray)
                    cell.WriteDynamicFormulaA1(text);
                else
                    cell.WriteFormulaA1(text);
            }
        }

        /// <summary>
        /// Get the formula of the nearest data cell above a row that has the formula of the column. The file of the table does
        /// not have the attributes <c>ca</c> and <c>aca</c> for the column, so only the cells have them.
        /// </summary>
        private XLCellFormula? GetFormulaAbove(int row, string formulaR1C1, TextConverter converter)
        {
            if (row <= _field.FirstDataPoint.Row)
                return null;

            var formulas = Table.Worksheet.Internals.CellsCollection.FormulaSlice;
            using var points = formulas.GetEnumerator(new Area(_field.FirstDataPoint.Row, _origin.Column, row - 1, _origin.Column), reverse: true);
            while (points.MoveNext())
            {
                if (formulas.Get(points.Current) is { } formula && converter.ToR1C1(formula.A1, points.Current) == formulaR1C1)
                    return formula;
            }

            return null;
        }

        /// <summary>
        /// Do the cells above a row have array formulas and not dynamic array formulas? A file has the same mark for the two types,
        /// so the first one of these formulas in the column has the answer. A column without them gets array formulas, because each
        /// of them always fits in its cell. A table blocks the spill of a dynamic array formula.
        /// </summary>
        private bool HasLegacyArrays(XLWorksheet sheet, int endRow)
        {
            for (var row = _field.FirstDataPoint.Row; row < endRow; ++row)
            {
                var cell = sheet.Cell(row, _origin.Column);
                if (cell.HasDynamicFormula)
                    return false;

                if (cell.HasArrayFormula)
                    return true;
            }

            return true;
        }

        /// <summary>
        /// Get the formula for the field of a copy of the table. The copy has the same cells in a different sheet.
        /// </summary>
        /// <param name="copy">The field of the copy.</param>
        internal XLCalculatedColumnFormula CopyTo(XLTableField copy)
        {
            var source = Table.Worksheet.Workbook;
            var target = copy.OwnerTable.Worksheet.Workbook;
            var cellText = _cellText is null ? null : source.GetFormulaForCopy(_cellText, target);
            return new XLCalculatedColumnFormula(copy, _origin, source.GetFormulaForCopy(_text, target), _isArray, cellText);
        }

        /// <summary>
        /// Change the references after an insert or a delete of cells. Call the method before the table gets its new area.
        /// </summary>
        internal void Shift(XLCellShift shift)
        {
            // The cells already have their new places, but the table has its old area.
            (int First, int Last)? newRows = null;
            var readCells = _readCellsAfterShift && Table.RangeAddress.IsValid;
            _readCellsAfterShift = false;
            if (readCells && GetDataRows(_field) is { } rows &&
                shift.Apply(new Area(rows.First, Table.Area.LeftColumn, rows.Last, Table.Area.RightColumn)) is { } newArea)
            {
                newRows = (newArea.TopRow, newArea.BottomRow);
            }

            if (shift.Sheet == Table.Worksheet && Table.RangeAddress.IsValid)
                MoveOriginOutOf(shift);

            var visitor = shift.CreateVisitor();
            _text = Modify(_text, _field, _origin, visitor);
            if (_cellText is not null)
                _cellText = Modify(_cellText, _field, _origin, visitor);

            // If only a part of the rows moves to the left or to the right, the field stays in its column.
            var isOriginMoved = shift.Sheet == Table.Worksheet && (shift.IsRowShift || !Table.RangeAddress.IsValid || Table.IsMovedBy(shift));
            if (isOriginMoved && shift.Apply(new Area(_origin)) is { } newOrigin)
                _origin = newOrigin.FirstPoint;

            if (readCells)
                ReadCellsAfterRemoval(newRows);
        }

        /// <summary>
        /// Change the formula after the table gets a new area. The area does not have to contain the old origin.
        /// </summary>
        internal void OnResized()
        {
            MoveOriginTo(new Point(_field.FirstDataPoint.Row, _origin.Column));
            ReadCellsAfterRemoval(GetDataRows(_field));
        }

        /// <summary>
        /// Read the formula of the data cells after a change that can remove cells from the column. The cells that stay can
        /// have only one formula. This is not a new formula from the user.
        /// </summary>
        private void ReadCellsAfterRemoval((int First, int Last)? dataRows)
        {
            // The change can also add blank cells. They do not change the formula of the other cells.
            _cellText = GetCellText(Table, dataRows, _origin) ?? _cellText;
        }

        /// <summary>
        /// Change the references after a rename, a move or a delete of a sheet, or after a new name of a copied table.
        /// </summary>
        internal void ChangeNames(IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor)
        {
            _text = Modify(_text, _field, _origin, visitor);
            if (_cellText is not null)
                _cellText = Modify(_cellText, _field, _origin, visitor);
        }

        /// <summary>
        /// Change the names of the tables, of the fields and of the defined names. The cells of the column use the same rename, so the formula of the
        /// column and the formulas of the cells stay equal.
        /// </summary>
        internal void RenameReferences(XLReferenceRename rename)
        {
            _text = rename.Rename(_text, Table);
            if (_cellText is not null)
                _cellText = rename.Rename(_cellText, Table);
        }

        /// <summary>
        /// Move the formula with its field after a change of the position of the field in the table.
        /// </summary>
        internal void MoveToField()
        {
            MoveOriginTo(new Point(_origin.Row, _field.FirstDataPoint.Column));
        }

        /// <summary>
        /// Get the formula of the column after the changes of the data cells. If the user gave all data cells a new formula,
        /// it is the formula of the column.
        /// </summary>
        /// <param name="isBeforeRemoval">Will a shift follow that can remove cells from the column?</param>
        /// <returns>The formula, or <c>null</c> if the user removed the formulas of all data cells.</returns>
        internal XLCalculatedColumnFormula? ReadCells(bool isBeforeRemoval)
        {
            var formula = this;
            var cellText = GetCellText(Table, GetDataRows(_field), _origin);
            if (cellText is not null && !IsFormulaOfCells(cellText))
            {
                if (cellText.Length == 0)
                    return null;

                var firstCell = Table.Worksheet.Cell(_field.FirstDataPoint.Row, _origin.Column);
                formula = new XLCalculatedColumnFormula(_field, _origin, cellText, firstCell.HasDynamicFormula || firstCell.HasArrayFormula, cellText);
            }

            formula._readCellsAfterShift = isBeforeRemoval;
            return formula;
        }

        private bool IsFormulaOfCells(string cellText)
        {
            if (_cellText is null)
                return false;

            if (cellText == _cellText)
                return true;

            if (cellText.Length == 0 || _cellText.Length == 0)
                return false;

            var converter = new TextConverter();
            return converter.ToR1C1(cellText, _origin) == converter.ToR1C1(_cellText, _origin);
        }

        /// <summary>
        /// Get the A1 formula for the first data cell.
        /// </summary>
        internal (string Text, bool IsArray) GetFormula()
        {
            var firstPoint = _field.FirstDataPoint;
            return (MoveText(_text, _origin, firstPoint), _isArray);
        }

        /// <summary>
        /// A delete can remove the cell of the origin, but not the formula. A part of the rows can also move out of the
        /// column. A shift of only some columns moves the origin, but not each cell that the formula uses. Thus use a data
        /// row that the change does not move, or a row that the change does not remove. If a delete removes all data rows, use
        /// a row outside the deleted rows.
        /// </summary>
        private void MoveOriginOutOf(XLCellShift shift)
        {
            if (shift.Area.TopRow > _origin.Row || GetDataRows(_field) is not { } rows)
                return;

            var isRemoved = shift.IsRowShift
                ? !shift.IsInsert && shift.Apply(new Area(_origin)) is null
                : shift.Area.BottomRow >= _origin.Row;
            if (shift.Area.TopRow > rows.First)
                MoveOriginTo(new Point(rows.First, _origin.Column));
            else if (isRemoved && shift.Area.BottomRow < rows.Last)
                MoveOriginTo(new Point(shift.Area.BottomRow + 1, _origin.Column));
            else if (isRemoved && shift.IsRowShift)
                MoveOriginTo(new Point(shift.Area.TopRow > 1 ? shift.Area.TopRow - 1 : shift.Area.BottomRow + 1, _origin.Column));
        }

        /// <summary>
        /// Get the data rows of the table, or <c>null</c> if the table has no data row.
        /// </summary>
        private static (int First, int Last)? GetDataRows(XLTableField field)
        {
            var table = field.OwnerTable;
            var firstRow = field.FirstDataPoint.Row;
            var lastRow = table.ShowTotalsRow ? table.Area.BottomRow - 1 : table.Area.BottomRow;
            return firstRow <= lastRow ? (firstRow, lastRow) : null;
        }

        private void MoveOriginTo(Point newOrigin)
        {
            _text = MoveText(_text, _origin, newOrigin);
            if (_cellText is not null)
                _cellText = MoveText(_cellText, _origin, newOrigin);

            _origin = newOrigin;
        }

        /// <summary>
        /// Get the formula of all data cells in the column of the <paramref name="origin"/>. A change of the columns can
        /// come before the change of the field, so the method does not use the position of the field.
        /// </summary>
        /// <returns>
        /// The formula for the <paramref name="origin"/>. It is empty if no cell has a formula. It is <c>null</c> if the
        /// formulas are different.
        /// </returns>
        private static string? GetCellText(XLTable table, (int First, int Last)? dataRows, Point origin)
        {
            if (dataRows is not { } rows)
                return string.Empty;

            var dataCells = new Area(rows.First, origin.Column, rows.Last, origin.Column);
            var blankCount = dataCells.Height;
            string? firstFormula = null;
            var converter = new TextConverter();
            XLRowFormulaPattern? pattern = null;
            using var enumerator = table.Worksheet.Internals.CellsCollection.FormulaSlice.GetForwardEnumerator(dataCells);
            while (enumerator.MoveNext())
            {
                if (enumerator.Current is not { } formula)
                    continue;

                --blankCount;
                var point = enumerator.Point;
                if (pattern is not null && pattern.IsMatch(formula.A1, point.Row))
                    continue;

                var formulaR1C1 = converter.ToR1C1(formula.A1, point);
                if (firstFormula is null)
                {
                    firstFormula = formulaR1C1;
                    pattern = CreatePattern(formulaR1C1, point);
                }
                else if (formulaR1C1 != firstFormula)
                {
                    return null;
                }
            }

            if (firstFormula is null)
                return string.Empty;

            return blankCount == 0 ? converter.ToA1(firstFormula, origin) : null;

            XLRowFormulaPattern? CreatePattern(string formulaR1C1, Point point)
            {
                var otherPoint = new Point(point.Row < XLHelper.MaxRowNumber ? point.Row + 1 : point.Row - 1, point.Column);
                return XLRowFormulaPattern.Create(
                    converter.ToA1(formulaR1C1, point), point.Row,
                    converter.ToA1(formulaR1C1, otherPoint), otherPoint.Row);
            }
        }

        /// <summary>
        /// Get the text that the formula has in a different cell.
        /// </summary>
        private static string MoveText(string text, Point origin, Point newOrigin)
        {
            if (origin == newOrigin || text.Length == 0)
                return text;

            var converter = new TextConverter();
            return converter.ToA1(converter.ToR1C1(text, origin), newOrigin);
        }

        private static bool IsParsable(string text, Point origin)
        {
            try
            {
                XLCellFormula.GetFormula(text, FormulaConversionType.A1ToR1C1, origin);
                return true;
            }
            catch (ParsingException)
            {
                return false;
            }
        }

        private static string Modify(string text, XLTableField field, Point origin, IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor)
        {
            return text.Length == 0 || !SheetRangeEndVisitor.CanChange(visitor, text) ? text : XLCellFormula.ShiftText(text, field.OwnerTable.Worksheet.Name, origin, visitor);
        }

        /// <summary>
        /// Converts formulas to R1C1 and back. The conversion of the parser writes the structured references again. For
        /// example, it changes <c>T[[A]:[A]]</c> to <c>T[A]</c>. A user writes the first form to keep the column when Excel fills
        /// the cells to the right. So a name replaces each structured reference during the conversion. The same text always gets the same
        /// name, so the R1C1 texts of one converter are equal only if the structured references are equal.
        /// </summary>
        private sealed class TextConverter
        {
            // The number is random, so no formula of a user has the name.
            private const string NamePrefix = "_ClosedXML.Reference.5d0c1f7e93a84b26.";

            private readonly Dictionary<string, string> _names = new();
            private readonly Dictionary<string, string> _references = new();

            internal string ToR1C1(string formulaA1, Point origin)
            {
                var text = formulaA1.Contains('[') ? Replace(formulaA1, origin, new HideVisitor(this)) : formulaA1;
                return Convert(text, FormulaConversionType.A1ToR1C1, origin);
            }

            internal string ToA1(string formulaR1C1, Point origin)
            {
                var text = Convert(formulaR1C1, FormulaConversionType.R1C1ToA1, origin);
                return _references.Count > 0 ? Replace(text, origin, new ShowVisitor(this)) : text;
            }

            private static string Convert(string text, FormulaConversionType type, Point origin)
            {
                try
                {
                    return XLCellFormula.GetFormula(text, type, origin);
                }
                catch (ParsingException)
                {
                    // The parser cannot find the references of an unparsable formula. The formula stays the same.
                    return text;
                }
            }

            private static string Replace(string text, Point origin, CopyVisitor visitor)
            {
                return XLCellFormula.ShiftText(text, string.Empty, origin, visitor);
            }

            private string GetName(string reference)
            {
                if (_names.TryGetValue(reference, out var name))
                    return name;

                name = NamePrefix + _names.Count;
                _names.Add(reference, name);
                _references.Add(name, reference);
                return name;
            }

            /// <summary>
            /// Replaces the structured references with names.
            /// </summary>
            private sealed class HideVisitor(TextConverter converter) : CopyVisitor
            {
                public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
                {
                    return Hide(ctx, range);
                }

                public override TransformedSymbol StructureReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
                {
                    return Hide(ctx, range);
                }

                public override TransformedSymbol ExternalStructureReference(ModContext ctx, SymbolRange range, int workbookIndex, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
                {
                    return Hide(ctx, range);
                }

                private TransformedSymbol Hide(ModContext ctx, SymbolRange range)
                {
                    return TransformedSymbol.ToText(ctx.Formula, range, converter.GetName(ctx.Formula[range.Start..range.End]));
                }
            }

            /// <summary>
            /// Replaces the names with the structured references.
            /// </summary>
            private sealed class ShowVisitor(TextConverter converter) : CopyVisitor
            {
                public override TransformedSymbol Name(ModContext ctx, SymbolRange range, ReadOnlySpan<char> name)
                {
                    return converter._references.TryGetValue(name.ToString(), out var reference)
                        ? TransformedSymbol.ToText(ctx.Formula, range, reference + ctx.Formula[(range.Start + name.Length)..range.End])
                        : base.Name(ctx, range, name);
                }
            }
        }
    }
}
