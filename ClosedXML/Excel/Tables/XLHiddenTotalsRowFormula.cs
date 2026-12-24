using System;
using System.Collections.Generic;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Extensions;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The custom formula of a totals cell that the sheet does not have now. The formula changes with the sheet like the
    /// formula of a cell. Its references to the totals row refer to the new totals row when the row appears again.
    /// </summary>
    internal sealed class XLHiddenTotalsRowFormula
    {
        private readonly XLTable _table;

        /// <summary>
        /// The formula of the deleted cell. It gives the type of the formula.
        /// </summary>
        private readonly XLCellFormula _formula;

        /// <summary>
        /// The references that include the totals row. The key is the name that replaces the reference in the text.
        /// </summary>
        private readonly Dictionary<string, TotalsRowReference> _references;

        private string _text;

        private XLHiddenTotalsRowFormula(XLTable table, XLCellFormula formula, Dictionary<string, TotalsRowReference> references, string text)
        {
            _table = table;
            _formula = formula;
            _references = references;
            _text = text;
        }

        /// <summary>
        /// Keep the formula of a totals cell. Call the method before the delete of the cell.
        /// </summary>
        /// <param name="table">The table that shows the totals row.</param>
        /// <param name="totalsCell">A cell of the totals row.</param>
        /// <returns>The formula, or <c>null</c> if the cell has no formula.</returns>
        internal static XLHiddenTotalsRowFormula? Create(XLTable table, XLCell totalsCell)
        {
            if (totalsCell.Formula is not { Type: FormulaType.Normal or FormulaType.Array } formula)
                return null;

            var references = new Dictionary<string, TotalsRowReference>(XLHelper.NameComparer);
            var text = Modify(formula.A1, table, new HideVisitor(table.Area, references));
            return new XLHiddenTotalsRowFormula(table, formula, references, text);
        }

        /// <summary>
        /// Get the same formula for a table with the same area in a different sheet.
        /// </summary>
        internal XLHiddenTotalsRowFormula CopyTo(XLTable table)
        {
            var references = new Dictionary<string, TotalsRowReference>(XLHelper.NameComparer);
            foreach (var (name, reference) in _references)
                references.Add(name, reference.Copy());

            return new XLHiddenTotalsRowFormula(table, _formula, references, _text);
        }

        /// <summary>
        /// Change the references after a change of a sheet.
        /// </summary>
        internal void ModifyReferences(IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor)
        {
            _text = Modify(_text, _table, visitor);
            foreach (var reference in _references.Values)
                reference.ModifyParts(text => Modify(text, _table, visitor));
        }

        /// <summary>
        /// Use the rows of the new table area. An insert or a delete of columns must include all these rows.
        /// </summary>
        internal void SetTableRows(Area tableArea)
        {
            foreach (var reference in _references.Values)
                reference.SetTableRows(tableArea);
        }

        /// <summary>
        /// Write the formula to the cell of the new totals row.
        /// </summary>
        internal void WriteTo(XLCell totalsCell)
        {
            var text = Modify(_text, _table, new ShowVisitor(totalsCell.Point.Row, _references));
            if (_formula.Type == FormulaType.Array)
                totalsCell.Worksheet.SetArrayFormula(XLCellFormula.Array(text, new Area(totalsCell.Point), _formula.AlwaysCalculateArray));
            else if (_formula.IsDynamic)
                totalsCell.SetDynamicFormulaA1(text);
            else
                totalsCell.FormulaA1 = text;
        }

        // The text is an A1 formula, thus its references do not need the position of the cell.
        private static string Modify(string text, XLTable table, IAstFactory<TransformedSymbol, TransformedSymbol, ModContext> visitor)
        {
            return XLCellFormula.ShiftText(text, table.Worksheet.Name, new Point(1, 1), visitor);
        }

        /// <summary>
        /// A reference that includes the totals row. The sheet does not have that row now. Thus the reference has one
        /// part for its columns, one for its rows above the totals row and one for its rows below.
        /// </summary>
        private sealed class TotalsRowReference
        {
            private readonly ReferenceArea _reference;
            private readonly bool _hasSheet;
            private string _columns;
            private string? _above;
            private string? _below;

            internal TotalsRowReference(ReferenceArea reference, bool hasSheet, Area tableArea)
            {
                _reference = reference;
                _hasSheet = hasSheet;
                var area = reference.ToAreaFromA1();
                var totalsRow = tableArea.BottomRow;
                _columns = new Area(tableArea.TopRow, area.LeftColumn, totalsRow - 1, area.RightColumn).ToString();
                if (area.TopRow < totalsRow)
                    _above = new Area(area.TopRow, area.LeftColumn, totalsRow - 1, area.RightColumn).ToString();
                if (area.BottomRow > totalsRow)
                    _below = new Area(totalsRow + 1, area.LeftColumn, area.BottomRow, area.RightColumn).ToString();
            }

            internal TotalsRowReference Copy() => (TotalsRowReference)MemberwiseClone();

            internal void ModifyParts(Func<string, string> modify)
            {
                _columns = modify(_columns);
                _above = _above is null ? null : modify(_above);
                _below = _below is null ? null : modify(_below);
            }

            internal void SetTableRows(Area tableArea)
            {
                if (Area.TryParse(_columns, out var columns))
                    _columns = new Area(tableArea.TopRow, columns.LeftColumn, tableArea.BottomRow, columns.RightColumn).ToString();
            }

            /// <summary>
            /// Get the text of the reference for the new totals row. A deleted part has the text of the error.
            /// </summary>
            internal string GetText(int totalsRow, string sheetName)
            {
                if (!Area.TryParse(_columns, out var columns))
                    return XLHelper.RefError;

                var topRow = Area.TryParse(_above, out var above) ? Math.Min(above.TopRow, totalsRow) : totalsRow;
                var bottomRow = Area.TryParse(_below, out var below) ? Math.Max(below.BottomRow, totalsRow) : totalsRow;
                return _reference
                    .WithArea(new Area(topRow, columns.LeftColumn, bottomRow, columns.RightColumn))
                    .GetDisplayStringA1(_hasSheet ? sheetName : null);
            }
        }

        /// <summary>
        /// Replaces the references that include the totals row with names. No insert or delete changes a name.
        /// </summary>
        private sealed class HideVisitor : CopyVisitor
        {
            private readonly Area _tableArea;
            private readonly Dictionary<string, TotalsRowReference> _references;

            internal HideVisitor(Area tableArea, Dictionary<string, TotalsRowReference> references)
            {
                _tableArea = tableArea;
                _references = references;
            }

            public override TransformedSymbol Reference(ModContext ctx, SymbolRange range, ReferenceArea reference)
            {
                return Replace(ctx, range, reference, false);
            }

            public override TransformedSymbol SheetReference(ModContext ctx, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
            {
                return XLHelper.SheetNameEquals(sheet, ctx.Sheet)
                    ? Replace(ctx, range, reference, true)
                    : base.SheetReference(ctx, range, sheet, reference);
            }

            private TransformedSymbol Replace(ModContext ctx, SymbolRange range, ReferenceArea reference, bool hasSheet)
            {
                if (reference.IsColumnSpan() || reference.IsRowSpan() || !IsChangedByDelete(reference.ToAreaFromA1()))
                    return TransformedSymbol.CopyOriginal(ctx.Formula, range);

                var name = $"_ClosedXML.TotalsRow.{_references.Count}";
                _references.Add(name, new TotalsRowReference(reference, hasSheet, _tableArea));
                return TransformedSymbol.ToText(ctx.Formula, range, name);
            }

            /// <summary>
            /// Does the delete of the totals row remove cells of the area and change the area? An area with more rows and
            /// with columns that the table does not have stays the same, because only a part of it moves up.
            /// </summary>
            private bool IsChangedByDelete(Area area)
            {
                var totalsRow = _tableArea.SliceFromBottom(1);
                if (area.Intersect(totalsRow) is null)
                    return false;

                var isInColumns = area.LeftColumn >= totalsRow.LeftColumn && area.RightColumn <= totalsRow.RightColumn;
                return isInColumns || area.Height == 1;
            }
        }

        /// <summary>
        /// Replaces the names with the references to the new totals row.
        /// </summary>
        private sealed class ShowVisitor : CopyVisitor
        {
            private readonly int _totalsRow;
            private readonly Dictionary<string, TotalsRowReference> _references;

            internal ShowVisitor(int totalsRow, Dictionary<string, TotalsRowReference> references)
            {
                _totalsRow = totalsRow;
                _references = references;
            }

            public override TransformedSymbol Name(ModContext ctx, SymbolRange range, ReadOnlySpan<char> name)
            {
                return _references.TryGetValue(name.ToString(), out var reference)
                    ? TransformedSymbol.ToText(ctx.Formula, range, reference.GetText(_totalsRow, ctx.Sheet))
                    : base.Name(ctx, range, name);
            }
        }
    }
}
