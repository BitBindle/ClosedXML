using System;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The rich text of a cell that gets its value from a formula. A read of the rich text does not change the cell. The first
    /// change replaces the formula of the cell with the rich text.
    /// </summary>
    internal sealed class XLFormulaRichText : XLRichText
    {
        private readonly XLCell _cell;

        /// <summary>
        /// The formula that calculates the value of the cell. <c>null</c> after the first change, because the rich text is then
        /// the content of the cell.
        /// </summary>
        private XLCellFormula? _formula;

        /// <summary>
        /// The cell of the formula at the time of the read. An insert or a delete of cells can move the same formula object. The
        /// value of this cell is then a different part of the result.
        /// </summary>
        private readonly Point _formulaPoint;

        internal XLFormulaRichText(XLCell cell, XLFontFormatValue defaultFont, string text, XLCellFormula formula)
            : base(cell, defaultFont)
        {
            _cell = cell;
            _formula = formula;
            _formulaPoint = cell.GetFormulaPoint(formula);
            if (text.Length > 0)
                AddText(new XLRichString(text, defaultFont, this, Styles, OnStringChanged));
        }

        protected override void OnContentChanged()
        {
            if (_formula is null)
            {
                base.OnContentChanged();
                return;
            }

            // A different object of the same cell or a write can already have removed the formula. Do not write over that content.
            if (!ReferenceEquals(_formula, _cell.GetValueFormula()) || _cell.GetFormulaPoint(_formula) != _formulaPoint)
                throw new InvalidOperationException("The rich text isn't a content of a cell. The formula of the cell changed or moved after the read of the rich text.");

            _cell.ReplaceWithRichText(XLImmutableRichText.Create(this));
            _formula = null;
        }

        protected override void OnRunsSplit()
        {
            // The text and the formats are the same as before, so the formula can stay.
            if (_formula is null)
                base.OnRunsSplit();
        }
    }
}
