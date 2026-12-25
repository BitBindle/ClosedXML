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

            KeepContent();
        }

        protected override void OnContentChanged()
        {
            if (_formula is not null && ReferenceEquals(_formula, _cell.GetValueFormula()) && _cell.GetFormulaPoint(_formula) == _formulaPoint)
                ReplaceContent();
            else
                base.OnContentChanged(); // A different object of the same cell or a write can already have removed the formula.

            _formula = null;
        }
    }
}
