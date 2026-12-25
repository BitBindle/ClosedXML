using System.Collections.Generic;
using ClosedXML.Parser;

namespace ClosedXML.Excel
{
    /// <summary>
    /// New names of tables or of the fields of a table. The structured references of all formulas get the new names in one pass.
    /// </summary>
    internal abstract class XLReferenceRename
    {
        /// <summary>
        /// The new texts of the parsed formulas. The cells of a column often have the same text.
        /// </summary>
        private readonly Dictionary<(string Formula, bool IsInTable), string> _renamedFormulas = new();

        /// <summary>
        /// Do the formulas with the new names have the same results as before?
        /// </summary>
        internal virtual bool KeepsResults => false;

        /// <summary>
        /// Does the formula of the cell stay the same? A total can already have the new names.
        /// </summary>
        internal virtual bool KeepsFormula(XLWorksheet sheet, Point point) => false;

        /// <summary>
        /// Get the formula of a cell or of a rule with the new names.
        /// </summary>
        /// <param name="formula">The A1 formula.</param>
        /// <param name="sheet">The sheet of the formula.</param>
        /// <param name="point">The cell of the formula.</param>
        internal string Rename(string formula, XLWorksheet sheet, Point point) => Rename(formula, IsInTable(sheet, point));

        /// <summary>
        /// Get the formula that a table keeps for its cells with the new names.
        /// </summary>
        internal string Rename(string formula, XLTable table) => Rename(formula, IsTable(table));

        /// <summary>
        /// Get the formula without a cell with the new names, for example the formula of a defined name.
        /// </summary>
        internal string Rename(string formula) => Rename(formula, false);

        /// <summary>
        /// Can a formula of the cell omit the name of the table with the new names?
        /// </summary>
        protected virtual bool IsInTable(XLWorksheet sheet, Point point) => false;

        /// <summary>
        /// Can a formula of the table omit the name of the table with the new names?
        /// </summary>
        protected virtual bool IsTable(XLTable table) => false;

        /// <summary>
        /// Can the formula have one of the old names? The check does not parse the formula, because most formulas do not have
        /// them.
        /// </summary>
        /// <param name="formula">A formula with a <c>[</c>.</param>
        /// <param name="isInTable">Can the formula omit the name of the table?</param>
        protected abstract bool CanHaveOldName(string formula, bool isInTable);

        /// <param name="isInTable">Can the formula omit the name of the table?</param>
        protected abstract CopyVisitor CreateVisitor(bool isInTable);

        private string Rename(string formula, bool isInTable)
        {
            if (!formula.Contains('[') || !CanHaveOldName(formula, isInTable))
                return formula;

            if (!_renamedFormulas.TryGetValue((formula, isInTable), out var renamedFormula))
            {
                // The visitor does not use the cell of the formula.
                renamedFormula = XLCellFormula.ShiftText(formula, string.Empty, new Point(1, 1), CreateVisitor(isInTable));
                _renamedFormulas.Add((formula, isInTable), renamedFormula);
            }

            return renamedFormula;
        }
    }
}
