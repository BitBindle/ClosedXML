namespace ClosedXML.Excel
{
    /// <summary>
    /// New names of the objects that a formula can refer to, e.g. of tables or of a defined name.
    /// </summary>
    internal abstract class XLReferenceRename
    {
        /// <summary>
        /// Do the formulas with the new names have the same results as before?
        /// </summary>
        internal abstract bool KeepsResults { get; }

        /// <summary>
        /// Does the formula of the cell stay the same? A total can already have the new names.
        /// </summary>
        internal abstract bool KeepsFormula(XLWorksheet sheet, Point point);

        /// <summary>
        /// Get the formula of a cell or of a rule with the new names.
        /// </summary>
        /// <param name="formula">The A1 formula.</param>
        /// <param name="sheet">The sheet of the formula.</param>
        /// <param name="point">The cell of the formula.</param>
        internal abstract string Rename(string formula, XLWorksheet sheet, Point point);

        /// <summary>
        /// Get the formula that a table keeps for its cells with the new names.
        /// </summary>
        internal abstract string Rename(string formula, XLTable table);

        /// <summary>
        /// Get the formula without a cell with the new names, for example the formula of a defined name.
        /// </summary>
        /// <param name="formula">The A1 formula.</param>
        /// <param name="sheetName">The sheet of the formula. It is <c>null</c> for a name with the scope of the workbook.</param>
        internal abstract string Rename(string formula, string? sheetName);
    }
}
