namespace ClosedXML.Excel
{
    /// <summary>
    /// The names of the cell styles of a table or a table column. Null means that the element does not have the style.
    /// </summary>
    internal sealed record XLTableCellStyles(string? HeaderRow, string? Data, string? TotalsRow)
    {
        internal static XLTableCellStyles None { get; } = new(null, null, null);
    }
}
