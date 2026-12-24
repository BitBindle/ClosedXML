using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel
{
    /// <summary>
    /// The differential formats of a table (<c>CT_Table</c>). Null means that the table does not have the format.
    /// </summary>
    internal sealed record XLTableFormats(
        XLDxfValue? HeaderRow,
        XLDxfValue? Data,
        XLDxfValue? TotalsRow,
        XLDxfValue? HeaderRowBorder,
        XLDxfValue? TableBorder,
        XLDxfValue? TotalsRowBorder)
    {
        internal static XLTableFormats None { get; } = new(null, null, null, null, null, null);

        internal IEnumerable<XLDxfValue> All => new[] { HeaderRow, Data, TotalsRow, HeaderRowBorder, TableBorder, TotalsRowBorder }.OfType<XLDxfValue>();
    }
}
