using System.Globalization;
using System.Linq;
using ClosedXML.Excel;

namespace ClosedXML.Tests.Excel.CalcEngine;

internal static class SpilledText
{
    /// <summary>
    /// Get the values of the cells from <paramref name="cell"/> to the last used cell of the sheet. The separator of the
    /// columns is <c>|</c>, and the separator of the rows is <c>;</c>.
    /// </summary>
    internal static string Get(IXLWorksheet ws, string cell)
    {
        var last = ws.LastCellUsed(XLCellsUsedOptions.All);
        var range = ws.Range(ws.Cell(cell), last);
        return string.Join(";", range.Rows().Select(row => string.Join("|", row.Cells().Select(x => ToText(x.Value)))));
    }

    private static string ToText(XLCellValue value)
    {
        return value.IsNumber ? value.GetNumber().ToString("G10", CultureInfo.InvariantCulture) : value.ToString(CultureInfo.InvariantCulture);
    }
}
