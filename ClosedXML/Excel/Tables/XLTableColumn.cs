namespace ClosedXML.Excel;

/// <summary>
/// A column that a caller gets from a table. Its delete also removes the field of the table. It is a different object than the
/// column of a range with the same address, because the delete of that column deletes only cells.
/// </summary>
internal sealed class XLTableColumn(XLRangeAddress rangeAddress) : XLRangeColumn(rangeAddress)
{
    public override XLRangeType RangeType => XLRangeType.TableColumn;
}
