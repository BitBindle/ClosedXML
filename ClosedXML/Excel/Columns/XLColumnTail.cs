using System;
using ClosedXML.Excel.Formatting;

namespace ClosedXML.Excel;

/// <summary>
/// The properties of all columns from <see cref="FirstColumn"/> to the last column of the sheet that
/// have no <see cref="XLColumn"/>. A usual layout hides all columns after the data. One object keeps
/// the properties, because one <see cref="XLColumn"/> for each of these columns needs too much memory.
/// </summary>
internal sealed class XLColumnTail : IXLFormatContainer
{
    private int _outlineLevel;

    public XLColumnTail(int firstColumn, double width)
    {
        FirstColumn = firstColumn;
        Width = width;
    }

    public int FirstColumn { get; set; }

    public double Width { get; set; }

    public bool IsHidden { get; set; }

    public bool Collapsed { get; set; }

    public int OutlineLevel
    {
        get => _outlineLevel;
        set
        {
            if (value is < 0 or > XLHelper.MaxOutlineLevel)
                throw new ArgumentOutOfRangeException(nameof(value), $"Outline level must be between 0 and {XLHelper.MaxOutlineLevel}.");

            _outlineLevel = value;
        }
    }

    public XLCellFormatValue? FormatValue { get; set; }

    public void Collapse()
    {
        Collapsed = true;
        IsHidden = true;
    }

    public void Expand()
    {
        Collapsed = false;
        IsHidden = false;
    }

    public bool Contains(int column) => column >= FirstColumn;

    /// <summary>
    /// Copy the properties to a new column of the same sheet.
    /// </summary>
    public void CopyPropertiesTo(XLColumn column)
    {
        column.Width = Width;
        column.IsHidden = IsHidden;
        column.Collapsed = Collapsed;
        column.OutlineLevel = OutlineLevel;
        column.FormatValue = FormatValue;
    }

    /// <summary>
    /// Copy the properties to another sheet. The sheet can be in another workbook.
    /// </summary>
    public void CopyTo(XLWorksheet targetSheet)
    {
        targetSheet.Internals.ColumnsCollection.Tail = new XLColumnTail(FirstColumn, Width)
        {
            IsHidden = IsHidden,
            Collapsed = Collapsed,
            OutlineLevel = OutlineLevel,
            FormatValue = FormatValue is null ? null : targetSheet.Workbook.Styles.GetRegisteredCellFormat(FormatValue),
        };
    }
}
