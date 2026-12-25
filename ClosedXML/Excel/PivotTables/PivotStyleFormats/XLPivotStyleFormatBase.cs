using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel;

/// <summary>
/// A base class for pivot styling API. It has takes a selected <see cref="XLPivotArea"/>
/// and applies the style using <c>.Style*</c> API. The derived classes are responsible for
/// exposing API so user can define an area and then create the desired area (from what user
/// specified) through <see cref="GetCurrentArea"/> method.
/// </summary>
internal abstract class XLPivotStyleFormatBase : IXLPivotStyleFormat
{
    protected readonly XLPivotTable PivotTable;

    protected XLPivotStyleFormatBase(XLPivotTable pivotTable)
    {
        PivotTable = pivotTable;
    }

    #region IXLPivotStyleFormat members

    public XLPivotStyleFormatElement AppliesTo { get; init; } = XLPivotStyleFormatElement.Data;

    public IXLStyle Style
    {
        get => Format;
        set => Format.SetStyle(value);
    }

    #endregion IXLPivotStyleFormat members

    // TODO Styles: Ensure that each pivot area is there only once in a pivot table. Ensure it on load and during modifications.
    internal XLDxFormat Format => new XLDxFormat(PivotTable.Worksheet.Workbook.Styles, GetFormats().First());

    /// <summary>
    /// Create the area with the current indexes of its objects.
    /// </summary>
    internal abstract XLPivotArea GetCurrentArea();

    protected virtual bool Filter(XLPivotArea area, XLPivotArea currentArea)
    {
        return XLPivotAreaComparer.Instance.Equals(area, currentArea);
    }

    private IEnumerable<XLPivotFormat> GetFormats()
    {
        var currentArea = GetCurrentArea();
        var exists = false;
        foreach (var format in PivotTable.Formats)
        {
            if (format.Action == XLPivotFormatAction.Formatting && Filter(format.PivotArea, currentArea))
            {
                exists = true;
                yield return format;
            }
        }

        if (!exists)
        {
            // The user can keep an object of the API and remove its field from the pivot table.
            foreach (var reference in currentArea.References)
            {
                if (reference.Field is { } fieldIndex)
                    ThrowIfNotOnAxis(unchecked((int)fieldIndex), reference.FieldItems.Count > 0);
            }

            var format = new XLPivotFormat(currentArea)
            {
                FormatValue = null
            };
            PivotTable.AddFormat(format);
            yield return format;
        }
    }

    private void ThrowIfNotOnAxis(FieldIndex fieldIndex, bool hasItems)
    {
        // A reference to a data field is valid without the 'data' field on an axis.
        var isValid = fieldIndex.IsDataField
            ? hasItems || PivotTable.RowAxis.ContainsDataField || PivotTable.ColumnAxis.ContainsDataField
            : PivotTable.IsFieldUsedOnAxis(fieldIndex);
        if (!isValid)
            throw new InvalidOperationException("The field of the format is not on an axis of the pivot table.");
    }
}
