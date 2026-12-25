using System.Linq;

namespace ClosedXML.Excel;

internal class XLPivotTableAxisFieldStyleFormats : IXLPivotFieldStyleFormats
{
    private readonly XLPivotTable _pivotTable;
    private readonly XLPivotTableAxisField _axisField;

    public XLPivotTableAxisFieldStyleFormats(XLPivotTable pivotTable, XLPivotTableAxisField axisField)
    {
        _pivotTable = pivotTable;
        _axisField = axisField;
    }

    #region IXLPivotFieldStyleFormats

    public IXLPivotValueStyleFormat DataValuesFormat => new XLPivotValueStyleFormat(_pivotTable, _axisField.Offset);

    public IXLPivotStyleFormat Header => new XLPivotStyleFormat(_pivotTable, CreateHeaderArea);

    public IXLPivotStyleFormat Label => new XLPivotStyleFormat(_pivotTable, CreateLabelArea);

    public IXLPivotStyleFormat Subtotal => new XLPivotStyleFormat(_pivotTable, CreateSubtotalArea);

    #endregion

    private XLPivotArea CreateHeaderArea()
    {
        /*
         * <x:pivotArea field="4"
         *  type="button"
         *  axis="axisCol"
         *  fieldPosition="0"/>
         *
         * The area must have field position and axis, otherwise the style is not correctly
         * displayed.
         */
        // If table is not compact, each field has it's own header and thus pivot area must
        // contain correct position of the field on the axis. If table is compact, there is
        // only one header and its position is first in axis, because it's the only one.
        var position = _axisField.Position;
        return new XLPivotArea
        {
            Field = _axisField.Offset,
            Type = XLPivotAreaType.Button,
            Axis = _axisField.Axis,
            FieldPosition = _pivotTable.Compact ? 0 : (uint)position,
        };
    }

    private XLPivotArea CreateLabelArea()
    {
        /* <x:pivotArea type="normal"
         *              dataOnly="0"
         *              labelOnly="1">
         *     <x:references count="1">
         *         <x:reference field="4"/>
         *     </x:references>
         * </x:pivotArea>
         */
        var labelArea = new XLPivotArea
        {
            DataOnly = false,
            LabelOnly = true,
        };
        labelArea.AddReference(new XLPivotReference
        {
            Field = unchecked((uint)_axisField.Offset),
        });
        return labelArea;
    }

    private XLPivotArea CreateSubtotalArea()
    {
        /* <pivotArea outline="0">
         *   <references count="1">
         *     <reference field="0"
         *                count="0"
         *                defaultSubtotal="1"/>
         *   </references>
         * </pivotArea>
         */
        // Subtotal fields in reference can't mix default and custom subtotals. It always must
        // reference only one type. Excel doesn't select correct area if they are mixed.
        // The outline flag has weird behavior, but is required for subtotals of last field in
        // an axis with multiple fields (i.e. subtotals are displayed at the bottom).
        var subtotalArea = new XLPivotArea
        {
            Outline = false
        };
        subtotalArea.AddReference(new XLPivotReference
        {
            Field = unchecked((uint)_axisField.Offset),
            Subtotals = _axisField.Subtotals.ToHashSet(),
        });
        return subtotalArea;
    }
}
