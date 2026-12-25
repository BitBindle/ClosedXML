using System;

namespace ClosedXML.Excel;

internal class XLPivotStyleFormat : XLPivotStyleFormatBase
{
    private readonly Func<XLPivotArea, bool>? _filter;
    private readonly Func<XLPivotArea> _factory;

    /// <param name="pivotTable">The pivot table.</param>
    /// <param name="factory">
    /// A function that creates the area. The indexes in the area can be different after a change of the pivot table, so each use of
    /// the format calls the function.
    /// </param>
    /// <param name="filter">A function that decides if an area belongs to the format. Null, if only an equal area belongs to it.</param>
    public XLPivotStyleFormat(XLPivotTable pivotTable, Func<XLPivotArea> factory, Func<XLPivotArea, bool>? filter = null)
        : base(pivotTable)
    {
        _factory = factory;
        _filter = filter;
    }

    internal override XLPivotArea GetCurrentArea()
    {
        return _factory();
    }

    protected override bool Filter(XLPivotArea area, XLPivotArea currentArea)
    {
        return _filter?.Invoke(area) ?? base.Filter(area, currentArea);
    }
}
