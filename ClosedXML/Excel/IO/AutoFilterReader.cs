using ClosedXML.Utils;
using ClosedXML.Excel.Formatting;
using ClosedXML.IO;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.Globalization;
using System.Linq;

namespace ClosedXML.Excel.IO;

internal class AutoFilterReader
{
    internal static void LoadAutoFilter(AutoFilter? af, XLWorksheet ws)
    {
        if (af != null)
        {
            var reference = af.Reference?.Value ?? throw PartStructureException.MissingAttribute("ref");
            var range = ws.Range(reference) ?? throw PartStructureException.InvalidAttributeFormat("ref", reference);
            range.SetAutoFilter();
            var autoFilter = ws.AutoFilter;
            LoadAutoFilterSort(af, ws, autoFilter);
            LoadAutoFilterColumns(af, autoFilter, ws.Workbook.Styles);
        }
    }

    internal static void LoadAutoFilterColumns(AutoFilter af, XLAutoFilter autoFilter, XLWorkbookStyles styles)
    {
        foreach (var filterColumn in af.Elements<FilterColumn>())
        {
            Int32 column = (int)(filterColumn.ColumnId?.Value ?? throw PartStructureException.MissingAttribute("colId")) + 1;
            var xlFilterColumn = autoFilter.Column(column);
            if (filterColumn.CustomFilters is { } customFilters)
            {
                xlFilterColumn.FilterType = XLFilterType.Custom;
                var connector = OpenXmlHelper.GetBooleanValueAsBool(customFilters.And, false) ? XLConnector.And : XLConnector.Or;

                foreach (var filter in customFilters.OfType<CustomFilter>())
                {
                    // Equal or NotEqual use wildcards, not value comparison. The rest does value comparison.
                    // There is no filter operation for equal of numbers (maybe combine >= and <=).
                    var op = filter.Operator is not null ? filter.Operator.Value.ToClosedXml() : XLFilterOperator.Equal;
                    XLFilter xlFilter;
                    // The value is optional. A filter without a value compares with an empty text.
                    var filterValue = filter.Val?.Value ?? String.Empty;
                    switch (op)
                    {
                        case XLFilterOperator.Equal:
                            xlFilter = XLFilter.CreateCustomPatternFilter(filterValue, true, connector);
                            break;
                        case XLFilterOperator.NotEqual:
                            xlFilter = XLFilter.CreateCustomPatternFilter(filterValue, false, connector);
                            break;
                        default:
                            // OOXML allows only string, so do your best to convert back to a properly typed
                            // variable. It's not perfect, but let's mimic Excel.
                            var customValue = XLCellValue.FromText(filterValue, CultureInfo.InvariantCulture);
                            xlFilter = XLFilter.CreateCustomFilter(customValue, op, connector);
                            break;
                    }

                    xlFilterColumn.AddFilter(xlFilter);
                }
            }
            else if (filterColumn.Filters is { } filters)
            {
                xlFilterColumn.FilterType = XLFilterType.Regular;

                // An empty text matches a blank cell and an empty text.
                if (OpenXmlHelper.GetBooleanValueAsBool(filters.Blank, false))
                    xlFilterColumn.AddFilter(XLFilter.CreateRegularFilter(String.Empty));

                foreach (var filter in filters.OfType<Filter>())
                {
                    // The value is optional. A filter without a value is for an empty text.
                    xlFilterColumn.AddFilter(XLFilter.CreateRegularFilter(filter.Val?.Value ?? String.Empty));
                }

                foreach (var dateGroupItem in filters.OfType<DateGroupItem>())
                {
                    if (dateGroupItem.DateTimeGrouping is null || !dateGroupItem.DateTimeGrouping.HasValue)
                        continue;

                    var xlGrouping = dateGroupItem.DateTimeGrouping.Value.ToClosedXml();
                    var year = 1900;
                    var month = 1;
                    var day = 1;
                    var hour = 0;
                    var minute = 0;
                    var second = 0;

                    var valid = true;

                    if (xlGrouping >= XLDateTimeGrouping.Year)
                    {
                        if (dateGroupItem.Year?.HasValue ?? false)
                            year = dateGroupItem.Year.Value;
                        else
                            valid = false;
                    }

                    if (xlGrouping >= XLDateTimeGrouping.Month)
                    {
                        if (dateGroupItem.Month?.HasValue ?? false)
                            month = dateGroupItem.Month.Value;
                        else
                            valid = false;
                    }

                    if (xlGrouping >= XLDateTimeGrouping.Day)
                    {
                        if (dateGroupItem.Day?.HasValue ?? false)
                            day = dateGroupItem.Day.Value;
                        else
                            valid = false;
                    }

                    if (xlGrouping >= XLDateTimeGrouping.Hour)
                    {
                        if (dateGroupItem.Hour?.HasValue ?? false)
                            hour = dateGroupItem.Hour.Value;
                        else
                            valid = false;
                    }

                    if (xlGrouping >= XLDateTimeGrouping.Minute)
                    {
                        if (dateGroupItem.Minute?.HasValue ?? false)
                            minute = dateGroupItem.Minute.Value;
                        else
                            valid = false;
                    }

                    if (xlGrouping >= XLDateTimeGrouping.Second)
                    {
                        if (dateGroupItem.Second?.HasValue ?? false)
                            second = dateGroupItem.Second.Value;
                        else
                            valid = false;
                    }

                    if (valid)
                    {
                        var date = new DateTime(year, month, day, hour, minute, second);
                        var xlDateGroupFilter = XLFilter.CreateDateGroupFilter(date, xlGrouping);
                        xlFilterColumn.AddFilter(xlDateGroupFilter);
                    }
                }
            }
            else if (filterColumn.Top10 is { } top10)
            {
                xlFilterColumn.FilterType = XLFilterType.TopBottom;
                xlFilterColumn.TopBottomType = OpenXmlHelper.GetBooleanValueAsBool(top10.Percent, false)
                    ? XLTopBottomType.Percent
                    : XLTopBottomType.Items;
                var takeTop = OpenXmlHelper.GetBooleanValueAsBool(top10.Top, true);
                xlFilterColumn.TopBottomPart = takeTop ? XLTopBottomPart.Top : XLTopBottomPart.Bottom;

                // Value contains how many percent or items, so it can only be int.
                // Filter value is optional, so we don't rely on it.
                var percentsOrItems = (int)(top10.Val?.Value ?? throw PartStructureException.MissingAttribute("val"));
                xlFilterColumn.TopBottomValue = percentsOrItems;
                xlFilterColumn.AddFilter(XLFilter.CreateTopBottom(takeTop, percentsOrItems));
            }
            else if (filterColumn.DynamicFilter is { Type: { } otherType } otherFilter &&
                     (!otherType.HasValue || (otherType.Value != DynamicFilterValues.AboveAverage && otherType.Value != DynamicFilterValues.BelowAverage)))
            {
                // A type without a value has a text that the specification does not have.
                xlFilterColumn.LoadOtherFilter(otherFilter, null);
            }
            else if (filterColumn.ColorFilter is { } colorFilter)
            {
                // Without its format, the filter has no color. An id that is not a number does not have a value.
                var formatId = colorFilter.FormatId;
                XLDxfValue? format = null;
                if (formatId is null || (formatId is { HasValue: true, Value: <= int.MaxValue } && styles.DifferentialFormats.TryGetValue((int)formatId.Value, out format)))
                    xlFilterColumn.LoadOtherFilter(colorFilter, format);
            }
            else if (filterColumn.IconFilter is { } iconFilter)
            {
                xlFilterColumn.LoadOtherFilter(iconFilter, null);
            }
            else if (filterColumn.DynamicFilter is { } dynamicFilter)
            {
                xlFilterColumn.FilterType = XLFilterType.Dynamic;
                var dynamicType = dynamicFilter.Type is { } dynamicFilterType
                    ? dynamicFilterType.Value.ToClosedXml()
                    : XLFilterDynamicType.AboveAverage;
                // The value is optional. NaN is an average that is not calculated.
                var dynamicValue = dynamicFilter.Val?.Value ?? Double.NaN;

                xlFilterColumn.DynamicType = dynamicType;
                xlFilterColumn.DynamicValue = dynamicValue;
                xlFilterColumn.AddFilter(XLFilter.CreateAverage(dynamicValue, dynamicType == XLFilterDynamicType.AboveAverage));
            }
        }
    }

    private static void LoadAutoFilterSort(AutoFilter af, XLWorksheet ws, XLAutoFilter autoFilter)
    {
        var sort = af.Elements<SortState>().FirstOrDefault();
        if (sort != null)
        {
            var condition = sort.Elements<SortCondition>().FirstOrDefault();
            if (condition != null)
            {
                var reference = condition.Reference?.Value ?? throw PartStructureException.MissingAttribute("ref");
                var sortRange = ws.Range(reference) ?? throw PartStructureException.InvalidAttributeFormat("ref", reference);
                Int32 column = sortRange.FirstCell().Address.ColumnNumber - autoFilter.RequiredRange.FirstCell().Address.ColumnNumber + 1;
                autoFilter.SortColumn = column;
                autoFilter.Sorted = true;
                autoFilter.SortOrder = condition.Descending != null && condition.Descending.Value ? XLSortOrder.Descending : XLSortOrder.Ascending;
            }
        }
    }

}
