using ClosedXML.Utils;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ClosedXML.Excel;

internal class XLCFAverageConverter : IXLCFConverter
{
    public ConditionalFormattingRule Convert(XLConditionalFormat cf, int priority, XLWorkbook.SaveContext context)
    {
        var options = cf.AverageOptions;
        var conditionalFormattingRule = XLCFBaseConverter.ConvertWithDxf(cf, priority, context);
        conditionalFormattingRule.AboveAverage = OpenXmlHelper.GetBooleanValue(options.AboveAverage, true);
        conditionalFormattingRule.EqualAverage = OpenXmlHelper.GetBooleanValue(options.EqualAverage, false);
        conditionalFormattingRule.StdDev = options.StdDev;
        return conditionalFormattingRule;
    }
}
