using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Utils;
using DocumentFormat.OpenXml.Spreadsheet;

namespace ClosedXML.Excel
{
    internal static class XLCFBaseConverter
    {
        public static ConditionalFormattingRule Convert(XLConditionalFormat cf, int priority)
        {
            return new ConditionalFormattingRule
            {
                Type = cf.ConditionalFormatType.ToOpenXml(),
                Priority = priority,
                StopIfTrue = OpenXmlHelper.GetBooleanValue(cf.StopIfTrue, false)
            };
        }

        public static ConditionalFormattingRule ConvertWithDxf(XLConditionalFormat cf, int priority, XLWorkbook.SaveContext context)
        {
            var cfRule = Convert(cf, priority);
            cfRule.FormatId = cf.FormatValue is not null ? context.GetDxfId(cf.FormatValue) : null;
            return cfRule;
        }

        /// <summary>
        /// Get the text of a threshold, e.g. of a color scale.
        /// </summary>
        /// <param name="cf">The conditional format.</param>
        /// <param name="index">The 1-based index of the threshold.</param>
        /// <returns>The text or <c>null</c>, if the threshold has no value.</returns>
        public static string? GetThreshold(IXLConditionalFormat cf, int index)
        {
            if (!cf.Values.TryGetValue(index, out var value) || value?.Value is not { } text)
                return null;

            var isFormula = value.IsFormula || (cf.ContentTypes.TryGetValue(index, out var type) && type == XLCFContentType.Formula);
            return isFormula ? FormulaTransformation.ReplaceDynamicArrayOperators(text) : text;
        }
    }
}
