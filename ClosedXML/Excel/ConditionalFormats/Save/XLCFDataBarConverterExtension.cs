using ClosedXML.Extensions;
using ClosedXML.Utils;
using DocumentFormat.OpenXml.Office.Excel;
using DocumentFormat.OpenXml.Office2010.Excel;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel
{
    internal class XLCFDataBarConverterExtension : IXLCFConverterExtension
    {
        private static readonly IReadOnlyDictionary<DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObjectValues, ConditionalFormattingValueObjectTypeValues> CFValueToTypeMap =
            new Dictionary<DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObjectValues, ConditionalFormattingValueObjectTypeValues>
            {
                { DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObjectValues.Max, ConditionalFormattingValueObjectTypeValues.Max },
                { DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObjectValues.Min, ConditionalFormattingValueObjectTypeValues.Min },
                { DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObjectValues.Number, ConditionalFormattingValueObjectTypeValues.Numeric },
                { DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObjectValues.Percent, ConditionalFormattingValueObjectTypeValues.Percent },
                { DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObjectValues.Percentile, ConditionalFormattingValueObjectTypeValues.Percentile },
                { DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObjectValues.Formula, ConditionalFormattingValueObjectTypeValues.Formula },
            };

        public ConditionalFormattingRule Convert(IXLConditionalFormat cf, XLWorkbook.SaveContext context)
        {
            ConditionalFormattingRule conditionalFormattingRule = new ConditionalFormattingRule()
            {
                Type = DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValues.DataBar,
                Id = ((XLConditionalFormat)cf).Id.WrapInBraces()
            };

            var options = ((XLConditionalFormat)cf).DataBarOptions;
            DataBar dataBar = new DataBar()
            {
                MinLength = options.MinLength,
                MaxLength = options.MaxLength,
                Gradient = cf.Gradient,
                ShowValue = !cf.ShowBarOnly,
                Border = OpenXmlHelper.GetBooleanValue(options.Border, false),
                NegativeBarColorSameAsPositive = OpenXmlHelper.GetBooleanValue(options.NegativeBarColorSameAsPositive, false),
                NegativeBarBorderColorSameAsPositive = OpenXmlHelper.GetBooleanValue(options.NegativeBarBorderColorSameAsPositive, true),
            };
            if (options.Direction != XLCFDataBarDirection.Context)
                dataBar.Direction = options.Direction.ToOpenXml();
            if (options.AxisPosition != XLCFDataBarAxisPosition.Automatic)
                dataBar.AxisPosition = options.AxisPosition.ToOpenXml();

            var cfMin = CreateThreshold(cf, 1, options.AutomaticMinimum, ConditionalFormattingValueObjectTypeValues.AutoMin);
            var cfMax = CreateThreshold(cf, 2, options.AutomaticMaximum, ConditionalFormattingValueObjectTypeValues.AutoMax);

            var negativeFillColor = new NegativeFillColor().FromClosedXMLColor<NegativeFillColor>(cf.Colors.Count == 2 ? cf.Colors[2] : cf.Colors[1]);

            // The schema gives the order of the elements.
            dataBar.Append(cfMin);
            dataBar.Append(cfMax);
            if (options.BorderColor is not null)
                dataBar.Append(new BorderColor().FromClosedXMLColor<BorderColor>(options.BorderColor));

            dataBar.Append(negativeFillColor);
            if (options.NegativeBorderColor is not null)
                dataBar.Append(new NegativeBorderColor().FromClosedXMLColor<NegativeBorderColor>(options.NegativeBorderColor));

            if (options.AxisColor is not null)
                dataBar.Append(new BarAxisColor().FromClosedXMLColor<BarAxisColor>(options.AxisColor));

            conditionalFormattingRule.Append(dataBar);

            return conditionalFormattingRule;
        }

        private static ConditionalFormattingValueObject CreateThreshold(IXLConditionalFormat cf, int index, bool? isAutomatic, ConditionalFormattingValueObjectTypeValues automaticType)
        {
            var value = XLCFBaseConverter.GetThreshold(cf, index);
            if (!cf.ContentTypes.TryGetValue(index, out var contentType))
                return new ConditionalFormattingValueObject { Type = automaticType };

            // The lowest and the highest value need no formula. The methods for these values set a text, and
            // Excel writes no text for an automatic value.
            if (contentType is XLCFContentType.Minimum or XLCFContentType.Maximum)
                return new ConditionalFormattingValueObject { Type = isAutomatic ?? value is null ? automaticType : GetCFType(contentType.ToOpenXml()) };

            var threshold = new ConditionalFormattingValueObject { Type = GetCFType(contentType.ToOpenXml()) };
            if (value is not null)
                threshold.Append(new Formula { Text = value });

            return threshold;
        }

        private static ConditionalFormattingValueObjectTypeValues GetCFType(DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValueObjectValues value)
        {
            return CFValueToTypeMap[value];
        }
    }
}
