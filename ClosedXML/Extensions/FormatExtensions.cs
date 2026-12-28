// Keep this file CodeMaid organised and cleaned
using System;
using ClosedXML.Excel.CalcEngine.Functions;
using ExcelNumberFormat;
using System.Globalization;

namespace ClosedXML.Extensions
{
    internal static class FormatExtensions
    {
        public static string ToExcelFormat(this object o, string format, CultureInfo culture, bool use1904DateSystem)
        {
            var nf = new NumberFormat(format);
            if (!nf.IsValid)
                return format;

            // The conversion can make a copy of the culture, and only a date needs it.
            if (nf.IsDateTimeFormat || nf.IsTimeSpanFormat || o is DateTime)
                culture = culture.WithGregorianCalendar();

            return nf.Format(o, culture, use1904DateSystem, LanguageNames.GetResolver(format));
        }
    }
}
