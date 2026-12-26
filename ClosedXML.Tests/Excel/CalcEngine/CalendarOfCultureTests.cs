using System.Globalization;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
public class CalendarOfCultureTests
{
    // The recorded results of Excel in the language Thai are equal to the results in English.
    [TestCase("th-TH", "DATEVALUE(\"2024-03-15\")", 45366)]
    [TestCase("th-TH", "YEAR(\"2024-12-31\")", 2024)]
    [TestCase("th-TH", "\"2024-01-01\"+1", 45293)]
    [TestCase("th-TH", "WEEKDAY(\"2024-03-15\")", 6)]
    [TestCase("th-TH", "DATEDIF(\"2024/1/10\",\"2025/1/10\",\"D\")", 366)]
    [TestCase("en-US", "DATEVALUE(\"2024-03-15\")", 45366)]
    [TestCase("fa-IR", "DATEVALUE(\"2024-03-15\")", 45366)]
    [TestCase("ar-SA", "DATEVALUE(\"2024-03-15\")", 45366)]
    [Issue("359")]
    public void Text_with_a_date_has_a_year_of_the_gregorian_calendar(string culture, string formula, double expected)
    {
        var originalCulture = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo(culture);
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1");

            cell.FormulaA1 = formula;

            Assert.AreEqual(expected, cell.Value.GetNumber());
            Assert.AreEqual(expected, XLWorkbook.EvaluateExprCurrent(formula).GetNumber());
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
        }
    }
}
