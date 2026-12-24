using ClosedXML.Excel;
using NUnit.Framework;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;

namespace ClosedXML.Tests
{
    [TestFixture]
    public class XLCellTests
    {
        [SuppressMessage("ReSharper", "RedundantCast")]
        private static readonly object[] AllNumberTypes =
        {
            (sbyte)1,
            (byte)2,
            (short)3,
            (ushort)4,
            (int)5,
            (uint)6,
            (long)7,
            (ulong)8,
            (float)9.5f,
            (double)10.75,
            (decimal)11.875m
        };

        [Test]
        public void CellsUsed()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            ws.Cell(1, 1);
            ws.Cell(2, 2);
            int count = ws.Range("A1:B2").CellsUsed().Count();
            Assert.AreEqual(0, count);
        }

        [Test]
        public void CellsUsed_include_format_different_from_inherited_format1()
        {
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Sheet1");
            ws.Row(3).Style.Fill.BackgroundColor = XLColor.Red;
            ws.Column(3).Style.Fill.BackgroundColor = XLColor.Blue;
            ws.Cell(2, 2).Value = "ASDF";
            var range = ws.RangeUsed(XLCellsUsedOptions.All).RangeAddress.ToString();
            Assert.AreEqual("B2:C3", range);
        }

        [Test]
        public void CellsUsed_include_format_different_from_inherited_format2()
        {
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Sheet1");
            ws.Row(2).Style.Fill.BackgroundColor = XLColor.Red;
            ws.Column(2).Style.Fill.BackgroundColor = XLColor.Blue;
            ws.Cell(3, 3).Value = "ASDF";
            var range = ws.RangeUsed(XLCellsUsedOptions.All).RangeAddress.ToString();
            Assert.AreEqual("B2:C3", range);
        }

        [Test]
        public void CellsUsedIncludeStyles3()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            var range = ws.RangeUsed(XLCellsUsedOptions.All);
            Assert.AreEqual(null, range);
        }

        [Test]
        public void CellUsedIncludesSparklines()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            ws.Range("C3:E4").Value = 1;
            ws.SparklineGroups.Add("B2", "C3:E3");
            ws.SparklineGroups.Add("F5", "C4:E4");

            var range = ws.RangeUsed(XLCellsUsedOptions.All).RangeAddress.ToString();
            Assert.AreEqual("B2:F5", range);
        }

        [Test]
        public void GetValue_Nullable()
        {
            var cell = new XLWorkbook().AddWorksheet().FirstCell();

            Assert.IsNull(cell.Clear().GetValue<double?>());
            Assert.AreEqual(1.5, cell.SetValue(1.5).GetValue<double?>());
            Assert.AreEqual(2, cell.SetValue(2).GetValue<int?>());
            Assert.IsNull(cell.SetValue(Blank.Value).GetValue<double?>());
            Assert.Throws<InvalidCastException>(() => cell.SetValue("text").GetValue<double?>());
        }

        [Test]
        public void InsertData1()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLRange range = ws.Cell(2, 2).InsertData(new[] { "a", "b", "c" });
            Assert.AreEqual("Sheet1!B2:B4", range.ToString());
        }

        [Test]
        [Issue("168")]
        public void InsertData_removes_formulas_of_written_cells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = "1+1";
            ws.Cell("A2").FormulaA1 = "\"te\"&\"xt\"";
            ws.Cell("A3").FormulaA1 = "2+2";
            ws.Cell("B1").FormulaA1 = "A1*10";
            Assert.AreEqual(20, ws.Cell("B1").Value);

            ws.Cell("A1").InsertData(new object[] { 7, "new" });

            Assert.AreEqual(70, ws.Cell("B1").Value);
            wb.RecalculateAllFormulas();
            Assert.AreEqual(7, ws.Cell("A1").Value);
            Assert.AreEqual("new", ws.Cell("A2").Value);
            Assert.AreEqual(4, ws.Cell("A3").Value);
            Assert.IsFalse(ws.Cell("A1").HasFormula);
            Assert.IsFalse(ws.Cell("A2").HasFormula);
            Assert.IsTrue(((XLCell)ws.Cell("A2")).ShareString);
            Assert.IsTrue(ws.Cell("A3").HasFormula);
        }

        [Test]
        [Issue("168")]
        public void InsertData_removes_array_formula_with_written_cell()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
            ws.Range("C1:D3").FormulaArrayA1 = "A1:A3*2";
            ws.Range("E1:E3").FormulaArrayA1 = "A1:A3*3";
            Assert.AreEqual(4, ws.Cell("C2").Value);

            ws.Cell("C2").InsertData(new[] { 7 });
            wb.RecalculateAllFormulas();

            Assert.AreEqual(2, ws.Cell("C1").Value);
            Assert.AreEqual(7, ws.Cell("C2").Value);
            Assert.AreEqual(6, ws.Cell("D3").Value);
            Assert.AreEqual(9, ws.Cell("E3").Value);
            Assert.IsFalse(ws.Range("C1:D3").Cells().Any(x => x.HasFormula));
            Assert.IsTrue(ws.Cell("E1").HasArrayFormula);
        }

        [Test]
        [Issue("168")]
        public void InsertData_allows_spill_that_array_formula_blocked()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").SetDynamicFormulaA1("{1;2;3}");
            ws.Cell("C1").FormulaA1 = "C1+1";
            ws.Range("A3:B3").FormulaArrayA1 = "2+5";

            // The cycle stops the recalculation, so the array formula has no values.
            Assert.Throws<InvalidOperationException>(() => _ = ws.Cell("A1").Value);
            Assert.AreEqual(XLError.Spill, ws.Cell("A1").CachedValue);
            ws.Cell("C1").Value = 0;

            ws.Cell("B3").InsertData(new[] { 7 });

            Assert.AreEqual(1, ws.Cell("A1").Value);
            Assert.AreEqual(3, ws.Cell("A3").Value);
            Assert.AreEqual(7, ws.Cell("B3").Value);
        }

        [Test]
        [Issue("168")]
        public void InsertTable_removes_formulas_of_written_cells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A2").FormulaA1 = "1+1";
            ws.Cell("A1").InsertTable(new[] { 7, 8 });
            wb.RecalculateAllFormulas();
            Assert.AreEqual(7, ws.Cell("A2").Value);
            Assert.IsFalse(ws.Cell("A2").HasFormula);
        }

        [Test]
        [Issue("168")]
        public void ReplaceData_removes_formulas_of_written_cells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var table = ws.Cell("A1").InsertTable(new[] { new { Name = "a", Number = 1 }, new { Name = "b", Number = 2 } });
            ws.Cell("B2").FormulaA1 = "5+5";

            table.ReplaceData(new[] { new { Name = "c", Number = 3 }, new { Name = "d", Number = 4 } });
            wb.RecalculateAllFormulas();

            Assert.AreEqual(3, ws.Cell("B2").Value);
            Assert.IsFalse(ws.Cell("B2").HasFormula);
        }

        [Test]
        public void InsertData_DoesntTransposeDataOnFalseFlag()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLRange range = ws.Cell(2, 2).InsertData(new[] { "a", "b", "c" }, false);
            Assert.AreEqual("Sheet1!B2:B4", range.ToString());
        }

        [Test]
        public void InsertData_TransposesDataOnTrueFlag()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLRange range = ws.Cell(2, 2).InsertData(new[] { "a", "b", "c" }, true);
            Assert.AreEqual("Sheet1!B2:D2", range.ToString());
        }

        [Test]
        public void InsertData_DifferentTypes()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            object[] values = { "Text", 45, DateTime.Today, true, "More text" };

            ws.FirstCell().InsertData(values);

            Assert.AreEqual("Text", ws.FirstCell().GetString());
            Assert.AreEqual(45, ws.Cell("A2").GetDouble());
            Assert.AreEqual(DateTime.Today, ws.Cell("A3").GetDateTime());
            Assert.AreEqual(true, ws.Cell("A4").GetBoolean());
            Assert.AreEqual("More text", ws.Cell("A5").GetString());
            Assert.IsTrue(ws.Cell("A6").IsEmpty());
        }

        [Test]
        public void InsertData_with_Guids()
        {
            var ws = new XLWorkbook().Worksheets.Add("Sheet1");
            ws.FirstCell().InsertData(Enumerable.Range(1, 20).Select(i => new { Guid = Guid.NewGuid() }));

            Assert.AreEqual(XLDataType.Text, ws.FirstCell().DataType);
            Assert.AreEqual(Guid.NewGuid().ToString().Length, ws.FirstCell().GetText().Length);
        }

        [Test]
        public void InsertData_with_Nulls()
        {
            var ws = new XLWorkbook().Worksheets.Add("Sheet1");

            var table = new DataTable();
            table.TableName = "Patients";
            table.Columns.Add("Dosage", typeof(int));
            table.Columns.Add("Drug", typeof(string));
            table.Columns.Add("Patient", typeof(string));
            table.Columns.Add("Date", typeof(DateTime));

            table.Rows.Add(25, "Indocin", "David", new DateTime(2000, 1, 1));
            table.Rows.Add(50, "Enebrel", "Sam", new DateTime(2000, 1, 2));
            table.Rows.Add(10, "Hydralazine", "Christoff", new DateTime(2000, 1, 3));
            table.Rows.Add(21, "Combivent", DBNull.Value, new DateTime(2000, 1, 4));
            table.Rows.Add(100, "Dilantin", "Melanie", DBNull.Value);

            ws.FirstCell().InsertData(table);

            Assert.AreEqual(25, ws.Cell("A1").Value);
            Assert.AreEqual(Blank.Value, ws.Cell("C4").Value);
            Assert.AreEqual(Blank.Value, ws.Cell("D5").Value);
        }

        [Test]
        public void InsertData_writes_blank_cell_for_DBNull_in_data_reader()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            var table = new DataTable();
            table.Columns.Add("Name", typeof(string));
            table.Columns.Add("Count", typeof(int));
            table.Rows.Add("First", DBNull.Value);
            table.Rows.Add(DBNull.Value, 7);

            ws.FirstCell().InsertData(table.CreateDataReader().Cast<IDataRecord>());

            Assert.That(ws.Cell("A1").Value, Is.EqualTo((XLCellValue)"First"));
            Assert.That(ws.Cell("B1").Value, Is.EqualTo(Blank.Value));
            Assert.That(ws.Cell("A2").Value, Is.EqualTo(Blank.Value));
            Assert.That(ws.Cell("B2").Value, Is.EqualTo((XLCellValue)7));
        }

        [Test]
        public void InsertData_writes_blank_cell_for_DBNull_in_object_array()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            ws.FirstCell().InsertData(new[] { new object[] { "Text", DBNull.Value } });

            Assert.That(ws.Cell("A1").Value, Is.EqualTo((XLCellValue)"Text"));
            Assert.That(ws.Cell("B1").Value, Is.EqualTo(Blank.Value));
        }

        [Test]
        public void InsertData_with_Nulls_IEnumerable()
        {
            var ws = new XLWorkbook().Worksheets.Add("Sheet1");

            var dateTimeList = new List<DateTime?>()
            {
                new DateTime(2000, 1, 1),
                new DateTime(2000, 1, 2),
                new DateTime(2000, 1, 3),
                new DateTime(2000, 1, 4),
                null
            };

            ws.FirstCell().InsertData(dateTimeList);

            Assert.AreEqual(new DateTime(2000, 1, 1), ws.Cell("A1").GetDateTime());
            Assert.AreEqual(Blank.Value, ws.Cell("A5").Value);
        }

        [Test]
        public void InsertData_AllNumberTypes_AreInsertedAsNumbers()
        {
            var ws = new XLWorkbook().Worksheets.Add();

            ws.FirstCell().InsertData(AllNumberTypes);

            for (var row = 1; row <= AllNumberTypes.Length; ++row)
            {
                var expectedValue = Convert.ChangeType(AllNumberTypes[row - 1], typeof(double));
                var actualValue = ws.Cell(row, 1).Value;
                Assert.AreEqual(expectedValue, actualValue);
            }
        }

        [Test]
        public void InsertTable_AllNumberTypes_AreInsertedAsNumbers()
        {
            var ws = new XLWorkbook().Worksheets.Add();

            var table = new DataTable("Numbers");
            foreach (var number in AllNumberTypes)
            {
                var numberType = number.GetType();
                table.Columns.Add(numberType.Name, numberType);
            }

            table.Rows.Add(AllNumberTypes);

            ws.FirstCell().InsertTable(table);

            for (var column = 1; column <= AllNumberTypes.Length; ++column)
            {
                var expectedValue = Convert.ChangeType(AllNumberTypes[column - 1], typeof(double));
                var actualValue = ws.Cell(2, column).Value;
                Assert.AreEqual(expectedValue, actualValue);
            }
        }

        [Test]
        public void IsEmpty1()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell(1, 1);
            bool actual = cell.IsEmpty();
            bool expected = true;
            Assert.AreEqual(expected, actual);
        }

        [Test]
        public void IsEmpty2()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell(1, 1);
            bool actual = cell.IsEmpty(XLCellsUsedOptions.All);
            bool expected = true;
            Assert.AreEqual(expected, actual);
        }

        [Test]
        public void IsEmpty3()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell(1, 1);
            cell.Style.Fill.BackgroundColor = XLColor.Red;
            bool actual = cell.IsEmpty();
            bool expected = true;
            Assert.AreEqual(expected, actual);
        }

        [Test]
        public void IsEmpty4()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell(1, 1);
            cell.Style.Fill.BackgroundColor = XLColor.Red;
            bool actual = cell.IsEmpty(XLCellsUsedOptions.AllContents);
            bool expected = true;
            Assert.AreEqual(expected, actual);
        }

        [Test]
        public void IsEmpty5()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell(1, 1);
            cell.Style.Fill.BackgroundColor = XLColor.Red;
            bool actual = cell.IsEmpty(XLCellsUsedOptions.All);
            bool expected = false;
            Assert.AreEqual(expected, actual);
        }

        [Test]
        public void IsEmpty6()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell(1, 1);
            cell.Value = "X";
            bool actual = cell.IsEmpty();
            bool expected = false;
            Assert.AreEqual(expected, actual);
        }

        [Test]
        public void NaN_is_not_a_number()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell("A1");
            cell.Value = "NaN";

            Assert.AreNotEqual(XLDataType.Number, cell.DataType);
        }

        [Test]
        public void Nan_is_not_a_number()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell("A1");
            cell.Value = "Nan";

            Assert.AreNotEqual(XLDataType.Number, cell.DataType);
        }

        [Test]
        public void TryGetValue_Boolean_Bad()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell("A1").SetValue("ABC");
            bool success = cell.TryGetValue(out bool outValue);
            Assert.IsFalse(success);
        }

        [Test]
        public void TryGetValue_Boolean_False()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell("A1").SetValue(false);
            bool success = cell.TryGetValue(out bool outValue);
            Assert.IsTrue(success);
            Assert.IsFalse(outValue);
        }

        [Test]
        public void TryGetValue_Boolean_FalseText()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell("A1").SetValue("False");
            var success = cell.TryGetValue(out Boolean outValue);
            Assert.IsTrue(success);
            Assert.IsFalse(outValue);
        }

        [Test]
        public void TryGetValue_Boolean_True()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell("A1").SetValue(true);
            bool success = cell.TryGetValue(out bool outValue);
            Assert.IsTrue(success);
            Assert.IsTrue(outValue);
        }

        [Test]
        public void TryGetValue_Boolean_TrueText()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell("A1").SetValue("True");
            var success = cell.TryGetValue(out bool outValue);
            Assert.IsTrue(success);
            Assert.IsTrue(outValue);
        }

        [Test]
        public void TryGetValue_DateTime_Good2()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            bool success = ws.Cell("A1").SetFormulaA1("=TODAY() + 10").TryGetValue(out DateTime outValue);
            Assert.IsTrue(success);
            Assert.AreEqual(DateTime.Today.AddDays(10), outValue);
        }

        [Test]
        public void TryGetValue_DateTime_BadButFormulaGood()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            bool success = ws.Cell("A1").SetFormulaA1("=\"44\"&\"020\"").TryGetValue(out DateTime outValue);
            Assert.IsFalse(success);

            ws.Cell("B1").SetFormulaA1("=A1+1");

            success = ws.Cell("B1").TryGetValue(out outValue);
            Assert.IsTrue(success);
            Assert.AreEqual(new DateTime(2020, 07, 09), outValue);
        }

        [Test]
        public void TryGetValue_DateTime_BadString()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            var date = "ABC";
            bool success = ws.Cell("A1").SetValue(date).TryGetValue(out DateTime outValue);
            Assert.IsFalse(success);
        }

        [Test]
        public void TryGetValue_DateTime_SerialDateTimeOutsideRange()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            var serialDateTimeOutsideRange = 5545454;
            ws.FirstCell().SetValue(serialDateTimeOutsideRange);
            bool success = ws.FirstCell().TryGetValue(out DateTime _);
            Assert.IsFalse(success);
        }

        [Test]
        public void TryGetValue_Enum_Good()
        {
            var ws = new XLWorkbook().AddWorksheet();
            Assert.IsTrue(ws.FirstCell().SetValue(nameof(NumberStyles.AllowCurrencySymbol)).TryGetValue(out NumberStyles value));
            Assert.AreEqual(NumberStyles.AllowCurrencySymbol, value);

            // Nullable alternative
            Assert.IsTrue(ws.FirstCell().SetValue(nameof(NumberStyles.AllowCurrencySymbol)).TryGetValue(out NumberStyles? value2));
            Assert.AreEqual(NumberStyles.AllowCurrencySymbol, value2);
        }

        [Test]
        public void TryGetValue_Enum_BadString()
        {
            var ws = new XLWorkbook().AddWorksheet();
            Assert.IsFalse(ws.FirstCell().SetValue("ABC").TryGetValue(out NumberStyles value));
            Assert.IsFalse(ws.FirstCell().SetValue("ABC").TryGetValue(out NumberStyles? value2));
        }

        [Test]
        public void TryGetValue_TimeSpan_BadString()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            string timeSpan = "ABC";
            bool success = ws.Cell("A1").SetValue(timeSpan).TryGetValue(out TimeSpan outValue);
            Assert.IsFalse(success);
        }

        [Test]
        public void TryGetValue_TimeSpan_Good()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            var timeSpan = new TimeSpan(1, 1, 1);
            bool success = ws.Cell("A1").SetValue(timeSpan).TryGetValue(out TimeSpan outValue);
            Assert.IsTrue(success);
            Assert.AreEqual(timeSpan, outValue);
        }

        [Test]
        public void TryGetValue_TimeSpan_Good2()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            bool success = ws.Cell("A1").SetValue(0.0034722222222222199).TryGetValue(out TimeSpan outValue);
            Assert.IsTrue(success);
            Assert.AreEqual(TimeSpan.FromMinutes(5), outValue);
        }

        [Test]
        public void TryGetValue_TimeSpan_Good_Large()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            var timeSpan = TimeSpan.FromMilliseconds((double)int.MaxValue + 1);
            bool success = ws.Cell("A1").SetValue(timeSpan).TryGetValue(out TimeSpan outValue);
            Assert.IsTrue(success);
            Assert.AreEqual(timeSpan, outValue);
        }

        [Test]
        [SetCulture("en-US")]
        public void TryGetValue_TimeSpan_Good_FromText()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            bool success = ws.Cell("A1").SetValue("300:14:50.453").TryGetValue(out TimeSpan outValue);
            Assert.IsTrue(success);
            Assert.AreEqual(new TimeSpan(12, 12, 14, 50, 453), outValue);
        }

        [Test]
        public void TryGetValue_sbyte_Bad2()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell("A1").SetValue("255");
            bool success = cell.TryGetValue(out sbyte outValue);
            Assert.IsFalse(success);
        }

        [Test]
        public void TryGetValue_sbyte_Good()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell("A1").SetValue(5);
            bool success = cell.TryGetValue(out sbyte outValue);
            Assert.IsTrue(success);
            Assert.AreEqual(5, outValue);
        }

        // Int64.MaxValue and UInt64.MaxValue become 2^63 and 2^64 as a double. These values are
        // outside the range, so the conversion must fail and not wrap around.
        [TestCase(9223372036854775808d)]
        [TestCase(1e19)]
        [TestCase(-9223372036854777856d)]
        [Issue("15")]
        public void TryGetValue_long_fails_outside_range(double cellValue)
        {
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1").SetValue(cellValue);

            Assert.IsFalse(cell.TryGetValue(out long _));
            Assert.Throws<InvalidCastException>(() => cell.GetValue<long>());
        }

        [TestCase(9223372036854774784d, 9223372036854774784L)]
        [TestCase(-9223372036854775808d, long.MinValue)]
        [Issue("15")]
        public void TryGetValue_long_succeeds_at_range_limits(double cellValue, long expected)
        {
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1").SetValue(cellValue);

            Assert.IsTrue(cell.TryGetValue(out long value));
            Assert.AreEqual(expected, value);
        }

        [TestCase(18446744073709551616d)]
        [TestCase(1e20)]
        [TestCase(-1d)]
        [Issue("15")]
        public void TryGetValue_ulong_fails_outside_range(double cellValue)
        {
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1").SetValue(cellValue);

            Assert.IsFalse(cell.TryGetValue(out ulong _));
            Assert.Throws<InvalidCastException>(() => cell.GetValue<ulong>());
        }

        [TestCase(18446744073709549568d, 18446744073709549568UL)]
        [TestCase(0d, 0UL)]
        [Issue("15")]
        public void TryGetValue_ulong_succeeds_at_range_limits(double cellValue, ulong expected)
        {
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1").SetValue(cellValue);

            Assert.IsTrue(cell.TryGetValue(out ulong value));
            Assert.AreEqual(expected, value);
        }

        // decimal.MaxValue is about 7.9e28. A larger double must fail and not throw an OverflowException.
        [TestCase(1e30)]
        [TestCase(-1e30)]
        [TestCase(7.922816251426435e28)]
        [TestCase(double.MaxValue)]
        [Issue("15")]
        public void TryGetValue_decimal_fails_outside_range(double cellValue)
        {
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1").SetValue(cellValue);

            Assert.IsFalse(cell.TryGetValue(out decimal _));
            Assert.IsFalse(cell.TryGetValue(out decimal? _));
            Assert.Throws<InvalidCastException>(() => cell.GetValue<decimal>());
        }

        [TestCase(7.92e28, "79200000000000000000000000000")]
        [TestCase(-7.92e28, "-79200000000000000000000000000")]
        [Issue("15")]
        public void TryGetValue_decimal_succeeds_near_range_limit(double cellValue, string expected)
        {
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1").SetValue(cellValue);

            Assert.IsTrue(cell.TryGetValue(out decimal value));
            Assert.AreEqual(decimal.Parse(expected, CultureInfo.InvariantCulture), value);
        }

        [Test]
        [Issue("15")]
        public void TryGetValue_decimal_does_not_throw_at_range_limit()
        {
            // The double nearest to decimal.MaxValue is 2^96. On .NET, the cast to decimal throws
            // an OverflowException. TryGetValue must not throw.
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1").SetValue((double)decimal.MaxValue);

            Assert.DoesNotThrow(() => cell.TryGetValue(out decimal _));
        }

        [Test]
        [Issue("15")]
        public void GetValue_decimal_keeps_15_significant_digits()
        {
            // A cell keeps a number as a double, and the conversion to decimal keeps 15 significant digits.
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1").SetValue(12345678901234567.89m);

            Assert.AreEqual(12345678901234600m, cell.GetValue<decimal>());
            Assert.AreEqual(1.5m, cell.SetValue(1.5m).GetValue<decimal>());
        }

        [Test]
        [Issue("92")]
        public void TryGetValue_of_text_keeps_the_escape_text()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");

            Boolean success;
            String outValue;

            success = ws.Cell("A1")
                .SetValue("Site_x0020_Column_x0020_Test")
                .TryGetValue(out outValue);
            Assert.IsTrue(success);
            Assert.AreEqual("Site_x0020_Column_x0020_Test", outValue);

            success = ws.Cell("A1")
                .SetValue("Site_x005F_x0020_Column_x005F_x0020_Test")
                .TryGetValue(out outValue);

            Assert.IsTrue(success);
            Assert.AreEqual("Site_x005F_x0020_Column_x005F_x0020_Test", outValue);
        }

        [Test]
        public void TryGetValue_Nullable()
        {
            var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            ws.Cell("A1").Clear();
            ws.Cell("A2").SetValue(1.5);
            ws.Cell("A3").SetValue(2.5.ToString(CultureInfo.CurrentCulture));
            ws.Cell("A4").SetValue("text");

            Assert.IsTrue(ws.Cell("A1").TryGetValue(out double? _));
            Assert.IsTrue(ws.Cell("A2").TryGetValue(out double? _));
            Assert.IsTrue(ws.Cell("A3").TryGetValue(out double? _));
            Assert.IsFalse(ws.Cell("A4").TryGetValue(out double? _));
        }

        [Test]
        public void CopyRangeAtCellAddress()
        {
            var ws = new XLWorkbook().AddWorksheet("Sheet1");

            ws.Cell("A1").SetValue(2)
                .CellRight().SetValue(3)
                .CellRight().SetValue(5)
                .CellRight().SetValue(7);

            var range = ws.Range("1:1");

            ws.Cell("B2").CopyFrom(range);

            Assert.AreEqual(2, ws.Cell("B2").Value);
            Assert.AreEqual(3, ws.Cell("C2").Value);
            Assert.AreEqual(5, ws.Cell("D2").Value);
            Assert.AreEqual(7, ws.Cell("E2").Value);
        }

        [Test]
        public void ValueSetToEmptyString()
        {
            string expected = String.Empty;

            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell(1, 1);
            cell.Value = new DateTime(2000, 1, 2);
            cell.Value = String.Empty;
            Assert.AreEqual(expected, cell.GetText());
            Assert.AreEqual(expected, cell.Value);

            cell.Value = new DateTime(2000, 1, 2);
            cell.SetValue(string.Empty);
            Assert.AreEqual(expected, cell.GetText());
            Assert.AreEqual(expected, cell.Value);
        }

        [Test]
        public void ValueSetDateWithShortUserDateFormat()
        {
            // For this test to make sense, user's local date format should be dd/MM/yy (note without the 2 century digits)
            // What happened previously was that the century digits got lost in .ToString() conversion and wrong century was sometimes returned.
            var ci = new CultureInfo(CultureInfo.InvariantCulture.LCID);
            ci.DateTimeFormat.ShortDatePattern = "dd/MM/yy";
            Thread.CurrentThread.CurrentCulture = ci;
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            IXLCell cell = ws.Cell(1, 1);
            var expected = DateTime.Today.AddYears(20);
            cell.Value = expected;
            var actual = (DateTime)cell.Value;
            Assert.AreEqual(expected, actual);
        }

        [Test]
        public void SetStringValueTooLong()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");

                ws.FirstCell().Value = new DateTime(2018, 5, 15);

                ws.FirstCell().SetValue(new String('A', 32767));

                Assert.Throws<ArgumentOutOfRangeException>(() => ws.FirstCell().Value = new String('A', 32768));
                Assert.Throws<ArgumentOutOfRangeException>(() => ws.FirstCell().SetValue(new String('A', 32768)));
            }
        }

        [Test]
        public void SetCellValueWipesFormulas()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");

                ws.FirstCell().FormulaA1 = "=TODAY()";
                ws.FirstCell().Value = "hello world";
                Assert.IsFalse(ws.FirstCell().HasFormula);

                ws.FirstCell().FormulaA1 = "=TODAY()";
                ws.FirstCell().SetValue("hello world");
                Assert.IsFalse(ws.FirstCell().HasFormula);
            }
        }

        [Test]
        public void CellValueLineWrapping()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");

                ws.FirstCell().Value = "hello world";
                Assert.IsFalse(ws.FirstCell().Style.Alignment.WrapText);

                ws.FirstCell().Value = "hello\r\nworld";
                Assert.IsTrue(ws.FirstCell().Style.Alignment.WrapText);

                ws.FirstCell().Style.Alignment.WrapText = false;

                ws.FirstCell().SetValue("hello world");
                Assert.IsFalse(ws.FirstCell().Style.Alignment.WrapText);

                ws.FirstCell().SetValue("hello\r\nworld");
                Assert.IsTrue(ws.FirstCell().Style.Alignment.WrapText);
            }
        }

        [Test]
        public void TestInvalidXmlCharacters()
        {
            byte[] data;

            using (var stream = new MemoryStream())
            {
                var wb = new XLWorkbook();
                wb.AddWorksheet("Sheet1").FirstCell().SetValue("\u0018");
                wb.SaveAs(stream);
                data = stream.ToArray();
            }

            using (var stream = new MemoryStream(data))
            {
                var wb = new XLWorkbook(stream);
                Assert.AreEqual("\u0018", wb.Worksheets.First().FirstCell().Value);
            }
        }

        [Test]
        public void CanClearDateTimeCellValue()
        {
            using (var ms = new MemoryStream())
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.AddWorksheet("Sheet1");
                    var c = ws.FirstCell();
                    c.SetValue(new DateTime(2017, 10, 08));
                    Assert.AreEqual(XLDataType.DateTime, c.DataType);
                    Assert.AreEqual(new DateTime(2017, 10, 08), c.Value);

                    wb.SaveAs(ms);
                }

                using (var wb = new XLWorkbook(ms))
                {
                    var ws = wb.Worksheets.First();
                    var c = ws.FirstCell();
                    Assert.AreEqual(XLDataType.DateTime, c.DataType);
                    Assert.AreEqual(new DateTime(2017, 10, 08), c.Value);

                    c.Clear();
                    wb.Save();
                }

                using (var wb = new XLWorkbook(ms))
                {
                    var ws = wb.Worksheets.First();
                    var c = ws.FirstCell();
                    Assert.AreEqual(XLDataType.Blank, c.DataType);
                    Assert.True(c.IsEmpty());
                }
            }
        }

        [Test]
        public void ClearCellRemovesSparkline()
        {
            IXLWorksheet ws = new XLWorkbook().Worksheets.Add("Sheet1");
            ws.SparklineGroups.Add("B1:B3", "C1:E3");

            ws.Cell("B1").Clear(XLClearOptions.All);
            ws.Cell("B2").Clear(XLClearOptions.Sparklines);

            Assert.AreEqual(1, ws.SparklineGroups.Single().Count());
            Assert.IsFalse(ws.Cell("B1").HasSparkline);
            Assert.IsFalse(ws.Cell("B2").HasSparkline);
            Assert.IsTrue(ws.Cell("B3").HasSparkline);
        }

        [Test]
        public void CurrentRegion()
        {
            // Partially based on sample in https://github.com/ClosedXML/ClosedXML/issues/120
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");

                ws.Cell("B1").SetValue("x")
                    .CellBelow().SetValue("x")
                    .CellBelow().SetValue("x");

                ws.Cell("C1").SetValue("x")
                    .CellBelow().SetValue("x")
                    .CellBelow().SetValue("x");

                //Deliberately D2
                ws.Cell("D2").SetValue("x")
                    .CellBelow().SetValue("x");

                ws.Cell("G1").SetValue("x")
                    .CellBelow() // skip a cell
                    .CellBelow().SetValue("x")
                    .CellBelow().SetValue("x");

                // Deliberately H2
                ws.Cell("H2").SetValue("x")
                    .CellBelow().SetValue("x")
                    .CellBelow().SetValue("x");

                // A diagonal
                ws.Cell("E8").SetValue("x")
                    .CellBelow().CellRight().SetValue("x")
                    .CellBelow().CellRight().SetValue("x")
                    .CellBelow().CellRight().SetValue("x")
                    .CellBelow().CellRight().SetValue("x");

                Assert.AreEqual("A10:A10", ws.Cell("A10").CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("B5:B5", ws.Cell("B5").CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("P1:P1", ws.Cell("P1").CurrentRegion.RangeAddress.ToString());

                Assert.AreEqual("B1:D3", ws.Cell("D3").CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("B1:D4", ws.Cell("D4").CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("B1:E4", ws.Cell("E4").CurrentRegion.RangeAddress.ToString());

                foreach (var c in ws.Range("B1:D3").Cells())
                {
                    Assert.AreEqual("B1:D3", c.CurrentRegion.RangeAddress.ToString());
                }

                foreach (var c in ws.Range("A1:A3").Cells())
                {
                    Assert.AreEqual("A1:D3", c.CurrentRegion.RangeAddress.ToString());
                }

                Assert.AreEqual("A1:D4", ws.Cell("A4").CurrentRegion.RangeAddress.ToString());

                foreach (var c in ws.Range("E1:E3").Cells())
                {
                    Assert.AreEqual("B1:E3", c.CurrentRegion.RangeAddress.ToString());
                }

                Assert.AreEqual("B1:E4", ws.Cell("E4").CurrentRegion.RangeAddress.ToString());

                //// SECOND REGION
                foreach (var c in ws.Range("F1:F4").Cells())
                {
                    Assert.AreEqual("F1:H4", c.CurrentRegion.RangeAddress.ToString());
                }

                Assert.AreEqual("F1:H5", ws.Cell("F5").CurrentRegion.RangeAddress.ToString());

                //// DIAGONAL
                Assert.AreEqual("E8:I12", ws.Cell("E8").CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("E8:I12", ws.Cell("F9").CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("E8:I12", ws.Cell("G10").CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("E8:I12", ws.Cell("H11").CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("E8:I12", ws.Cell("I12").CurrentRegion.RangeAddress.ToString());

                Assert.AreEqual("E8:I12", ws.Cell("G9").CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("E8:I12", ws.Cell("F10").CurrentRegion.RangeAddress.ToString());

                Assert.AreEqual("D7:I12", ws.Cell("D7").CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("E8:J13", ws.Cell("J13").CurrentRegion.RangeAddress.ToString());

                // Four corners of a sheet
                Assert.AreEqual("A1:D3", ws.Cell(1, 1).CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("XFD1:XFD1", ws.Cell(1, XLHelper.MaxColumnNumber).CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("XFD1048576:XFD1048576", ws.Cell(XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber).CurrentRegion.RangeAddress.ToString());
                Assert.AreEqual("A1048576:A1048576", ws.Cell(XLHelper.MaxRowNumber, 1).CurrentRegion.RangeAddress.ToString());
            }
        }

        // https://github.com/ClosedXML/ClosedXML/issues/630
        [Test]
        public void ConsiderEmptyValueAsNumericInSumFormula()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");

                ws.Cell("A1").SetValue("Empty");
                ws.Cell("A2").SetValue("Numeric");
                ws.Cell("A3").SetValue("Copy of numeric");

                ws.Cell("B2").SetFormulaA1("=B1");
                ws.Cell("B3").SetFormulaA1("=B2");

                ws.Cell("C2").SetFormulaA1("=SUM(C1)");
                ws.Cell("C3").SetFormulaA1("=C2");

                var b1 = ws.Cell("B1").Value;
                var b2 = ws.Cell("B2").Value;
                var b3 = ws.Cell("B3").Value;

                Assert.AreEqual(Blank.Value, b1);
                Assert.AreEqual(0, b2);
                Assert.AreEqual(0, b3);

                var c1 = ws.Cell("C1").Value;
                var c2 = ws.Cell("C2").Value;
                var c3 = ws.Cell("C3").Value;

                Assert.AreEqual(Blank.Value, c1);
                Assert.AreEqual(0, c2);
                Assert.AreEqual(0, c3);
            }
        }

        [Test]
        public void SetFormulaA1AffectsR1C1()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");
                var cell = ws.Cell(1, 1);
                cell.FormulaR1C1 = "R[1]C";

                cell.FormulaA1 = "B2";

                Assert.AreEqual("R[1]C[1]", cell.FormulaR1C1);
            }
        }

        [Test]
        public void SetFormulaR1C1AffectsA1()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");
                var cell = ws.Cell(1, 1);
                cell.FormulaA1 = "A2";

                cell.FormulaR1C1 = "R[1]C[1]";

                Assert.AreEqual("B2", cell.FormulaA1);
            }
        }

        [TestCase(" = 1 + SUM({ 1; 7})  - A8  ", "1 + SUM({ 1; 7})  - A8")]
        public void FormulaA1_setter_trims_and_removes_equal_if_present(string formula, string expectedResult)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaA1 = formula;
            Assert.AreEqual(expectedResult, ws.Cell("A1").FormulaA1);
        }

        [TestCase(" =  1 +   R[1]C[7]  ", "1 +   R[1]C[7]")]
        public void FormulaR1C1_setter_trims_and_removes_equal_if_present(string formula, string expectedResult)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").FormulaR1C1 = formula;
            Assert.AreEqual(expectedResult, ws.Cell("A1").FormulaR1C1);
        }

        [Test]
        public void FormulaWithCircularReferenceFails()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");
                var A1 = ws.Cell("A1");
                var A2 = ws.Cell("A2");
                A1.FormulaA1 = "A2 + 1";
                A2.FormulaA1 = "A1 + 1";

                Assert.Throws(
                    Is.TypeOf<InvalidOperationException>().And.Message.Contains("cycle"),
                    () => _ = A1.Value);
                Assert.Throws(
                    Is.TypeOf<InvalidOperationException>().And.Message.Contains("cycle"),
                    () => _ = A2.Value);
            }
        }

        [Test]
        public void InvalidFormulaShiftProducesREF()
        {
            using (var ms = new MemoryStream())
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.Worksheets.Add("Sheet1");
                    ws.Cell("A1").Value = 1;
                    ws.Cell("B1").Value = 2;
                    ws.Cell("B2").FormulaA1 = "=A1+B1";

                    Assert.AreEqual(3, ws.Cell("B2").Value);

                    ws.Range("B2").CopyTo(ws.Range("A2"));
                    var fA2 = ws.Cell("A2").FormulaA1;

                    wb.SaveAs(ms);

                    Assert.AreEqual("#REF!+A1", fA2);
                }

                using (var wb2 = new XLWorkbook(ms))
                {
                    var fA2 = wb2.Worksheets.First().Cell("A2").FormulaA1;
                    Assert.AreEqual("#REF!+A1", fA2);
                }
            }
        }

        [Test]
        public void FormulaWithCircularReferenceFails2()
        {
            var cell = new XLWorkbook().Worksheets.Add("Sheet1").FirstCell();
            cell.FormulaA1 = "A1";
            Assert.Throws<InvalidOperationException>(() =>
            {
                var _ = cell.Value;
            });
        }

        [Test]
        public void TryGetValueFormula_EvaluationFail_ReturnFalse()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");
                var A1 = ws.Cell("A1");
                var A2 = ws.Cell("A2");
                var A3 = ws.Cell("A3");
                A1.FormulaA1 = "A2 + 1";
                A2.FormulaA1 = "A1 + 1";

                Assert.IsFalse(A1.TryGetValue(out String _));
                Assert.IsFalse(A2.TryGetValue(out String _));
                Assert.IsTrue(A3.TryGetValue(out String _));
            }
        }

        [Test]
        public void ToStringNoFormatString()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet1");
            var c = ws.FirstCell().CellBelow(2).CellRight(3);

            Assert.AreEqual("D3", c.ToString());
        }

        [Test]
        [TestCase("D3", "A")]
        [TestCase("YEAR(DATE(2018, 1, 1))", "F")]
        [TestCase("YEAR(DATE(2018, 1, 1))", "f")]
        [TestCase("0000.00", "NF")]
        [TestCase("0000.00", "nf")]
        [TestCase("FFFF0000", "fg")]
        [TestCase("Color Theme: Accent5, Tint: 0", "BG")]
        [TestCase("2018.00", "v")]
        public void ToStringFormatString(string expected, string format)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet1");
            var c = ws.FirstCell().CellBelow(2).CellRight(3);

            var formula = "YEAR(DATE(2018, 1, 1))";
            c.FormulaA1 = formula;

            var numberFormat = "0000.00";
            c.Style.NumberFormat.Format = numberFormat;

            c.Style.Font.FontColor = XLColor.Red;
            c.Style.Fill.BackgroundColor = XLColor.FromTheme(XLThemeColor.Accent5);

            Assert.AreEqual(expected, c.ToString(format));

            Assert.Throws<FormatException>(() => c.ToString("dummy"));
        }

        [Test]
        public void ToStringInvalidFormat()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet1");
            var c = ws.FirstCell();

            Assert.Throws<FormatException>(() => c.ToString("dummy"));
        }

        [Test]
        public void Property_Active_is_true_when_cell_has_same_address_as_active_cell_in_worksheet()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            Assert.IsNull(ws.ActiveCell);
            Assert.False(ws.Cell(1, 1).Active);

            ws.ActiveCell = ws.Cell("C4");
            Assert.True(ws.Cell("C4").Active);
            Assert.False(ws.Cell("C5").Active);

            ws.ActiveCell = null;
            Assert.False(ws.Cell("C4").Active);
        }

        [Test]
        public void Property_Active_deactivates_cell_only_when_the_cell_is_active()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.ActiveCell = ws.Cell("A2");

            ws.Cell("B2").Active = false;
            Assert.AreEqual(ws.Cell("A2"), ws.ActiveCell);

            ws.Cell("A2").Active = false;
            Assert.IsNull(ws.ActiveCell);
        }

        [Test]
        public void Property_Active_sets_cell_as_active_cell_of_worksheet()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            Assert.IsNull(ws.ActiveCell);

            ws.Cell("B2").Active = true;
            Assert.AreEqual(ws.Cell("B2"), ws.ActiveCell);
        }

        [TestCase("PY(4)", "_xlfn._xlws.PY(4)")]
        [TestCase("5 + py(abs(4) )", "5 + _xlfn._xlws.PY(abs(4) )")]
        [TestCase("COT(COTH(A5 + 2 * SIN(B7)))", "_xlfn.COT(_xlfn.COTH(A5 + 2 * SIN(B7)))")]
        [TestCase("_xlfn.COT(_xlfn.COTH(A5 + 2 * SIN(B7)))", "_xlfn.COT(_xlfn.COTH(A5 + 2 * SIN(B7)))")]
        public void FormulaA1_adds_prefix_to_future_functions(string formula, string expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cell = ws.Cell("A1");
            cell.FormulaA1 = formula;

            Assert.AreEqual(expected, cell.FormulaA1);
        }

        [TestCase("PY(4)", "_xlfn._xlws.PY(4)")]
        [TestCase("5 + py(abs(4) )", "5 + _xlfn._xlws.PY(abs(4) )")]
        [TestCase("COT(COTH(R[3]C[5] + 2 * SIN(R[7]C[2])))", "_xlfn.COT(_xlfn.COTH(R[3]C[5] + 2 * SIN(R[7]C[2])))")]
        [TestCase("_xlfn.COT(_xlfn.COTH(R[3]C[5] + 2 * SIN(R[7]C[2])))", "_xlfn.COT(_xlfn.COTH(R[3]C[5] + 2 * SIN(R[7]C[2])))")]
        public void FormulaR1C1_adds_prefix_to_future_functions(string formula, string expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cell = ws.Cell("A1");
            cell.FormulaR1C1 = formula;

            Assert.AreEqual(expected, cell.FormulaR1C1);
        }

        [TestCase("CONCAT(A1")]
        [TestCase("1 + COT(")]
        public void FormulaA1_keeps_unparsable_formula_with_future_function(string formula)
        {
            // The setter does not parse a formula without a future function. The setter must also
            // accept a formula with a future function when the parser cannot add the prefix.
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cell = ws.Cell("A1");
            cell.FormulaA1 = formula;

            Assert.AreEqual(formula, cell.FormulaA1);
        }

        [Test]
        public void FormulaA1_adds_prefix_to_all_future_functions()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cell = ws.Cell("A1");
            foreach (var functionNames in XLConstants.FutureFunctionMap.Value)
            {
                cell.FormulaA1 = functionNames.Key + "()";
                Assert.AreEqual(functionNames.Value + "()", cell.FormulaA1);
            }
        }

        [Test]
        public void Insert_of_null_data_returns_null()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cell = ws.Cell("A1");

            Assert.IsNull(cell.InsertData((System.Collections.IEnumerable)null));
            Assert.IsNull(cell.InsertData("Text"));
            Assert.IsNull(cell.InsertData((System.Collections.IEnumerable)null, true));
            Assert.IsNull(cell.InsertData((DataTable)null));
            Assert.IsNull(cell.InsertTable((DataTable)null));
            Assert.IsNull(cell.InsertTable(new DataTable()));
            Assert.IsTrue(ws.IsEmpty());
        }

        [Test]
        public void Cell_without_merge_or_sparkline_returns_null()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cell = ws.Cell("A1");

            Assert.IsNull(cell.MergedRange());
            Assert.IsNull(cell.Sparkline);
            Assert.IsNull(cell.FormulaReference);
        }

        [Test]
        public void Formula_can_be_cleared_with_null()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cell = ws.Cell("A1");
            cell.FormulaA1 = "1+2";

            cell.FormulaA1 = null;

            Assert.IsFalse(cell.HasFormula);
            Assert.AreEqual(String.Empty, cell.FormulaA1);
        }

        [Test]
        public void Copy_of_sparkline_without_source_data_is_skipped()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.SparklineGroups.Add(ws.Cell("A1"), null);

            ws.Cell("B1").CopyFrom(ws.Cell("A1"));

            Assert.IsTrue(ws.Cell("A1").HasSparkline);
            Assert.IsFalse(ws.Cell("B1").HasSparkline);
        }

        [TestCase("Plain text")]
        [TestCase("a_x000D_b")]
        [TestCase("_x0041__x0042_C")]
        [TestCase("a_x005F_x000D_")]
        [TestCase("a_xZZZZ_b")]
        [TestCase("a_x00")]
        [Issue("92")]
        public void GetValue_of_text_is_the_same_as_the_text_of_the_value(string text)
        {
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1");
            cell.Value = text;

            Assert.AreEqual(text, cell.GetValue<string>());
            Assert.AreEqual(text, cell.GetText());
        }

        [Test]
        [Issue("92")]
        public void GetValue_of_text_after_a_load_is_the_saved_text()
        {
            const string text = "a_x0041_ b";
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                wb.AddWorksheet().Cell("A1").Value = text;
                wb.SaveAs(ms);
            }

            using var loaded = new XLWorkbook(ms);
            var cell = loaded.Worksheets.First().Cell("A1");

            Assert.AreEqual(text, cell.GetValue<string>());
            Assert.AreEqual(text, cell.GetText());
        }

        [Test]
        [Issue("130")]
        public void Range_copy_after_last_column_throws_and_keeps_the_target()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B2").Value = 1;
            ws.Cell("C2").Value = 2;
            ws.Cell("XFD5").Value = "Target";

            Assert.That(() => ws.Range("B2:C2").CopyTo(ws.Cell("XFD5")),
                Throws.InvalidOperationException.With.Message.EqualTo("The copy does not fit in the sheet. The source cells in Sheet1!C2 have their copy after the last row or the last column."));

            Assert.AreEqual("Target", ws.Cell("XFD5").Value);
        }

        [Test]
        [Issue("130")]
        public void Range_copy_after_last_row_throws_and_keeps_the_target()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B2").Value = 1;
            ws.Cell("B4").Value = 2;
            ws.Cell("D1048575").Value = "Target";

            Assert.Throws<InvalidOperationException>(() => ws.Range("B2:B4").CopyTo(ws.Cell("D1048575")));

            Assert.AreEqual("Target", ws.Cell("D1048575").Value);
        }

        [Test]
        [Issue("130")]
        public void Range_copy_with_empty_cells_after_last_row_or_last_column_copies_the_used_cells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B2").Value = 1;
            ws.Cell("B3").Value = 2;

            // The source cells that have their copy after the last row or the last column are empty, so the copy fits.
            ws.Range("B2:C4").CopyTo(ws.Cell("XFD1048575"));

            Assert.AreEqual(1, ws.Cell("XFD1048575").Value);
            Assert.AreEqual(2, ws.Cell("XFD1048576").Value);
        }

        [Test]
        [Issue("130")]
        public void Range_copy_of_merged_range_after_last_column_throws_and_keeps_the_target()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:C2").Merge();
            ws.Cell("B2").Value = 1;
            ws.Cell("XFD5").Value = "Target";

            Assert.That(() => ws.Range("B2:C2").CopyTo(ws.Cell("XFD5")),
                Throws.InvalidOperationException.With.Message.EqualTo("The copy does not fit in the sheet. The source cells in Sheet1!B2:C2 have their copy after the last row or the last column."));

            Assert.AreEqual("Target", ws.Cell("XFD5").Value);
            Assert.False(ws.Cell("XFD5").IsMerged());
        }

        [Test]
        [Issue("130")]
        public void Row_copy_to_cell_after_first_column_throws_when_used_cell_is_after_last_column()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("XFD2").Value = 1;
            ws.Cell("B5").Value = "Target";

            Assert.That(() => ws.Row(2).CopyTo(ws.Cell("B5")),
                Throws.InvalidOperationException.With.Message.EqualTo("The copy does not fit in the sheet. The source cells in Sheet1!XFD2 have their copy after the last row or the last column."));

            Assert.AreEqual("Target", ws.Cell("B5").Value);
        }

        [Test]
        [Issue("130")]
        public void Column_copy_to_cell_after_first_row_copies_the_used_cells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B1").Value = 1;
            ws.Cell("B3").Value = 2;

            ws.Column(2).CopyTo(ws.Cell("D5"));

            Assert.AreEqual(1, ws.Cell("D5").Value);
            Assert.AreEqual(2, ws.Cell("D7").Value);
        }

        [Test]
        public void Range_copy_copies_only_the_part_of_the_data_validation_in_the_source()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:Z2").CreateDataValidation().WholeNumber.Between(1, 10);

            ws.Range("B2:C2").CopyTo(ws.Cell("XFC5"));

            var validation = ws.Cell("XFC5").GetDataValidation();
            Assert.AreEqual("XFC5:XFD5", validation.Ranges.Single().RangeAddress.ToString());
            Assert.AreEqual(XLAllowedValues.WholeNumber, validation.AllowedValues);
        }

        [Test]
        public void Range_copy_does_not_put_data_validation_outside_the_target()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("B2:Z2").CreateDataValidation().WholeNumber.Between(1, 10);

            ws.Range("B2:C2").CopyTo(ws.Cell("E5"));

            Assert.True(ws.Cell("F5").HasDataValidation);
            Assert.False(ws.Cell("G5").HasDataValidation);
        }
    }
}
