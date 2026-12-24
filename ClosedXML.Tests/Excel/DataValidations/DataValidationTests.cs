using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.DataValidations
{
    [TestFixture]
    public class DataValidationTests
    {
        [Test]
        public void Validation_Reference_List_Values_From_Separate_Sheet()
        {
            var wb = new XLWorkbook();
            IXLWorksheet valuesSheet = wb.Worksheets.Add("ValuesSheet");
            IXLCell cell = valuesSheet.Cell("E1");
            cell.SetValue("Value 1");
            cell = cell.CellBelow();
            cell.SetValue("Value 2");
            cell = cell.CellBelow();
            cell.SetValue("Value 3");
            cell = cell.CellBelow();
            cell.SetValue("Value 4");

            IXLWorksheet uiSheet = wb.Worksheets.Add("UI Sheet");
            uiSheet.Cell("A1").SetValue("Cell below has validation with references to the 'ValuesSheet'.");
            cell = uiSheet.Cell("A2");
            cell.GetDataValidation().List(valuesSheet.Range("ValuesSheet!$E$1:$E$4"));

            Assert.AreEqual(XLAllowedValues.List, cell.GetDataValidation().AllowedValues);
            Assert.AreEqual("ValuesSheet!$E$1:$E$4", cell.GetDataValidation().Value);
        }

        [Test]
        public void Validation_1()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("Data Validation Issue");
            IXLCell cell = ws.Cell("E1");
            cell.SetValue("Value 1");
            cell = cell.CellBelow();
            cell.SetValue("Value 2");
            cell = cell.CellBelow();
            cell.SetValue("Value 3");
            cell = cell.CellBelow();
            cell.SetValue("Value 4");

            ws.Cell("A1").SetValue("Cell below has Validation Only.");
            cell = ws.Cell("A2");
            cell.GetDataValidation().List(ws.Range("$E$1:$E$4"));

            ws.Cell("B1").SetValue("Cell below has Validation with a title.");
            cell = ws.Cell("B2");
            cell.GetDataValidation().List(ws.Range("$E$1:$E$4"));
            cell.GetDataValidation().InputTitle = "Title for B2";

            Assert.AreEqual(XLAllowedValues.List, cell.GetDataValidation().AllowedValues);
            Assert.AreEqual("'Data Validation Issue'!$E$1:$E$4", cell.GetDataValidation().Value);
            Assert.AreEqual("Title for B2", cell.GetDataValidation().InputTitle);

            ws.Cell("C1").SetValue("Cell below has Validation with a message.");
            cell = ws.Cell("C2");
            cell.GetDataValidation().List(ws.Range("$E$1:$E$4"));
            cell.GetDataValidation().InputMessage = "Message for C2";

            Assert.AreEqual(XLAllowedValues.List, cell.GetDataValidation().AllowedValues);
            Assert.AreEqual("'Data Validation Issue'!$E$1:$E$4", cell.GetDataValidation().Value);
            Assert.AreEqual("Message for C2", cell.GetDataValidation().InputMessage);

            ws.Cell("D1").SetValue("Cell below has Validation with title and message.");
            cell = ws.Cell("D2");
            cell.GetDataValidation().List(ws.Range("$E$1:$E$4"));
            cell.GetDataValidation().InputTitle = "Title for D2";
            cell.GetDataValidation().InputMessage = "Message for D2";

            Assert.AreEqual(XLAllowedValues.List, cell.GetDataValidation().AllowedValues);
            Assert.AreEqual("'Data Validation Issue'!$E$1:$E$4", cell.GetDataValidation().Value);
            Assert.AreEqual("Title for D2", cell.GetDataValidation().InputTitle);
            Assert.AreEqual("Message for D2", cell.GetDataValidation().InputMessage);
        }

        [Test]
        public void Validation_2()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("Sheet1");
            ws.Cell("A1").SetValue("A");
            ws.Cell("B1").CreateDataValidation().Custom("Sheet1!A1");

            IXLWorksheet ws2 = wb.AddWorksheet("Sheet2");
            ws2.Cell("A1").SetValue("B");
            ws.Cell("B1").CopyTo(ws2.Cell("B1"));

            Assert.AreEqual("Sheet1!A1", ws2.Cell("B1").GetDataValidation().Value);
        }

        [Test, Ignore("Wait for proper formula shifting (#686)")]
        public void Validation_3()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("Sheet1");
            ws.Cell("A1").SetValue("A");
            ws.Cell("B1").CreateDataValidation().Custom("A1");
            ws.FirstRow().InsertRowsAbove(1);

            Assert.AreEqual("A2", ws.Cell("B2").GetDataValidation().Value);
        }

        [Test]
        public void Validation_4()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("Sheet1");
            ws.Cell("A1").SetValue("A");
            ws.Cell("B1").CreateDataValidation().Custom("A1");
            ws.Cell("B1").CopyTo(ws.Cell("B2"));
            Assert.AreEqual("A2", ws.Cell("B2").GetDataValidation().Value);
        }

        [Test, Ignore("Wait for proper formula shifting (#686)")]
        public void Validation_5()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("Sheet1");
            ws.Cell("A1").SetValue("A");
            ws.Cell("B1").CreateDataValidation().Custom("A1");
            ws.FirstColumn().InsertColumnsBefore(1);

            Assert.AreEqual("B1", ws.Cell("C1").GetDataValidation().Value);
        }

        [Test]
        public void Validation_6()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("Sheet1");
            ws.Cell("A1").SetValue("A");
            ws.Cell("B1").CreateDataValidation().Custom("A1");
            ws.Cell("B1").CopyTo(ws.Cell("C1"));
            Assert.AreEqual("B1", ws.Cell("C1").GetDataValidation().Value);
        }

        [Test]
        public void Validation_persists_on_Cell_DataValidation()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("People");

            ws.FirstCell().SetValue("Categories")
                .CellBelow().SetValue("A")
                .CellBelow().SetValue("B");

            IXLTable table = ws.RangeUsed().CreateTable();

            IXLDataValidation dv = table.DataRange.CreateDataValidation();
            dv.ErrorTitle = "Error";

            Assert.AreEqual("Error", table.DataRange.FirstCell().GetDataValidation().ErrorTitle);
        }

        [Test]
        public void Validation_persists_on_Worksheet_DataValidations()
        {
            var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("People");

            ws.FirstCell().SetValue("Categories")
                .CellBelow().SetValue("A");

            IXLTable table = ws.RangeUsed().CreateTable();

            IXLDataValidation dv = table.DataRange.CreateDataValidation();
            dv.ErrorTitle = "Error";

            Assert.AreEqual("Error", ws.DataValidations.Single().ErrorTitle);
        }

        [Test]
        [TestCase("A1:C3", 5, false, "A1:C3")]
        [TestCase("A1:C3", 2, false, "A1:C4")]
        [TestCase("A1:C3", 1, false, "A2:C4")]
        [TestCase("A1:C3", 5, true, "A1:C3")]
        [TestCase("A1:C3", 2, true, "A1:C4")]
        [TestCase("A1:C3", 1, true, "A2:C4")]
        public void DataValidationShiftedOnRowInsert(string initialAddress, int rowNum, bool setValue, string expectedAddress)
        {
            //Arrange
            var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("DataValidation");
            var validation = ws.Range(initialAddress).CreateDataValidation();
            validation.WholeNumber.Between(0, 100);
            if (setValue)
                ws.Range(initialAddress).Value = 50;

            //Act
            ws.Row(rowNum).InsertRowsAbove(1);

            //Assert
            Assert.AreEqual(1, ws.DataValidations.Count());
            Assert.AreEqual(1, ws.DataValidations.First().Ranges.Count());
            Assert.AreEqual(expectedAddress, ws.DataValidations.First().Ranges.First().RangeAddress.ToString());
        }

        [Test]
        [TestCase("A1:C3", 5, false, "A1:C3")]
        [TestCase("A1:C3", 2, false, "A1:D3")]
        [TestCase("A1:C3", 1, false, "B1:D3")]
        [TestCase("A1:C3", 5, true, "A1:C3")]
        [TestCase("A1:C3", 2, true, "A1:D3")]
        [TestCase("A1:C3", 1, true, "B1:D3")]
        public void DataValidationShiftedOnColumnInsert(string initialAddress, int columnNum, bool setValue, string expectedAddress)
        {
            //Arrange
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("DataValidation");
            var validation = ws.Range(initialAddress).CreateDataValidation();
            validation.WholeNumber.Between(0, 100);
            if (setValue)
                ws.Range(initialAddress).Value = 50;

            //Act
            ws.Column(columnNum).InsertColumnsBefore(1);

            //Assert
            Assert.AreEqual(1, ws.DataValidations.Count());
            Assert.AreEqual(1, ws.DataValidations.First().Ranges.Count());
            Assert.AreEqual(expectedAddress, ws.DataValidations.First().Ranges.First().RangeAddress.ToString());
        }

        [Test]
        public void DataValidationClearSplitsRange()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("DataValidation");
                var validation = ws.Range("A1:C3").CreateDataValidation();
                validation.WholeNumber.Between(0, 100);

                //Act
                ws.Cell("B2").Clear(XLClearOptions.DataValidation);

                //Assert
                Assert.IsFalse(ws.Cell("B2").HasDataValidation);
                Assert.IsTrue(ws.Range("A1:C3").Cells().Where(c => c.Address.ToString() != "B2").All(c => c.HasDataValidation));
            }
        }

        [Test]
        public void NewDataValidationSplitsRange()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.Worksheets.Add("DataValidation");
                var validation = ws.Range("A1:C3").CreateDataValidation();
                validation.WholeNumber.Between(10, 100);

                //Act
                ws.Cell("B2").CreateDataValidation().WholeNumber.Between(-100, -0);

                //Assert
                Assert.AreEqual("-100", ws.Cell("B2").GetDataValidation().MinValue);
                Assert.IsTrue(ws.Range("A1:C3").Cells().Where(c => c.Address.ToString() != "B2").All(c => c.HasDataValidation));
                Assert.IsTrue(ws.Range("A1:C3").Cells().Where(c => c.Address.ToString() != "B2")
                                .All(c => c.GetDataValidation().MinValue == "10"));
            }
        }

        [Test]
        public void ListLengthOverflow()
        {
            var values = string.Join(",", Enumerable.Range(1, 20)
                .Select(i => Guid.NewGuid().ToString("N")));

            Assert.True(values.Length > 255);

            using (var wb = new XLWorkbook())
            {
                var dv = wb.AddWorksheet("Sheet 1").Cell(1, 1).GetDataValidation();

                Assert.Throws<ArgumentOutOfRangeException>(() => dv.List(values));
                Assert.Throws<ArgumentOutOfRangeException>(() =>
                {
                    dv.TextLength.Between(0, 5);
                    dv.MinValue = values;
                });

                Assert.Throws<ArgumentOutOfRangeException>(() =>
                {
                    dv.TextLength.Between(0, 5);
                    dv.MaxValue = values;
                });
            }
        }

        [Test]
        public void DataValidationHasWorksheetAndRangesWhenCreated()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                var range = ws.Range("A1:A3");

                var dv = range.CreateDataValidation();

                Assert.AreSame(ws, ((XLDataValidation)dv).Worksheet);
                Assert.AreSame(range, dv.Ranges.Single());
            }
        }

        [Test]
        public void CanAddRangeFromSameWorksheet()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                var range1 = ws.Range("A1:A3");
                var range2 = ws.Range("C1:C3");
                var ranges3 = ws.Ranges("D1:D3,F1:F3");
                var dv = range1.CreateDataValidation();

                dv.AddRange(range2);
                dv.AddRanges(ranges3);

                Assert.IsTrue(dv.Ranges.Any(r => r == range1));
                Assert.IsTrue(dv.Ranges.Any(r => r == range2));
                Assert.IsTrue(dv.Ranges.Any(r => r == ranges3.First()));
                Assert.IsTrue(dv.Ranges.Any(r => r == ranges3.Last()));
            }
        }

        [Test]
        public void CanAddRangeFromAnotherWorksheet()
        {
            using (var wb = new XLWorkbook())
            {
                var ws1 = wb.AddWorksheet();
                var ws2 = wb.AddWorksheet();
                var range1 = ws1.Range("A1:A3");
                var range2 = ws2.Range("C1:C3");
                var dv = range1.CreateDataValidation();

                dv.AddRange(range2);

                Assert.IsTrue(dv.Ranges.Any(r => r != range2 && r.RangeAddress.ToString() == range2.RangeAddress.ToString()));
            }
        }

        [Test]
        public void CanClearRanges()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                var range1 = ws.Range("A1:A3");
                var range2 = ws.Range("C1:C3");
                var ranges3 = ws.Ranges("D1:D3,F1:F3");
                var dv = range1.CreateDataValidation();
                dv.AddRange(range2);
                dv.AddRanges(ranges3);

                dv.ClearRanges();

                Assert.IsEmpty(dv.Ranges);
            }
        }

        [Test]
        public void CanRemoveExistingRange()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                var range1 = ws.Range("A1:A3");
                var range2 = ws.Range("C1:C3");

                var dv = range1.CreateDataValidation();
                dv.AddRange(range2);

                dv.RemoveRange(range1);

                Assert.AreSame(range2, dv.Ranges.Single());
            }
        }

        [Test]
        public void RemovingExistingRangeDoesNoFail()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                var range1 = ws.Range("A1:A3");
                var range2 = ws.Range("C1:C3");

                var dv = range1.CreateDataValidation();

                dv.RemoveRange(range2);
                dv.RemoveRange(null);

                Assert.AreSame(range1, dv.Ranges.Single());
            }
        }

        [TestCase(false)]
        [TestCase(true)]
        [Issue("184")]
        public void Copy_to_one_cell_keeps_the_data_validation_of_the_other_cells(bool sourceHasValidation)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:A10").CreateDataValidation().WholeNumber.Between(1, 5);
            if (sourceHasValidation)
                ws.Cell("C1").CreateDataValidation().List("\"a,b\"");

            ws.Cell("C1").CopyTo("A5");

            Assert.AreEqual(XLAllowedValues.WholeNumber, ws.Cell("A4").GetDataValidation().AllowedValues);
            Assert.AreEqual(XLAllowedValues.WholeNumber, ws.Cell("A6").GetDataValidation().AllowedValues);
            Assert.AreEqual(sourceHasValidation, ws.Cell("A5").HasDataValidation);
            if (sourceHasValidation)
                Assert.AreEqual(XLAllowedValues.List, ws.Cell("A5").GetDataValidation().AllowedValues);
        }

        [TestCase("A1", "A2:A10", "B2>5")]
        [TestCase("A5", "A1:A4 A6:A10", "B1>5")]
        [Issue("184")]
        public void Copy_to_one_cell_keeps_the_formula_of_the_other_cells(string target, string expectedRanges, string expectedFormula)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:A10").CreateDataValidation().Custom("B1>5");

            ws.Cell("C1").CopyTo(target);

            var validation = ws.DataValidations.Single();
            Assert.AreEqual(expectedRanges, validation.Ranges.ToSpaceList());
            Assert.AreEqual(expectedFormula, validation.Value);
        }

        [Test]
        [Issue("184")]
        public void Copy_to_the_only_cell_of_a_data_validation_removes_it()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").CreateDataValidation().Custom("B1>5");

            ws.Cell("C1").CopyTo("A1");

            Assert.IsFalse(ws.DataValidations.Any());
        }

        [Test]
        [Issue("184")]
        public void Copy_to_a_cell_in_the_first_row_of_a_data_validation_keeps_the_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:C3").CreateDataValidation().Custom("E1>5");

            ws.Cell("H1").CopyTo("B1");

            var validation = ws.DataValidations.Single();
            Assert.AreEqual("A1", validation.Ranges.First().RangeAddress.FirstAddress.ToString());
            Assert.AreEqual("E1>5", validation.Value);
            Assert.IsFalse(ws.Cell("B1").HasDataValidation);
            Assert.IsTrue(ws.Cell("C1").HasDataValidation);
            Assert.IsTrue(ws.Cell("B2").HasDataValidation);
        }

        [Test]
        [Issue("184")]
        public void Copy_of_a_range_to_the_first_cell_moves_the_formula_of_the_other_cells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:A10").CreateDataValidation().Custom("B1>5");

            ws.Range("C1:C1").CopyTo(ws.Cell("A1"));

            var validation = ws.DataValidations.Single();
            Assert.AreEqual("A2:A10", validation.Ranges.ToSpaceList());
            Assert.AreEqual("B2>5", validation.Value);
        }

        [TestCase(true)]
        [TestCase(false)]
        [Issue("184")]
        public void Copy_of_a_range_over_its_own_data_validation_keeps_the_formula_of_each_cell(bool consolidate)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:A4").CreateDataValidation().Custom("B1>5");

            ws.Range("A2:A4").CopyTo(ws.Cell("A1"));

            Assert.AreEqual("B1>5", ws.Cell("A3").GetDataValidation().Value);
            Assert.AreEqual("B4>5", ws.Cell("A4").GetDataValidation().Value);

            using var ms = new MemoryStream();
            wb.SaveAs(ms, new SaveOptions { ConsolidateDataValidationRanges = consolidate });
            using var loaded = new XLWorkbook(ms);
            var validations = loaded.Worksheets.Single().DataValidations.Select(dv => dv.Ranges.ToSpaceList() + " " + dv.Value);
            CollectionAssert.AreEquivalent(consolidate ? new[] { "A1:A4 B1>5" } : new[] { "A1:A3 B1>5", "A4:A4 B4>5" }, validations);
        }

        [Test]
        [Issue("184")]
        public void Copy_of_a_range_in_one_data_validation_keeps_the_formula_of_each_cell()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:A10").CreateDataValidation().Custom("B1>5");

            ws.Range("A5:A6").CopyTo(ws.Cell("A1"));

            var validations = ws.DataValidations.Select(dv => dv.Ranges.ToSpaceList() + " " + dv.Value);
            CollectionAssert.AreEquivalent(new[] { "A1:A2 B1>5", "A3:A10 B3>5" }, validations);
        }

        [Test]
        [Issue("184")]
        public void Clear_of_the_first_cell_moves_the_formula_of_a_data_validation([Values] bool clearCell)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:A10").CreateDataValidation().WholeNumber.Between("B1", "$C$1+C1");

            if (clearCell)
                ws.Cell("A1").Clear();
            else
                ws.Range("A1:B1").Clear();

            var validation = ws.DataValidations.Single();
            Assert.AreEqual("A2:A10", validation.Ranges.ToSpaceList());
            Assert.AreEqual("B2", validation.MinValue);
            Assert.AreEqual("$C$1+C2", validation.MaxValue);
        }

        [Test]
        [Issue("184")]
        public void New_data_validation_of_the_first_cell_moves_the_formula_of_the_other_cells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:A10").CreateDataValidation().Custom("B1>5");

            ws.Cell("A1").CreateDataValidation().Custom("B1>9");

            Assert.AreEqual("B1>9", ws.Cell("A1").GetDataValidation().Value);
            Assert.AreEqual("B2>5", ws.Cell("A2").GetDataValidation().Value);
        }

        [Test]
        [Issue("184")]
        public void Remove_of_the_first_range_moves_the_formula_of_a_data_validation()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var validation = ws.Range("A1:A2").CreateDataValidation();
            validation.AddRange(ws.Range("C5:C6"));
            validation.Custom("B1>5");

            Assert.IsTrue(validation.RemoveRange(ws.Range("A1:A2")));

            Assert.AreEqual("D5>5", validation.Value);
        }

        [TestCase(true)]
        [TestCase(false)]
        [Issue("184")]
        public void Copy_and_save_keep_the_formula_of_ranges_in_a_different_order(bool consolidate)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var validation = ws.Cell("C5").CreateDataValidation();
            validation.AddRange(ws.Cell("A1").AsRange());
            validation.Custom("D5>5");

            var copy = ws.CopyTo("Copy");

            Assert.AreEqual("D5>5", copy.DataValidations.Single().Value);

            using var ms = new MemoryStream();
            wb.SaveAs(ms, new SaveOptions { ConsolidateDataValidationRanges = consolidate });
            using var archive = new ZipArchive(ms, ZipArchiveMode.Read);
            foreach (var sheet in new[] { "sheet1", "sheet2" })
            {
                using var reader = new StreamReader(archive.GetEntry($"xl/worksheets/{sheet}.xml")!.Open());
                StringAssert.Contains("sqref=\"C5:C5 A1:A1\"><x:formula1>D5&gt;5<", reader.ReadToEnd());
            }
        }

        [Test]
        [Issue("184")]
        public void Copy_to_a_cell_with_the_same_data_validation_does_not_split_it()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:A10").CreateDataValidation().Custom("B1>5");

            ws.Cell("A2").CopyTo("A5");

            var validation = ws.DataValidations.Single();
            Assert.AreEqual("A1:A10", validation.Ranges.Single().RangeAddress.ToString());
            Assert.AreEqual("B1>5", validation.Value);
        }

        [Test]
        [Issue("183")]
        [Issue("184")]
        public void Copy_moves_the_relative_references_of_a_data_validation()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var validation = ws.Range("A1:A3").CreateDataValidation();
            validation.WholeNumber.Between("=B1", "$C$1+B1");

            // The formula of the validation is relative to A1, not to the copied cell.
            ws.Cell("A2").CopyTo("D5");
            ws.Range("A2:A3").CopyTo(ws.Cell("D10"));

            var cellCopy = ws.Cell("D5").GetDataValidation();
            Assert.AreEqual("=E5", cellCopy.MinValue);
            Assert.AreEqual("$C$1+E5", cellCopy.MaxValue);
            var rangeCopy = ws.Cell("D11").GetDataValidation();
            Assert.AreEqual("D10:D11", rangeCopy.Ranges.Single().RangeAddress.ToString());
            Assert.AreEqual("=E10", rangeCopy.MinValue);
            Assert.AreEqual("$C$1+E10", rangeCopy.MaxValue);
        }

        [TestCase("Yes,No, 100 %")]
        [TestCase("\"Yes,No\"")]
        [Issue("184")]
        public void Copy_keeps_the_text_of_a_data_validation_list(string list)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").CreateDataValidation().List(list);

            ws.Range("A1:A1").CopyTo(ws.Cell("D5"));

            Assert.AreEqual(list, ws.Cell("D5").GetDataValidation().Value);
        }

        [TestCase(true)]
        [TestCase(false)]
        [Issue("188")]
        public void List_with_a_range_uses_the_in_cell_dropdown_parameter(bool inCellDropdown)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var dv = ws.Cell("A1").CreateDataValidation();

            dv.List(ws.Range("C1:C3"), inCellDropdown);

            Assert.AreEqual(inCellDropdown, dv.InCellDropdown);
        }
    }
}
