using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables
{
    [TestFixture]
    public class TableNameTests
    {
        [TestCase("My table")]
        [TestCase("My\ttable")]
        [Issue("ClosedXML/ClosedXML#1951")]
        public void Name_with_whitespace_is_rejected(string name)
        {
            // ECMA-376 Part 1, 18.5.1.2: the name of a table shall not have spaces.
            using var wb = new XLWorkbook();
            var table = CreateTable(wb.AddWorksheet());

            var ex = Assert.Throws<ArgumentException>(() => table.Name = name);
            StringAssert.Contains("whitespace", ex!.Message);
            Assert.AreEqual("Table1", table.Name);
        }

        [TestCase("Sales-2024")]
        [TestCase("Sales(1)")]
        [TestCase("A&B")]
        [TestCase(@"Sales\2024")]
        [TestCase("Sales\uD840")]
        [Issue("56")]
        public void Name_with_character_that_Excel_rejects_is_rejected(string name)
        {
            // Excel accepts only letters, digits, periods and underscores after the first character.
            using var wb = new XLWorkbook();
            var table = CreateTable(wb.AddWorksheet());

            var ex = Assert.Throws<ArgumentException>(() => table.Name = name);
            StringAssert.Contains("not a letter, a digit, a period or an underscore", ex!.Message);
            Assert.AreEqual("Table1", table.Name);
        }

        [TestCase(@"\Sales")]
        [TestCase("_Sales.2024")]
        [TestCase("Ventes_Été")]
        [TestCase("Ventes_E\u0301te\u0301")]
        [TestCase("Name\uD840\uDC0B")]
        [Issue("56")]
        public void Save_keeps_valid_table_name(string name)
        {
            // The first character can be a backslash. Letters of all languages are valid. This includes
            // a letter with a combining mark and a letter that is a surrogate pair.
            using var wb = new XLWorkbook();
            CreateTable(wb.AddWorksheet()).Name = name;
            using var ms = new MemoryStream();
            wb.SaveAs(ms);

            AssertSavedTableName(ms, name);
        }

        [Test]
        [Issue("56")]
        public void Save_keeps_loaded_table_name_with_a_space()
        {
            // The formulas and the pivot sources of the file use the name from the file.
            using var ms = CreateFileWithTableName("My sales");
            using var savedMs = new MemoryStream();
            using (var wb = new XLWorkbook(ms))
            {
                wb.SaveAs(savedMs);
            }

            AssertSavedTableName(savedMs, "My sales");
        }

        [TestCase("A1")]
        [TestCase("xfd1048576")]
        [TestCase("May2019")]
        [TestCase("R1C2")]
        [TestCase("r3c2")]
        [TestCase("RC")]
        [Issue("ClosedXML/ClosedXML#1951")]
        public void Name_that_is_a_cell_reference_is_rejected(string name)
        {
            // A formula could not tell a structured reference from a cell reference.
            using var wb = new XLWorkbook();
            var table = CreateTable(wb.AddWorksheet());

            var ex = Assert.Throws<ArgumentException>(() => table.Name = name);
            StringAssert.Contains("cell reference", ex!.Message);
        }

        [Test]
        [Issue("ClosedXML/ClosedXML#1951")]
        public void Name_of_workbook_defined_name_is_rejected()
        {
            // The name of a table is unique among the defined names of the workbook.
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            wb.DefinedNames.Add("Sales", "Sheet1!$A$1:$A$5");
            var table = CreateTable(ws);

            var ex = Assert.Throws<ArgumentException>(() => table.Name = "sales");
            Assert.AreEqual("value", ex.ParamName);
            StringAssert.Contains("defined name", ex!.Message);
        }

        [Test]
        [Issue("ClosedXML/ClosedXML#1951")]
        public void Name_of_worksheet_defined_name_is_rejected()
        {
            using var wb = new XLWorkbook();
            var ws1 = wb.AddWorksheet();
            var ws2 = wb.AddWorksheet();
            ws2.DefinedNames.Add("Sales", "Sheet2!$A$1:$A$5");
            var table = CreateTable(ws1);

            Assert.Throws<ArgumentException>(() => table.Name = "Sales");
        }

        [Test]
        [Issue("ClosedXML/ClosedXML#1951")]
        public void Rename_that_changes_only_the_case_is_allowed()
        {
            using var wb = new XLWorkbook();
            var table = CreateTable(wb.AddWorksheet());
            table.Name = "Sales";

            table.Name = "SALES";

            Assert.AreEqual("SALES", table.Name);
        }

        [Test]
        [Issue("ClosedXML/ClosedXML#1951")]
        public void Valid_name_is_accepted()
        {
            using var wb = new XLWorkbook();
            var table = CreateTable(wb.AddWorksheet());

            table.Name = "Sales_2019.Q1";

            Assert.AreEqual("Sales_2019.Q1", table.Name);
        }

        [Test]
        [Issue("ClosedXML/ClosedXML#1951")]
        public void Generated_name_skips_defined_names()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            wb.DefinedNames.Add("Table1", "Sheet1!$A$1");

            var table = CreateTable(ws);

            Assert.AreEqual("Table2", table.Name);
        }

        [Test]
        [Issue("ClosedXML/ClosedXML#1951")]
        public void Load_keeps_table_name_with_a_space()
        {
            // Excel does not write such a name, but other producers can. The load must not fail.
            using var ms = CreateFileWithTableName("My sales");
            using var loaded = new XLWorkbook(ms);
            Assert.AreEqual("My sales", loaded.Worksheets.Single().Tables.Single().Name);
        }

        [Test]
        [Issue("ClosedXML/ClosedXML#1951")]
        public void Copy_keeps_table_name_from_file()
        {
            // The copy takes the name of an existing table. The name rules apply only to a new name. A copy in the same
            // workbook adds a number, because the name of a table is unique in a workbook.
            using var ms = CreateFileWithTableName("My sales");
            using var wb = new XLWorkbook(ms);
            var source = wb.Worksheets.Single();
            var table = source.Tables.Single();

            var tableCopy = table.CopyTo(wb.AddWorksheet("Table copy"));
            var sheetCopy = source.CopyTo("Sheet copy");
            using var otherWorkbook = new XLWorkbook();
            var otherSheet = source.CopyTo(otherWorkbook);
            using var addWorkbook = new XLWorkbook();
            addWorkbook.AddWorksheet(source);

            Assert.AreEqual("My sales1", tableCopy.Name);
            Assert.AreEqual("My sales2", sheetCopy.Tables.Single().Name);
            Assert.AreEqual("My sales", otherSheet.Tables.Single().Name);
            Assert.AreEqual("My sales", addWorkbook.Worksheets.Single().Tables.Single().Name);
        }

        [TestCase("Sales", "SALES", "SALES1")]
        [TestCase("AB", "ab", "ab_1")]
        [TestCase("Sales", "Sales1", "Sales1")]
        [Issue("67")]
        public void Save_compares_table_names_without_case(string firstName, string secondName, string expectedSecondName)
        {
            using var file = CreateFileWithTableNames(firstName, secondName);
            using var wb = new XLWorkbook(file);
            using var ms = new MemoryStream();

            wb.SaveAs(ms);

            using var package = SpreadsheetDocument.Open(ms, false);
            var savedNames = package.WorkbookPart!.WorksheetParts
                .Select(part => part.TableDefinitionParts.Single().Table!.Name!.Value)
                .ToList();
            CollectionAssert.AreEquivalent(new[] { firstName, expectedSecondName }, savedNames);
        }

        [Test]
        [Issue("67")]
        public void Save_gives_a_unique_name_that_is_not_a_cell_reference()
        {
            using var file = CreateFileWithTableNames("AB", "AB", "ab");
            using var wb = new XLWorkbook(file);
            using var ms = new MemoryStream();

            wb.SaveAs(ms);

            using var package = SpreadsheetDocument.Open(ms, false);
            var savedNames = package.WorkbookPart!.WorksheetParts
                .Select(part => part.TableDefinitionParts.Single().Table!.Name!.Value)
                .ToList();
            CollectionAssert.AreEquivalent(new[] { "AB", "AB_1", "ab_2" }, savedNames);
        }

        [Test]
        [Issue("67")]
        public void Save_does_not_give_a_table_the_name_of_a_table_that_it_saves_later()
        {
            using var file = CreateFileWithTableNames("Sales", "SALES", "SALES1");
            using var wb = new XLWorkbook(file);
            using var ms = new MemoryStream();

            wb.SaveAs(ms);

            using var package = SpreadsheetDocument.Open(ms, false);
            var savedNames = package.WorkbookPart!.WorksheetParts
                .Select(part => part.TableDefinitionParts.Single().Table!.Name!.Value)
                .ToList();
            CollectionAssert.AreEquivalent(new[] { "Sales", "SALES2", "SALES1" }, savedNames);
        }

        [Test]
        [Issue("67")]
        public void Save_does_not_give_a_table_the_name_of_a_defined_name()
        {
            using var file = CreateFileWithTableNames("Sales", "SALES");
            using var wb = new XLWorkbook(file);
            wb.DefinedNames.Add("Sales1", "Sheet1!$A$1");
            using var ms = new MemoryStream();

            wb.SaveAs(ms);

            using var package = SpreadsheetDocument.Open(ms, false);
            var savedNames = package.WorkbookPart!.WorksheetParts
                .Select(part => part.TableDefinitionParts.Single().Table!.Name!.Value)
                .ToList();
            CollectionAssert.AreEquivalent(new[] { "Sales", "SALES2" }, savedNames);
        }

        private static readonly (string Name, Action<IXLWorksheet, string> Create)[] TableCreations =
        [
            ("CreateTable", static (ws, name) => ws.Range("A1:A3").CreateTable(name)),
            ("CreateTable of a column", static (ws, name) => ws.Range("A1:A3").FirstColumn().CreateTable(name)),
            ("CreateTable that inserts a data row", static (ws, name) => ws.Range("A1:A1").CreateTable(name)),
            ("InsertTable of records", static (ws, name) => ws.Cell("A1").InsertTable(new[] { new { A = 7 } }, name)),
            ("InsertTable of a DataTable", static (ws, name) => ws.Cell("A1").InsertTable(CreateData(), name)),
            ("Add of a worksheet", static (ws, name) => ws.Workbook.AddWorksheet(CreateData(), "New", name)),
            ("Add of a table that is not in the sheet", static (ws, name) => ws.Tables.Add(ws.Range("A1:A3").AsTable(name))),
        ];

        private static IEnumerable<TestCaseData> UsedNames()
        {
            foreach (var (creation, create) in TableCreations)
            {
                yield return new TestCaseData(create, "First").SetArgDisplayNames(creation, "table on an earlier sheet");
                yield return new TestCaseData(create, "LAST").SetArgDisplayNames(creation, "table on a later sheet, different case");
                yield return new TestCaseData(create, "Same").SetArgDisplayNames(creation, "table on the same sheet");
            }
        }

        [TestCaseSource(nameof(UsedNames))]
        [Issue("324")]
        public void New_table_with_the_name_of_a_table_of_the_workbook_throws_before_a_change(Action<IXLWorksheet, string> create, string name)
        {
            using var wb = new XLWorkbook();
            CreateTable(wb.AddWorksheet("S1")).Name = "First";
            var ws = wb.AddWorksheet("S2");
            ws.Cell("A1").Value = "Header";
            ws.Cell("A2").Value = 1;
            ws.Cell("A3").Value = 2;
            ws.Range("E1:E2").CreateTable("Same");
            CreateTable(wb.AddWorksheet("S3")).Name = "Last";

            var ex = Assert.Throws<ArgumentException>(() => create(ws, name));

            Assert.That(ex!.Message, Does.StartWith($"There is already a table named '{name}' in the workbook."));
            Assert.AreEqual(3, wb.Worksheets.Count);
            CollectionAssert.AreEqual(new[] { "Same" }, ws.Tables.Select(static table => table.Name));
            CollectionAssert.AreEqual(new XLCellValue[] { "Header", 1, 2, Blank.Value }, ws.Cells("A1:A4").Select(static cell => cell.Value));
        }

        [Test]
        [Issue("324")]
        public void Formula_keeps_its_table_if_a_new_table_cannot_get_the_name()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("S1");
            var tableSheet = wb.AddWorksheet("S2");
            tableSheet.Cell("A1").InsertTable(new[] { new { A = 1 }, new { A = 2 } }, "T");
            var cell = wb.AddWorksheet("Other").Cell("A1");
            cell.FormulaA1 = "SUM(T[A])";

            Assert.Throws<ArgumentException>(() => ws.Cell("A1").InsertTable(new[] { new { A = 100 } }, "T"));

            Assert.AreEqual(3, cell.Value);
        }

        [Test]
        [Issue("324")]
        public void Removed_table_cannot_come_back_if_a_newer_table_has_its_name()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var table = CreateTable(ws);
            table.Name = "Sales";
            ws.Tables.Remove("Sales");
            var newTable = CreateTable(wb.AddWorksheet());
            newTable.Name = "sales";

            var ex = Assert.Throws<ArgumentException>(() => ws.Tables.Add(table));
            Assert.AreEqual("table", ex.ParamName);
            newTable.Name = "Other";
            ws.Tables.Add(table);

            Assert.AreSame(table, ws.Tables.Single());
        }

        [Test]
        [Issue("324")]
        public void Second_add_of_a_table_throws()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var table = CreateTable(ws);

            Assert.Throws<ArgumentException>(() => ws.Tables.Add(table));
            Assert.AreSame(table, ws.Tables.Single());
        }

        [Test]
        [Issue("324")]
        public void Table_that_is_not_in_the_sheet_can_have_the_name_of_a_table()
        {
            using var wb = new XLWorkbook();
            CreateTable(wb.AddWorksheet()).Name = "Sales";
            var ws = wb.AddWorksheet();

            var inserted = ws.Cell("A1").InsertTable(new[] { new { A = 1 } }, "Sales", createTable: false);
            var table = ws.Range("A1:A2").AsTable("Sales");

            Assert.AreEqual("Sales", inserted.Name);
            Assert.AreEqual("Sales", table.Name);
            Assert.IsEmpty(ws.Tables);
        }

        [Test]
        [Issue("324")]
        public void Worksheet_of_data_without_columns_accepts_the_name_of_a_table()
        {
            using var wb = new XLWorkbook();
            CreateTable(wb.AddWorksheet()).Name = "Sales";

            var ws = wb.AddWorksheet(new DataTable(), "New", "Sales");

            Assert.IsEmpty(ws.Tables);
        }

        [TestCase("My table", true)]
        [TestCase("My table", false)]
        [TestCase("Same", false)]
        [Issue("324")]
        public void Insert_of_a_table_with_an_invalid_name_writes_no_cell(string name, bool createTable)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Old";
            ws.Range("E1:E2").CreateTable("Same");

            Assert.Throws<ArgumentException>(() => ws.Cell("A1").InsertTable(new[] { new { A = 1 } }, name, createTable));

            Assert.AreEqual("Old", ws.Cell("A1").Value);
            Assert.IsTrue(ws.Cell("A2").IsEmpty());
        }

        [TestCase("My table")]
        [TestCase("A1")]
        [Issue("324")]
        public void Worksheet_with_an_invalid_name_of_its_table_is_not_added(string name)
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("S1");

            var ex = Assert.Throws<ArgumentException>(() => wb.AddWorksheet(CreateData(), "New", name));
            Assert.AreEqual("tableName", ex.ParamName);

            Assert.AreEqual("S1", wb.Worksheets.Single().Name);
        }

        [Test]
        [Issue("324")]
        public void Table_with_an_invalid_name_inserts_no_data_row()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Header";
            ws.Cell("A2").Value = "Below";

            Assert.Throws<ArgumentException>(() => ws.Range("A1:A1").CreateTable("My table"));

            Assert.AreEqual("Below", ws.Cell("A2").Value);
        }

        private static DataTable CreateData()
        {
            var data = new DataTable();
            data.Columns.Add("A", typeof(int));
            data.Rows.Add(7);
            return data;
        }

        /// <summary>
        /// Create a file with one table in each sheet. The tables have the <paramref name="tableNames"/>,
        /// without the name rules of Excel.
        /// </summary>
        private static MemoryStream CreateFileWithTableNames(params string[] tableNames)
        {
            var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                for (var i = 0; i < tableNames.Length; i++)
                    CreateTable(wb.AddWorksheet()).Name = "Table" + (i + 1);

                wb.SaveAs(ms);
            }

            using (var package = SpreadsheetDocument.Open(ms, true))
            {
                foreach (var part in package.WorkbookPart!.WorksheetParts)
                {
                    var table = part.TableDefinitionParts.Single().Table!;
                    var index = int.Parse(table.Name!.Value!["Table".Length..]) - 1;
                    table.Name = tableNames[index];
                    table.DisplayName = tableNames[index];
                    table.Save();
                }
            }

            ms.Position = 0;
            return ms;
        }

        /// <summary>
        /// Create a file with one table that has the name <paramref name="tableName"/>, without the name rules of Excel.
        /// </summary>
        private static MemoryStream CreateFileWithTableName(string tableName)
        {
            var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                CreateTable(wb.AddWorksheet()).Name = "Sales";
                wb.SaveAs(ms);
            }

            using (var package = SpreadsheetDocument.Open(ms, true))
            {
                var table = package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts.Single().Table;
                table.Name = tableName;
                table.DisplayName = tableName;
                table.Save();
            }

            ms.Position = 0;
            return ms;
        }

        private static void AssertSavedTableName(Stream stream, string expectedName)
        {
            using var package = SpreadsheetDocument.Open(stream, false);
            var table = package.WorkbookPart!.WorksheetParts.Single().TableDefinitionParts.Single().Table!;
            Assert.AreEqual(expectedName, table.Name!.Value);
            Assert.AreEqual(expectedName, table.DisplayName!.Value);
        }

        private static IXLTable CreateTable(IXLWorksheet ws)
        {
            ws.Cell("A1").Value = "Number";
            ws.Cell("A2").Value = 1;
            return ws.Range("A1:A2").CreateTable();
        }
    }
}
