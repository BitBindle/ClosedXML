using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine
{
    [TestFixture]
    internal class DependencyTreeTests
    {
        #region Add formula to dependency tree

        [Test]
        public void Renamed_sheet_keeps_spill_areas()
        {
            using var wb = new XLWorkbook();
            var ws = (XLWorksheet)wb.AddWorksheet("Old");
            ws.Cell("A1").SetDynamicFormulaA1("{1;2}");
            var formula = ws.Cell("A1").Formula!;
            var tree = DependencyTree.CreateFrom(wb);
            tree.SetSpillArea(new SheetPoint("Old", new Point(1, 1)), formula, new SheetArea("Old", Area.Parse("A1:A2")).Area);

            tree.RenameSheet("Old", "New");
            formula.IsDirty = false;
            tree.MarkSpillsDirty(new SheetArea("New", Area.Parse("A2")));
            Assert.True(formula.IsDirty);

            tree.SetSpillArea(new SheetPoint("New", new Point(1, 1)), formula, Area.Parse("A1"));
            formula.IsDirty = false;
            tree.MarkSpillsDirty(new SheetArea("New", Area.Parse("A2")));
            Assert.False(formula.IsDirty);
        }

        [Test]
        public void Renamed_sheet_keeps_spill_areas_of_data_table()
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("Old");
            wb.AddWorksheet("Other");
            var table = XLCellFormula.DataTable1D(Area.Parse("D3:D4"), Point.Parse("A1"), false, false);
            var tree = DependencyTree.CreateFrom(wb);
            tree.SetSpillAreas(new SheetArea("Old", table.Range), table, [new SheetArea("Old", Area.Parse("F1:H1")), new SheetArea("Other", Area.Parse("B1:C1"))]);

            tree.RenameSheet("Old", "New");
            Assert.True(IsMarked("New", "H1"));
            Assert.True(IsMarked("Other", "C1"));
            Assert.False(IsMarked("Other", "H1"));

            tree.SetSpillAreas(new SheetArea("New", table.Range), table, []);
            Assert.False(IsMarked("New", "H1"));
            Assert.False(IsMarked("Other", "C1"));

            bool IsMarked(string sheetName, string cell)
            {
                table.IsDirty = false;
                tree.MarkSpillsDirty(new SheetArea(sheetName, Area.Parse(cell)));
                return table.IsDirty;
            }
        }

        // LOOKUP reads a result range that is shorter than the searched range further in its direction.
        [TestCase("LOOKUP(3,A1:A5,B1:B2)", "A1:A5", "B1:B5")]
        [TestCase("LOOKUP(3,A1:A5,B1:B9)", "A1:A5", "B1:B9")]
        [TestCase("LOOKUP(H1,A1:A5,B1)", "H1", "A1:A5", "B1:F1")]
        [TestCase("LOOKUP(3,A1:E2,B4:C4)", "A1:E2", "B4:F4")]
        [TestCase("LOOKUP(3,A1:A5,B1:C2)", "A1:A5", "B1:C2")]
        [TestCase("LOOKUP(3,{1,2,3},B1:B2)", "B1:B3")]
        [TestCase("LOOKUP(3,3,B1)", "B1")]
        [TestCase("LOOKUP(2,1/(A1:A5<>\"\"),B1:B2)", "A1:A5", "B1:B5")]
        [TestCase("LOOKUP(2,-LEN(A1:A5),B1:B2)", "A1:A5", "B1:B5")]
        [TestCase("LOOKUP(2,-Searched,B1:B2)", "A1:A5", "B1:B5")]
        [TestCase("LOOKUP(2,PI(),B1:B2)", "B1:B2")]
        // Only the calculation knows the size of the searched array.
        [TestCase("LOOKUP(2,SEQUENCE(A1),B1:B2)", "A1", "B1:B1048576")]
        [TestCase("LOOKUP(2,-Calculated,B1:B2)", "A1:A5", "B1:B1048576")]
        [TestCase("LOOKUP(2,LET(x,A1:A5,-x),B1:B2)", "A1:A5", "B1:B1048576")]
        [TestCase("LOOKUP(2,A1#,B1:B2)", "A1", "B1:B1048576")]
        // A function that returns a reference can also return an array that is longer than each of its ranges.
        [TestCase("LOOKUP(3,CHOOSE({1,2,3},A1,A2,A3),B1:B2)", "A1", "A2", "A3", "B1:B1048576")]
        [TestCase("LOOKUP(3,IF(H1,A1:A2,{1,2,3}),B1:B2)", "H1", "A1:A2", "B1:B3")]
        [TestCase("LOOKUP(3,A1:A2:A5,B1:B2)", "A1:A5", "B1:B5")]
        // A function can return a part of its area.
        [TestCase("LOOKUP(3,A1:A5,INDEX(B1:C9,1,0))", "A1:A5", "B1:G13")]
        [TestCase("LOOKUP(3,A1:A5,Part)", "A1:A5", "B1:G13")]
        [TestCase("LET(x,INDEX(B1:C9,1,0),LOOKUP(3,A1:A5,x))", "B1:C9", "A1:A5", "B1:G13")]
        [TestCase("LOOKUP(3,Data[Id],B1:B2)", "J2:J6", "B1:B5")]
        [TestCase("LOOKUP(3,A1:A9,Data[Id])", "A1:A9", "J2:J10")]
        // Only the calculation knows the name of a column with a formula in its header.
        [TestCase("LOOKUP(3,A1:A9,Changing[Value])", "A1:A9", "L1:U9", "L2:U14")]
        [TestCase("LOOKUP(3,A1:A5,Searched)", "A1:A5")]
        [TestCase("LOOKUP(3,A1:A5)", "A1:A5")]
        [Issue("403")]
        public void Lookup_depends_on_cells_after_result_range(string formula, params string[] expectedAreas)
        {
            var dependencies = GetDependencies(formula, init: wb =>
            {
                wb.DefinedNames.Add("Searched", "Sheet!$A$1:$A$5");
                wb.DefinedNames.Add("Calculated", "SQRT(Sheet!$A$1:$A$5)");
                wb.DefinedNames.Add("Part", "INDEX(Sheet!$B$1:$C$9,1,0)");
                var ws = wb.Worksheet("Sheet");
                ws.Cell("J1").Value = "Id";
                ws.Range("J1:J6").CreateTable("Data");
                ws.Cell("L1").Value = "Id";
                ws.Cell("M1").Value = "Value";
                ws.Range("L1:M6").CreateTable("Changing");
                ws.Cell("M1").FormulaA1 = "\"Value\"";
            });
            CollectionAssert.AreEquivalent(expectedAreas, dependencies.Areas.Select(x => x.Area.ToString()));
        }

        // The spill range can have any size, so the range can go to the end of the sheet.
        [TestCase("F2#:A7", "A2:XFD1048576")]
        [TestCase("SUM(F2#)", "F2")]
        [TestCase("SUM(F2# F3:G4)", "F2", "F3:G4")]
        [TestCase("SUMIF(F2#,1,G3)", "F2", "G3:XFD1048576")]
        public void Spill_range_operator_depends_on_formula_cell(string formula, params string[] expectedAreas)
        {
            var dependencies = GetDependencies(formula);
            CollectionAssert.AreEquivalent(expectedAreas, dependencies.Areas.Select(x => x.Area.ToString()));
        }

        [Test]
        [Issue("197")]
        public void Spill_range_of_another_sheet_gives_its_sheet_to_the_range()
        {
            var dependencies = GetDependencies("Other!F2#:Other!A7", init: wb => wb.AddWorksheet("Other"));
            CollectionAssert.AreEquivalent(new SheetArea[] { new("Other", Area.Parse("A2:XFD1048576")) }, dependencies.Areas);
        }

        [Test]
        [TestCaseSource(nameof(AreaDependenciesTestCases))]
        public void Area_dependencies_are_extracted_from_formula(string formula, IReadOnlyList<SheetArea> expectedAreas)
        {
            var dependencies = GetDependencies(formula);
            CollectionAssert.AreEquivalent(expectedAreas, dependencies.Areas);
        }

        [Test]
        [TestCaseSource(nameof(NameDependenciesTestCases))]
        public void Name_dependencies_are_kept_for_dependencies_update(string formula, IReadOnlyList<XLName> expectedNames)
        {
            var dependencies = GetDependencies(formula);
            CollectionAssert.AreEquivalent(expectedNames, dependencies.Names);
        }

        [Test]
        public void Name_range_is_added_to_dependencies_of_formula()
        {
            var dependencies = GetDependencies("name + D2", init: wb =>
            {
                wb.DefinedNames.Add("name", "Sheet!$B$4+Sheet!$C$6");
            });
            CollectionAssert.AreEquivalent(new SheetArea[]
            {
                new("Sheet", Area.Parse("D2")),
                new("Sheet", Area.Parse("B4")),
                new("Sheet", Area.Parse("C6"))
            }, dependencies.Areas);
            CollectionAssert.AreEquivalent(new[] { new XLName("name") }, dependencies.Names);
        }

        [Test]
        public void ThreeD_reference_depends_on_area_in_each_sheet()
        {
            var dependencies = GetDependencies("SUM(Sheet1:Sheet3!A1:B2)", init: wb =>
            {
                wb.AddWorksheet("Sheet1");
                wb.AddWorksheet("Sheet2");
                wb.AddWorksheet("Sheet3");
            });
            CollectionAssert.AreEquivalent(new SheetArea[]
            {
                new("Sheet1", Area.Parse("A1:B2")),
                new("Sheet2", Area.Parse("A1:B2")),
                new("Sheet3", Area.Parse("A1:B2")),
            }, dependencies.Areas);
        }

        [Test]
        public void Name_range_that_is_reference_is_propagated_to_formula()
        {
            var dependencies = GetDependencies("B3:name", init: wb =>
            {
                wb.DefinedNames.Add("name", "Sheet!$D$7");
            });
            CollectionAssert.AreEquivalent(new SheetArea[]
            {
                new("Sheet", Area.Parse("B3:D7")),
            }, dependencies.Areas);
            CollectionAssert.AreEquivalent(new[] { new XLName("name") }, dependencies.Names);
        }

        [Test]
        public void Name_range_can_used_another_name_range()
        {
            var dependencies = GetDependencies("outer", init: wb =>
            {
                wb.DefinedNames.Add("outer", "Sheet!$D$7 + inner");
                wb.DefinedNames.Add("inner", "Sheet!$B$1");
            });
            CollectionAssert.AreEquivalent(new SheetArea[]
            {
                new("Sheet", Area.Parse("D7")),
                new("Sheet", Area.Parse("B1")),
            }, dependencies.Areas);
            CollectionAssert.AreEquivalent(new[] { new XLName("outer"), new XLName("inner") }, dependencies.Names);
        }

        [Test]
        public void Name_range_that_is_not_a_reference_can_be_added_to_dependency_tree_without_exception()
        {
            var dependencies = GetDependencies("name", init: wb =>
            {
                wb.DefinedNames.Add("name", "1+3");
            });
            CollectionAssert.IsEmpty(dependencies.Areas);
            CollectionAssert.AreEquivalent(new[] { new XLName("name") }, dependencies.Names);
        }

        [Test]
        public void Name_range_can_be_sheet_scoped_even_without_specified_sheet()
        {
            // Formula that references a name that is ambiguous between workbook and worksheet scoped one.
            const string formula = "name";
            var dependencies = GetDependencies(formula, init: wb =>
            {
                // Define two names, the local one should be selected
                wb.Worksheet("Sheet").DefinedNames.Add("name", "Sheet!$A$1");
                wb.DefinedNames.Add("name", "Sheet!$B$10");
            });
            CollectionAssert.AreEquivalent(new SheetArea[]
            {
                new("Sheet", Area.Parse("A1"))
            }, dependencies.Areas);
            CollectionAssert.AreEquivalent(new[] { new XLName("name") }, dependencies.Names);
        }

        [Test]
        public void Name_range_that_uses_relative_reference_determines_actual_precedent_areas_through_cell_location()
        {
            var dependencies = GetDependencies("name", "D8", init: wb =>
            {
                wb.DefinedNames.Add("name", "Sheet!B4"); // equivalent of R[3]C[1]
            });
            CollectionAssert.AreEquivalent(new SheetArea[]
            {
                new("Sheet", Area.Parse("E11")), // D8 (formula cell) + R[3]C[1] (name relative reference) = E11
            }, dependencies.Areas);
            CollectionAssert.AreEquivalent(new[] { new XLName("name") }, dependencies.Names);
        }

        #endregion

        #region Remove formula from dependency tree

        [Test]
        public void Remove_formula_from_dependency_tree()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var tree = new DependencyTree();
            tree.AddSheetTree(ws);
            var cellFormula = AddFormula(tree, ws, "B3", "=C4");
            Assert.False(tree.IsEmpty);

            // Remove inserted formula removes the dependent and also removes the precedent
            // area from the tree because there is no formula depending on it.
            tree.RemoveFormula(cellFormula);
            Assert.True(tree.IsEmpty);

            // Removing already removed formula doesn't throw.
            Assert.DoesNotThrow(() => tree.RemoveFormula(cellFormula));
            Assert.True(tree.IsEmpty);
        }

        [Test]
        public void Removing_formula_doesnt_remove_precedent_area_from_tree_when_another_formula_depends_on_the_area()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var tree = new DependencyTree();
            tree.AddSheetTree(ws);
            var cellFormulaA1 = AddFormula(tree, ws, "A1", "=C4 + B1");
            var cellFormulaA2 = AddFormula(tree, ws, "A2", "=B1 / C4");
            Assert.False(tree.IsEmpty);

            // Remove first formula, but the precedent area is still used
            // by second formula so it is not removed.
            tree.RemoveFormula(cellFormulaA1);
            Assert.False(tree.IsEmpty);

            // Remove second formula
            tree.RemoveFormula(cellFormulaA2);
            Assert.True(tree.IsEmpty);
        }

        #endregion

        #region Mark dirty

        [Test]
        public void Mark_dirty_single_chain_is_fully_marked()
        {
            using var wb = new XLWorkbook();
            var tree = new DependencyTree();
            var ws = wb.AddWorksheet();
            tree.AddSheetTree(ws);
            AddFormula(tree, ws, "A2", "=A1");
            AddFormula(tree, ws, "A3", "=A2");
            AddFormula(tree, ws, "A4", "=A3");

            MarkDirty(tree, ws, "A1");
            AssertDirty(ws, "A2", "A3", "A4");
        }

        [Test]
        public void Mark_dirty_split_and_join_is_fully_marked()
        {
            using var wb = new XLWorkbook();
            var tree = new DependencyTree();
            var ws = wb.AddWorksheet();
            tree.AddSheetTree(ws);
            AddFormula(tree, ws, "B2", "=B1");
            AddFormula(tree, ws, "C1", "=B2");
            AddFormula(tree, ws, "C3", "=B2");
            AddFormula(tree, ws, "D2", "=C1 + C3");

            MarkDirty(tree, ws, "B1");
            AssertDirty(ws, "B2", "C1", "C3", "D2");
        }

        [Test]
        public void Mark_dirty_uses_correct_sheet()
        {
            using var wb = new XLWorkbook();
            var tree = new DependencyTree();
            var ws1 = wb.AddWorksheet("Sheet1");
            tree.AddSheetTree(ws1);
            var ws2 = wb.AddWorksheet("Sheet2");
            tree.AddSheetTree(ws2);

            // Make a chain, where each cell is on an opposite sheet
            AddFormula(tree, ws1, "B1", "=Sheet2!A1");
            AddFormula(tree, ws2, "C1", "=Sheet1!B1");
            AddFormula(tree, ws1, "D1", "=Sheet2!C1");
            AddFormula(tree, ws2, "E1", "=Sheet1!D1");

            // Formulas on opposite sheet
            AddFormula(tree, ws2, "B1", "=Sheet1!A1");
            AddFormula(tree, ws1, "C1", "=Sheet2!B1");
            AddFormula(tree, ws2, "D1", "=Sheet1!C1");
            AddFormula(tree, ws1, "E1", "=Sheet2!D1");

            MarkDirty(tree, ws2, "A1");
            AssertDirty(ws1, "B1", "D1");
            AssertDirty(ws2, "C1", "E1");

            AssertNotDirty(ws1, "C1", "E1");
            AssertNotDirty(ws2, "B1", "D1");
        }

        [Test]
        public void Mark_dirty_stops_at_dirty_cell()
        {
            using var wb = new XLWorkbook();
            var tree = new DependencyTree();
            var ws = wb.AddWorksheet();
            tree.AddSheetTree(ws);
            AddFormula(tree, ws, "A2", "=A1");
            AddFormula(tree, ws, "A3", "=A2");
            AddFormula(tree, ws, "A4", "=A3");

            // Mark the middle one dirty, but A4 is still clear
            ((XLCell)ws.Cell("A3")).Formula.IsDirty = true;

            MarkDirty(tree, ws, "A1");
            AssertDirty(ws, "A2", "A3");
            AssertNotDirty(ws, "A4"); // Propagation stopped at the dirty cell A3.
        }

        [Test]
        public void Mark_dirty_wont_crash_on_cycle()
        {
            using var wb = new XLWorkbook();
            var tree = new DependencyTree();
            var ws = wb.AddWorksheet();
            tree.AddSheetTree(ws);
            AddFormula(tree, ws, "B1", "=D1 + A1");
            AddFormula(tree, ws, "C1", "=B1");
            AddFormula(tree, ws, "D1", "=C1");

            // Tail depending on the cycle
            AddFormula(tree, ws, "E1", "=D1");

            MarkDirty(tree, ws, "A1");
            AssertDirty(ws, "B1", "C1", "D1", "E1");
        }

        [Test]
        public void Mark_dirty_affects_precedents_with_partial_overlap()
        {
            using var wb = new XLWorkbook();
            var tree = new DependencyTree();
            var ws = wb.AddWorksheet();
            tree.AddSheetTree(ws);
            AddFormula(tree, ws, "D1", "=A1:B3");

            // B3:D4 overlaps with A1:B3 in B3
            MarkDirty(tree, ws, "B3:D4");
            AssertDirty(ws, "D1");
        }

        [Test]
        public void Mark_dirty_can_affect_multiple_chains_at_once()
        {
            using var wb = new XLWorkbook();
            var tree = new DependencyTree();
            var ws = wb.AddWorksheet();
            tree.AddSheetTree(ws);
            AddFormula(tree, ws, "B1", "=A1");
            AddFormula(tree, ws, "B2", "=A2");
            AddFormula(tree, ws, "B3", "=A3");

            MarkDirty(tree, ws, "A2:A3");
            AssertDirty(ws, "B2", "B3");
            AssertNotDirty(ws, "B1");
        }

        [Test]
        public void Mark_dirty_affects_sumif_with_implicit_sum_range()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { new[] { 1, 10 }, new[] { 2, 20 }, new[] { 3, 30 } });
            ws.Cell("D1").FormulaA1 = "SUMIF(A1:A3,\">0\",B1)";
            Assert.AreEqual(60, ws.Cell("D1").Value);

            // B2 is outside of the written sum range B1, but SUMIF reads B1:B3.
            ws.Cell("B2").Value = 100;
            Assert.AreEqual(140, ws.Cell("D1").Value);
        }

        [Test]
        public void Mark_dirty_affects_averageif_with_implicit_average_range()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { new[] { 1, 10 }, new[] { 2, 20 }, new[] { 3, 30 } });
            ws.Cell("D1").FormulaA1 = "AVERAGEIF(A1:A3,\">0\",B1)";
            Assert.AreEqual(20, ws.Cell("D1").Value);

            // B2 is outside of the written average range B1, but AVERAGEIF reads B1:B3.
            ws.Cell("B2").Value = 110;
            Assert.AreEqual(50, ws.Cell("D1").Value);
        }

        [TestCase("LOOKUP(3,A1:A3,B1:B2)")]
        [TestCase("LOOKUP(3,CHOOSE({1,2,3},A1,A2,A3),B1:B2)")]
        [TestCase("LOOKUP(3,IF(H1,A1:A2,{1,2,3}),B1:B2)")]
        [Issue("403")]
        public void Mark_dirty_affects_lookup_with_short_result_range(string formula)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { new[] { 1, 10 }, new[] { 2, 20 }, new[] { 3, 30 } });
            ws.Cell("D1").FormulaA1 = formula;
            Assert.AreEqual(30, ws.Cell("D1").Value);

            // B3 is outside of the written result range, but LOOKUP reads it.
            ws.Cell("B3").Value = 100;
            Assert.AreEqual(100, ws.Cell("D1").Value);
        }

        #endregion

        #region Rename sheet

        [Test]
        public void Sheet_rename_keeps_tree_same_only_with_changed_sheet_name()
        {
            using var wb = new XLWorkbook();
            var renamedSheet = wb.AddWorksheet("Original");
            var unchangedSheet = wb.AddWorksheet("Unchanged");

            renamedSheet.Cell("A1").Value = 1;
            renamedSheet.Cell("A2").Value = 2;
            renamedSheet.Cell("A3").Value = 3;
            renamedSheet.Cell("A4").FormulaA1 = "SUM(Original!A1:A2, A3, Unchanged!A1:A2)";
            unchangedSheet.Cell("A1").Value = 10;
            unchangedSheet.Cell("A2").Value = 20;
            unchangedSheet.Cell("A3").Value = 30;
            unchangedSheet.Cell("A4").FormulaA1 = "SUM(Unchanged!A1:A2, A3, Original!A1:A2)";
            Recalculate();

            renamedSheet.Name = "Renamed";

            Assert.AreEqual("SUM(Renamed!A1:A2, A3, Unchanged!A1:A2)", renamedSheet.Cell("A4").FormulaA1);
            Assert.AreEqual("SUM(Unchanged!A1:A2, A3, Renamed!A1:A2)", unchangedSheet.Cell("A4").FormulaA1);

            Recalculate();
            Assert.False(renamedSheet.Cell("A4").NeedsRecalculation);
            Assert.False(unchangedSheet.Cell("A4").NeedsRecalculation);

            // Both depend on Unchanged!A1
            unchangedSheet.Cell("A1").Value = 110;
            Assert.True(renamedSheet.Cell("A4").NeedsRecalculation);
            Assert.True(unchangedSheet.Cell("A4").NeedsRecalculation);
            Recalculate();
            Assert.AreEqual(136, renamedSheet.Cell("A4").CachedValue);
            Assert.AreEqual(163, unchangedSheet.Cell("A4").CachedValue);

            // Both depend on Renamed!A1
            renamedSheet.Cell("A1").Value = 201;
            Assert.True(renamedSheet.Cell("A4").NeedsRecalculation);
            Assert.True(unchangedSheet.Cell("A4").NeedsRecalculation);
            Recalculate();
            Assert.AreEqual(336, renamedSheet.Cell("A4").CachedValue);
            Assert.AreEqual(363, unchangedSheet.Cell("A4").CachedValue);

            // Only unchanged depends on Unchanged!A3. The renamed formula keeps value.
            unchangedSheet.Cell("A3").Value = 330;
            Assert.False(renamedSheet.Cell("A4").NeedsRecalculation);
            Assert.True(unchangedSheet.Cell("A4").NeedsRecalculation);
            Recalculate();
            Assert.AreEqual(336, renamedSheet.Cell("A4").CachedValue);
            Assert.AreEqual(663, unchangedSheet.Cell("A4").CachedValue);

            // Only renamed depends on Renamed!A3. The unchanged formula keeps value.
            renamedSheet.Cell("A3").Value = 403;
            Assert.True(renamedSheet.Cell("A4").NeedsRecalculation);
            Assert.False(unchangedSheet.Cell("A4").NeedsRecalculation);
            Recalculate();
            Assert.AreEqual(736, renamedSheet.Cell("A4").CachedValue);
            Assert.AreEqual(663, unchangedSheet.Cell("A4").CachedValue);

            void Recalculate()
            {
                // Force recalculation to clear dirty flag. Recalculation always happens for whole
                // calculation chain.
                wb.CalcEngine.Recalculate(wb, null);
            }
        }

        #endregion

        private static XLCellFormula AddFormula(DependencyTree tree, IXLWorksheet sheet, string address, string formula)
        {
            // Set directly, so the cell is not marked as a dirty.
            var cell = (XLCell)sheet.Cell(address);
            cell.Formula = XLCellFormula.NormalA1(formula);
            var cellArea = new SheetArea(sheet.Name, new Area(cell.Point, cell.Point));
            tree.AddFormula(cellArea, cell.Formula, sheet.Workbook);
            return cell.Formula;
        }

        private static void MarkDirty(DependencyTree tree, IXLWorksheet sheet, string range)
        {
            var area = new SheetArea(sheet.Name, Area.Parse(range));
            tree.MarkDirty(area);
        }

        private static void AssertDirty(IXLWorksheet sheet, params string[] dirtyRanges)
        {
            AssertDirtyFlag(true, sheet, dirtyRanges);
        }
        private static void AssertNotDirty(IXLWorksheet sheet, params string[] dirtyRanges)
        {
            AssertDirtyFlag(false, sheet, dirtyRanges);
        }

        private static void AssertDirtyFlag(bool expectedDirtyFlag, IXLWorksheet sheet, params string[] dirtyRanges)
        {
            var ws = (XLWorksheet)sheet;
            foreach (var dirtyRange in dirtyRanges)
            {
                foreach (var dirtyCell in ws.Cells(dirtyRange))
                {
                    Assert.AreEqual(expectedDirtyFlag, dirtyCell.Formula?.IsDirty);
                }
            }
        }

        private static FormulaDependencies GetDependencies(string formula, string formulaAddress = "A1", Action<XLWorkbook> init = null)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet");
            init?.Invoke(wb);
            var tree = new DependencyTree();
            var cell = ws.Cell(formulaAddress);
            cell.SetFormulaA1(formula);

            var cellFormula = ((XLCell)cell).Formula;
            var dependencies = tree.AddFormula(new SheetArea(ws.Name, Area.Parse(formulaAddress)), cellFormula, wb);
            return dependencies;
        }

        public static IEnumerable<object[]> AreaDependenciesTestCases
        {
            get
            {
                // When a visitor visits a node, there are two choices for found references:
                // * propagate the reference to parent node (in most cases checked by range operator)
                // * add the reference directly to the dependencies

                // A formula that is a simple reference is propagated to the root
                yield return new object[]
                {
                    "A1",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1"))
                    }
                };

                // References are in a multiple levels of an expression without ref expression or
                // a function are added
                yield return new object[]
                {
                    "7+A1/(B1+C1)",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Sheet", Area.Parse("B1")),
                        new SheetArea("Sheet", Area.Parse("C1"))
                    }
                };

                // Unary implicit intersection is propagated
                yield return new object[]
                {
                    // Due to issue ClosedParser#1, implicit intersection is not a part
                    // of ref_expression and I can't use `D3:@A1:C2` as a test case
                    "@A1:A4",
                    new[]
                    {
                        // Implicit intersection 
                        new SheetArea("Sheet", Area.Parse("A1:A4")),
                    }
                };

                // Unary value operators (in this case percent) applied on reference adds it
                yield return new object[]
                {
                    "4+A4%",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A4")),
                    }
                };

                // Union operation propagates references
                yield return new object[]
                {
                    "(A1:B2,C1:D2):E3",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1:E3"))
                    }
                };

                // Range operation propagates
                yield return new object[]
                {
                    // Due to greedy nature, the A1:C4 is the first reference and D2 is the second
                    "A1:C4:D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1:D4")),
                    }
                };

                // Range operation with multiple operands
                yield return new object[]
                {
                    "A1:C4:IF(E10, D2, A10)",
                    new[]
                    {
                        // E10 is a value argument, thus isn't propagated, only added
                        new SheetArea("Sheet", Area.Parse("E10")),
                        // Areas from same sheet are unified into a single larger area
                        new SheetArea("Sheet", Area.Parse("A1:D10"))
                    }
                };

                // Range operator with multiple combinations
                yield return new object[]
                {
                    "IF(G4,Sheet!A1,Other!A2):IF(H3,Other!C4,C5)",
                    new[]
                    {
                        // G4 and H3 are not propagated to range operation, only added
                        new SheetArea("Sheet", Area.Parse("G4")),
                        new SheetArea("Sheet", Area.Parse("H3")),

                        // Largest possible area in each sheet, based on references in the sheet. The
                        // reference C5 has no sheet, so it is on the sheet of the formula
                        new SheetArea("Sheet", Area.Parse("A1:C5")),
                        new SheetArea("Other", Area.Parse("A2:C4"))
                    }
                };

                // A right operand without a sheet does not use the sheet of the left operand
                yield return new object[]
                {
                    "INDEX(Other!B1:B3,2):D5",
                    System.Array.Empty<SheetArea>()
                };

                yield return new object[]
                {
                    "INDEX(Other!B1:B3,2):Other!D5",
                    new[]
                    {
                        new SheetArea("Other", Area.Parse("B1:D5"))
                    }
                };

                yield return new object[]
                {
                    "(Other!B1:B3,Other!C4):Other!A7:IF(A1,Other!B9,Other!E2)",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Other", Area.Parse("A1:E9"))
                    }
                };

                // A left operand without a sheet does not use the sheet of the right operand
                yield return new object[]
                {
                    "INDEX(B1:B3,2):Other!D5",
                    System.Array.Empty<SheetArea>()
                };

                // Range operation when an argument isn't a reference doesn't
                // create a range from both, adds
                yield return new object[]
                {
                    "INDEX({1},1,1):D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("D2")),
                    }
                };

                // Intersection - special case of one area against another area
                yield return new object[]
                {
                    "A1:C3 B2:D2",
                    new[]
                    {
                        // In this special case, intersection is evaluated
                        new SheetArea("Sheet", Area.Parse("B2:C2")),
                    }
                };

                // Intersection - multi area operands. Due to complexity, keep
                // original ranges as dependencies.
                yield return new object[]
                {
                    "A1:E10 IF(TRUE,A1:C3,B2:D2)",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1:C3")),
                        new SheetArea("Sheet", Area.Parse("B2:D2")),
                        new SheetArea("Sheet", Area.Parse("A1:E10")),
                    }
                };

                // Value binary operation on references adds the references
                yield return new object[]
                {
                    "A1:B2 + A1:C4",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1:B2")),
                        new SheetArea("Sheet", Area.Parse("A1:C4")),
                    }
                };

                // IF function - value is added and true/false values are propagated
                yield return new object[]
                {
                    "IF(A1,B1,C1):D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Sheet", Area.Parse("B1:D2")),
                    }
                };

                // IF function, but only false argument is reference
                yield return new object[]
                {
                    "IF(A1,5,B1):D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Sheet", Area.Parse("B1:D2")),
                    }
                };

                // IF function, but only true argument is reference and is propagated
                yield return new object[]
                {
                    "IF(A1,B1):D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Sheet", Area.Parse("B1:D2")),
                    }
                };

                // INDEX function propagates whole range of first argument
                yield return new object[]
                {
                    "INDEX(A1:C4,2,5):D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1:D4")),
                    }
                };

                // CHOOSE function adds first argument and propagates remaining arguments
                yield return new object[]
                {
                    "CHOOSE(A1,B1,5,C1):D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Sheet", Area.Parse("B1:D2")),
                    }
                };

                // XLOOKUP depends on each argument
                yield return new object[]
                {
                    "XLOOKUP(A1,B1:B3,C1:D3,E1,F1,G1)",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Sheet", Area.Parse("B1:B3")),
                        new SheetArea("Sheet", Area.Parse("F1")),
                        new SheetArea("Sheet", Area.Parse("G1")),
                        new SheetArea("Sheet", Area.Parse("C1:D3")),
                        new SheetArea("Sheet", Area.Parse("E1")),
                    }
                };

                yield return new object[]
                {
                    "XLOOKUP(1,{1,2},{3,4},E1)",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("E1")),
                    }
                };

                // IFS adds the conditions and propagates the values
                yield return new object[]
                {
                    "IFS(A1,B1,A2,C1):D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Sheet", Area.Parse("A2")),
                        new SheetArea("Sheet", Area.Parse("B1:D2")),
                    }
                };

                // SWITCH adds the expression and the values and propagates the results
                yield return new object[]
                {
                    "SWITCH(A1,A2,B1,A3,C1):D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Sheet", Area.Parse("A2")),
                        new SheetArea("Sheet", Area.Parse("A3")),
                        new SheetArea("Sheet", Area.Parse("B1:D2")),
                    }
                };

                // The last argument of SWITCH is the default result
                yield return new object[]
                {
                    "SWITCH(A1,A2,B1,C1):D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Sheet", Area.Parse("A2")),
                        new SheetArea("Sheet", Area.Parse("B1:D2")),
                    }
                };

                // TAKE and DROP propagate the array
                yield return new object[]
                {
                    "TAKE(B1:C9,A1,A2):D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Sheet", Area.Parse("A2")),
                        new SheetArea("Sheet", Area.Parse("B1:D9")),
                    }
                };

                // The result of DROP is a part of the array
                yield return new object[]
                {
                    "DROP(B1:C9,A1):D2",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1")),
                        new SheetArea("Sheet", Area.Parse("B1:D9")),
                    }
                };

                // SUMIF adds the sum range resized to the size of the range
                yield return new object[]
                {
                    "SUMIF(A1:B3,\">0\",Other!D5)",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1:B3")),
                        new SheetArea("Other", Area.Parse("D5:E7")),
                    }
                };

                // A function can give each cell of its area as the first cell of the sum range
                yield return new object[]
                {
                    "SUMIF(A1:B3,1,INDEX(D1:D3,3))",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1:B3")),
                        new SheetArea("Sheet", Area.Parse("D1:E5")),
                    }
                };

                yield return new object[]
                {
                    "SUMIF(A1:A3,1,XLOOKUP(1,E1:E3,F1:F3))",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("E1:E3")),
                        new SheetArea("Sheet", Area.Parse("A1:A3")),
                        new SheetArea("Sheet", Area.Parse("F1:F5")),
                    }
                };

                // SUMIF never makes the sum range smaller
                yield return new object[]
                {
                    "SUMIF(A1:A2,C1,D1:E5)",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1:A2")),
                        new SheetArea("Sheet", Area.Parse("C1")),
                        new SheetArea("Sheet", Area.Parse("D1:E5")),
                    }
                };

                // SUMIF clamps the resized sum range to the sheet
                yield return new object[]
                {
                    "SUMIF(A1:A10,1,B1048570)",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("A1:A10")),
                        new SheetArea("Sheet", Area.Parse("B1048570:B1048576")),
                    }
                };

                // SUMIF with a range across sheets has no range size, sum range is kept
                yield return new object[]
                {
                    "SUMIF(Sheet!A1:Other!A3,1,B1)",
                    new[]
                    {
                        new SheetArea("Sheet", Area.Parse("B1")),
                    }
                };

                // Non-ref functions add arguments
                yield return new object[]
                {
                    "POWER(SomeSheet!C4,Other!B1)",
                    new[]
                    {
                        new SheetArea("SomeSheet", Area.Parse("C4")),
                        new SheetArea("Other", Area.Parse("B1")),
                    }
                };
            }
        }

        public static IEnumerable<object[]> NameDependenciesTestCases
        {
            get
            {
                yield return new object[]
                {
                    "WorkbookName  + 5",
                    new[] { new XLName("WorkbookName") }
                };

                yield return new object[]
                {
                    "Sheet!Name",
                    new[] { new XLName("Sheet", "Name") }
                };
            }
        }
    }
}
