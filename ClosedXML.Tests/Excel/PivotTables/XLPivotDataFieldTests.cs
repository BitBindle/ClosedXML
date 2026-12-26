using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.PivotTables;

/// <summary>
/// Tests methods of interface <see cref="IXLPivotValue"/> implemented through <see cref="XLPivotDataField"/>.
/// </summary>
[TestFixture]
internal class XLPivotDataFieldTests
{
    [Test]
    public void BaseItemValue_is_saved_as_position_in_items_of_base_field()
    {
        // ECMA-376 defines dataField@baseItem as an index into the items of the base field.
        // The City items are in reverse order, thus shared item 2 "Rome" is at position 1.
        using var ms = CreateFileWithReversedCityItems();
        using (var wb = new XLWorkbook(ms))
        {
            var value = wb.Worksheet(1).PivotTable("pt").Values.Single();
            value.ShowAsDifferenceFrom("City").And("Rome");

            Assert.AreEqual(XLCellValue.FromObject("Rome"), value.BaseItemValue);
            wb.Save();
        }

        using (var document = SpreadsheetDocument.Open(ms, false))
        {
            var definition = document.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single().PivotTableDefinition!;
            var dataField = definition.DataFields!.Elements<DataField>().Single();
            Assert.AreEqual(1, dataField.BaseItem!.Value);
        }

        using (var wb = new XLWorkbook(ms))
        {
            var value = wb.Worksheet(1).PivotTable("pt").Values.Single();
            Assert.AreEqual(XLCellValue.FromObject("Rome"), value.BaseItemValue);
        }
    }

    /// <summary>
    /// Excel writes <c>baseField="0" baseItem="0"</c> also for a data field that does not use them. The field 0 can have no items.
    /// </summary>
    [TestCase("Normal", 0, 0, false)]
    [TestCase("DifferenceFrom", 0, 0, false)]
    [TestCase("Normal", 1, 0, true)]
    [TestCase("DifferenceFrom", 1, 0, true)]
    [TestCase("PercentageOf", 1, 0, true)]
    [TestCase("PercentageDifferenceFrom", 1, 0, true)]
    [TestCase("DifferenceFrom", 1, 100, false)]
    [TestCase("DifferenceFrom", 9, 0, false)]
    [Issue("353")]
    public void Sheet_with_a_base_item_can_be_copied_to_a_different_workbook(string calculation, int baseField, int baseItem, bool hasItem)
    {
        using var file = CreateFileWithReversedCityItems();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var definition = document.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single().PivotTableDefinition!;
            var dataField = definition.DataFields!.Elements<DataField>().Single();
            dataField.BaseField = baseField;
            dataField.BaseItem = (uint)baseItem;
            dataField.ShowDataAs = calculation switch
            {
                "DifferenceFrom" => ShowDataAsValues.Difference,
                "PercentageOf" => ShowDataAsValues.Percent,
                "PercentageDifferenceFrom" => ShowDataAsValues.PercentageDifference,
                _ => null,
            };
        }

        using var source = new XLWorkbook(file);
        var value = source.Worksheet(1).PivotTable("pt").Values.Single();
        XLCellValue expected = hasItem ? "Oslo" : Blank.Value;
        Assert.AreEqual(expected, value.BaseItemValue);

        using var saved = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            source.Worksheet(1).CopyTo(wb, "Copy");
            wb.SaveAs(saved, validate: true);
        }

        using var copy = new XLWorkbook(saved);
        var copiedValue = copy.Worksheet("Copy").PivotTable("pt").Values.Single();
        Assert.AreEqual(calculation, copiedValue.Calculation.ToString());
        Assert.AreEqual(calculation == "Normal" ? Blank.Value : expected, copiedValue.BaseItemValue);
    }

    [Test]
    public void BaseItemValue_needs_base_field()
    {
        using var wb = new XLWorkbook();
        var value = CreatePivotTable(wb).Values.Single();

        Assert.Throws<InvalidOperationException>(() => value.SetBaseItemValue("Rome"));
    }

    /// <summary>
    /// Creates a file with City on the row axis. The data items of the City field are in reverse
    /// order of the shared items. Excel can save such an order, for example after a sort of the items.
    /// </summary>
    private static MemoryStream CreateFileWithReversedCityItems()
    {
        var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            CreatePivotTable(wb);
            wb.SaveAs(ms);
        }

        using (var document = SpreadsheetDocument.Open(ms, true))
        {
            var definition = document.WorkbookPart!.WorksheetParts.Single().PivotTableParts.Single().PivotTableDefinition!;
            var cityItems = definition.PivotFields!.Elements<PivotField>().ElementAt(1).Items!;
            var dataItems = cityItems.Elements<Item>().Where(i => i.Index is not null).ToList();
            foreach (var item in dataItems)
                item.Remove();

            dataItems.Reverse();
            for (var i = 0; i < dataItems.Count; ++i)
                cityItems.InsertAt(dataItems[i], i);
        }

        return ms;
    }

    private static IXLPivotTable CreatePivotTable(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        var data = ws.Cell("A1").InsertData(new object[]
        {
            ("Name", "City", "Value"),
            ("Cake", "Tokyo", 7),
            ("Pie", "Paris", 4),
            ("Waffle", "Rome", 5),
            ("Bun", "Oslo", 9),
        });
        var pt = ws.PivotTables.Add("pt", ws.Cell("F2"), data);
        pt.RowLabels.Add("City");
        pt.Values.Add("Value");
        return pt;
    }
}
