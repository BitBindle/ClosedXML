using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.PivotTables;

/// <summary>
/// A pivot chart without a pivot table on a worksheet has its pivot table in a part of the workbook part. The save gives new ids to
/// the formats, and the ids of this pivot table must follow them.
/// </summary>
[TestFixture]
public class PivotTableWithoutWorksheetTests
{
    private static readonly XNamespace Main = PackageEditor.Main;

    /// <summary>
    /// The formats of the pivot fields, the data field and the areas.
    /// </summary>
    private static readonly string[] Formats = ["0.0\"x\"", "id 57", "no format", "0.0\"x\"", "bold", "no format"];

    private static readonly TestCaseData[] Changes = new (string Name, Action<XLWorkbook> Change)[]
    {
        ("no change", _ => { }),
        ("new formats", wb =>
        {
            var ws = wb.Worksheet("Data");
            ws.Cell("Z1").Style.NumberFormat.Format = "0.0000000";
            ws.Range("A1:A2").AddConditionalFormat().WhenIsTrue("TRUE").Font.Underline = XLFontUnderlineValues.Single;
        }),
        ("delete of the other formats", wb =>
        {
            wb.Worksheet("Data").Cell("Z1").Clear();
            wb.Worksheet("Data").ConditionalFormats.RemoveAll();
        }),
    }.Select(data => new TestCaseData(data.Change).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(Changes))]
    [Issue("321")]
    public void Ids_follow_the_formats(Action<XLWorkbook> change)
    {
        using var file = CreateFile();
        CollectionAssert.AreEqual(Formats, ReadFormats(file));
        using var wb = new XLWorkbook(file);
        change(wb);

        for (var i = 0; i < 2; i++)
        {
            using var saved = Save(wb);
            CollectionAssert.AreEqual(Formats, ReadFormats(saved));
            using var loaded = new XLWorkbook(saved);
            using var savedAfterLoad = Save(loaded);
            CollectionAssert.AreEqual(Formats, ReadFormats(savedAfterLoad));
        }
    }

    [TestCaseSource(nameof(Changes))]
    [Issue("321")]
    public void Ids_follow_the_formats_after_a_failed_save(Action<XLWorkbook> change)
    {
        foreach (var isFailedInPlace in new[] { true, false })
        {
            using var file = CreateFile();
            using var wb = new XLWorkbook(file);
            change(wb);
            var failing = wb.AddWorksheet("Failing");
            failing.Cell("A1").InsertData(new[] { "h", "1" });
            failing.Range("A1:A2").CreateTable();
            failing.Row(2).Delete();
            Assert.Throws<EmptyTableException>(() =>
            {
                if (isFailedInPlace)
                    wb.Save(validate: false);
                else
                    Save(wb).Dispose();
            });
            failing.Delete();

            for (var i = 0; i < 2; i++)
            {
                wb.Save(validate: false);
                CollectionAssert.AreEqual(Formats, ReadFormats(file));
            }
        }
    }

    /// <summary>
    /// The save can give such an id to a different format.
    /// </summary>
    [Test]
    [Issue("321")]
    public void Save_removes_a_user_format_id_without_a_format()
    {
        using var file = CreateFile();
        PackageEditor.Edit(file, GetPath(file), text =>
        {
            var table = XElement.Parse(text);
            table.Descendants(Main + "dataField").Single().SetAttributeValue("numFmtId", 999);
            table.Descendants(Main + "format").First().SetAttributeValue("dxfId", 999);
            return table.ToString();
        });
        using var wb = new XLWorkbook(file);

        using var saved = Save(wb);

        CollectionAssert.AreEqual(new[] { "0.0\"x\"", "id 57", "no format", "no format", "no format", "no format" }, ReadFormats(saved));
    }

    /// <summary>
    /// Create a file with a pivot table on a worksheet and with a pivot table of the workbook part.
    /// </summary>
    private static MemoryStream CreateFile()
    {
        MemoryStream file;
        using (var wb = new XLWorkbook())
        {
            var data = wb.AddWorksheet("Data");
            data.Cell("A1").InsertData(new object[] { new object[] { "a", "b", "c" }, new object[] { "k", "x", 1 } });
            data.Cell("Z1").Style.NumberFormat.Format = "0.000";
            data.Range("A1:A2").AddConditionalFormat().WhenIsTrue("TRUE").Font.Italic = true;
            foreach (var name in new[] { "Sheet", "Chart" })
            {
                var pivotTable = wb.AddWorksheet(name).PivotTables.Add(name, wb.Worksheet(name).Cell("A1"), data.Range("A1:C2"));
                pivotTable.RowLabels.Add("a");
                pivotTable.Values.Add("c");
            }

            var chart = wb.Worksheet("Chart").PivotTables.Single();
            chart.Values.Single().NumberFormat.Format = "0.0\"x\"";
            chart.StyleFormats.RowGrandTotalFormats.ForElement(XLPivotStyleFormatElement.Label).Style.Font.Bold = true;
            file = PackageEditor.Save(wb);
        }

        string chartPath;
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var part = document.WorkbookPart!.WorksheetParts.SelectMany(sheet => sheet.PivotTableParts).Single(table => table.PivotTableDefinition!.Name == "Chart");
            chartPath = part.Uri.OriginalString;
            var definition = part.PivotTableDefinition!;
            var fields = definition.PivotFields!.Elements<PivotField>().ToList();
            fields[0].NumberFormatId = definition.DataFields!.Elements<DataField>().Single().NumberFormatId!.Value;
            fields[1].NumberFormatId = 57;
            definition.Formats!.AppendChild(new Format(new PivotArea()) { Action = FormatActionValues.Blank });
            definition.Formats.Count = 2;
        }

        // The SDK reads a relationship from the workbook part to a pivot table part, but it can't add one.
        PackageEditor.Edit(file, "xl/_rels/workbook.xml.rels", xml => xml.Replace("</Relationships>",
            $"<Relationship Id=\"rIdChart\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable\" Target=\"{chartPath}\"/></Relationships>"));
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var workbookPart = document.WorkbookPart!;
            var sheet = workbookPart.Workbook!.Sheets!.Elements<Sheet>().Single(sheet => sheet.Name == "Chart");
            var sheetPart = workbookPart.GetPartById(sheet.Id!);
            sheetPart.DeletePart(((WorksheetPart)sheetPart).PivotTableParts.Single());
            workbookPart.DeletePart(sheetPart);
            sheet.Remove();
        }

        file.Position = 0;
        return file;
    }

    /// <summary>
    /// The validator of the SDK does not know the relationship from the workbook part to a pivot table part.
    /// </summary>
    private static MemoryStream Save(XLWorkbook workbook) => PackageEditor.Save(workbook, validate: false);

    private static string GetPath(MemoryStream stream)
    {
        using var document = SpreadsheetDocument.Open(stream, false);
        return document.WorkbookPart!.GetPartsOfType<PivotTablePart>().Single().Uri.OriginalString.TrimStart('/');
    }

    private static List<string> ReadFormats(MemoryStream stream)
    {
        var styles = PackageEditor.Read(stream, "xl/styles.xml");
        var numberFormats = styles.Descendants(Main + "numFmt").ToDictionary(format => format.Attribute("numFmtId")!.Value, format => format.Attribute("formatCode")!.Value);
        var dxfs = styles.Element(Main + "dxfs")!.Elements().ToList();
        var table = PackageEditor.Read(stream, GetPath(stream));
        var result = table.Descendants(Main + "pivotField").Concat(table.Descendants(Main + "dataField")).Select(field => field.Attribute("numFmtId")?.Value switch
        {
            null => "no format",
            var id => numberFormats.GetValueOrDefault(id, "id " + id)
        }).ToList();
        result.AddRange(table.Descendants(Main + "format").Select(format => format.Attribute("dxfId") is { } id
            ? dxfs[(int)id].Descendants(Main + "b").Any() ? "bold" : "other"
            : "no format"));
        return result;
    }
}
