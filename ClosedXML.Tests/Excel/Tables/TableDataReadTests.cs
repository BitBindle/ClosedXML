using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests of the read of the records that an insert of data writes to a table or to the cells.
/// </summary>
[TestFixture]
internal class TableDataReadTests
{
    [Test]
    [Issue("283")]
    public void New_data_rows_have_the_values_of_records_that_allow_only_one_read([Values] bool append, [Values] bool isTyped, [Values] bool transpose)
    {
        using var wb = CreateTable(out var table);
        var records = new OneTimeSequence<OneTimeSequence<int>>(new OneTimeSequence<int>(1, 2, 3), new OneTimeSequence<int>(4, 5, 6), new OneTimeSequence<int>(7, 8, 9));
        IEnumerable data = isTyped ? records : new OneTimeSequence<object>(records.Cast<object>().ToArray());

        var range = append ? table.AppendData(data, transpose: transpose) : table.ReplaceData(data, transpose: transpose);

        var expected = transpose ? new XLCellValue[] { 1, 4, 7, 2, 5, 8, 3, 6, 9 } : new XLCellValue[] { 1, 2, 3, 4, 5, 6, 7, 8, 9 };
        CollectionAssert.AreEqual(expected, range.Cells().Select(cell => cell.Value));
        Assert.AreEqual(append ? "A1:C6" : "A1:C4", table.RangeAddress.ToString());
        Assert.AreEqual("Below", table.LastRow().RowBelow().Cell(1).Value);
    }

    [Test]
    [Issue("283")]
    public void New_data_rows_of_a_generic_sequence_have_the_values_of_records_that_allow_only_one_read([Values] bool append)
    {
        using var wb = CreateTable(out var table);
        var data = new OneTimeSequence<IEnumerable<int>>(new OneTimeSequence<int>(1, 2, 3), new OneTimeSequence<int>(4, 5, 6), new OneTimeSequence<int>(7, 8, 9));

        var range = append ? table.AppendData(data) : table.ReplaceData(data);

        CollectionAssert.AreEqual(new XLCellValue[] { 1, 2, 3, 4, 5, 6, 7, 8, 9 }, range.Cells().Select(cell => cell.Value));
    }

    [Test]
    [Issue("283")]
    public void New_data_rows_read_each_property_one_time([Values] bool append)
    {
        using var wb = CreateTable(out var table);
        var records = Enumerable.Range(0, 4).Select(_ => new CountingRecord()).ToArray();

        _ = append ? table.AppendData(records) : table.ReplaceData(records);

        CollectionAssert.AreEqual(new[] { 1, 1, 1, 1 }, records.Select(record => record.Reads));
    }

    [Test]
    [Issue("283")]
    public void Record_that_throws_does_not_change_the_table([Values] bool append, [Values] bool showTotalsRow, [Values("property", "sequence", "records", "text")] string cause)
    {
        using var wb = CreateTable(out var table);
        table.ShowTotalsRow = showTotalsRow;
        IEnumerable data = cause switch
        {
            "property" => new[] { new ThrowingRecord(false), new ThrowingRecord(false), new ThrowingRecord(false), new ThrowingRecord(true) },
            "sequence" => new[] { ThrowAfter(9), ThrowAfter(9), ThrowAfter(9), ThrowAfter(1) },
            "records" => ThrowAfter(3),
            _ => new[] { "a", "b", "c", new string('d', 40000) },
        };

        AssertThrowsWithoutChange<Exception>(table, () => _ = append ? table.AppendData(data) : table.ReplaceData(data));
    }

    [Test]
    [Issue("283")]
    public void Record_without_values_does_not_change_the_table([Values] bool append)
    {
        using var wb = CreateTable(out var table);
        var data = new[] { new[] { 1 }, new[] { 2 }, new[] { 3 }, null };

        AssertThrowsWithoutChange<ArgumentNullException>(table, () => _ = append ? table.AppendData(data) : table.ReplaceData(data));
    }

    [Test]
    [Issue("283")]
    public void Records_with_different_numbers_of_values_keep_all_values([Values] bool append, [Values] bool isUntyped)
    {
        using var wb = CreateTable(out var table);
        var first = new OneTimeSequence<int>(1, 2);
        var second = new OneTimeSequence<int>(3);
        var third = new OneTimeSequence<int>(4, 5, 6, 7);
        IEnumerable data = isUntyped ? new object[] { first, second, third } : new[] { first, second, third };

        var range = append ? table.AppendData(data) : table.ReplaceData(data);

        Assert.AreEqual(append ? "A4:D6" : "A2:D4", range.RangeAddress.ToString());
        var expected = new XLCellValue[] { 1, 2, 3, Blank.Value, 4, 5 };
        CollectionAssert.AreEqual(expected, GetValues(range.Range(1, 1, 3, 2)));
        CollectionAssert.AreEqual(new XLCellValue[] { 6, 7 }, GetValues(range.Range(3, 3, 3, 4)));
    }

    [Test]
    [Issue("283")]
    public void Data_that_gives_equal_names_to_a_table_beside_does_not_change_the_table([Values] bool append, [Values] bool showTotalsRow, [Values] bool isShortRow)
    {
        using var wb = CreateTable(out var table);
        table.ShowTotalsRow = showTotalsRow;
        var ws = table.Worksheet;
        ws.Cell(append ? "E4" : "E2").InsertTable(new[] { (1, 2), (3, 4) }, "U");
        var firstRecord = isShortRow ? new object[] { 1, 2, 3, 4, "x", "x" } : new object[] { 1, 2, 3, 4, "Item2" };
        var data = new[] { firstRecord, new object[] { 1 }, new object[] { 1 } };

        var exception = AssertThrowsWithoutChange<ArgumentException>(table, () => _ = append ? table.AppendData(data) : table.ReplaceData(data));

        StringAssert.Contains("more than one field name", exception.Message);
    }

    [Test]
    [Issue("283")]
    public void Data_can_rename_the_fields_of_a_table_beside([Values] bool append)
    {
        using var wb = CreateTable(out var table);
        var ws = table.Worksheet;
        var other = ws.Cell(append ? "E5" : "E3").InsertTable(new[] { (1, 2), (3, 4) }, "U");
        var data = new[] { new object[] { 1, 2, 3, 4, 5, 6 }, new object[] { 1, 2, 3, 4, "x" } };

        _ = append ? table.AppendData(data) : table.ReplaceData(data);

        CollectionAssert.AreEqual(new[] { "x", "Column2" }, other.Fields.Select(field => field.Name));
    }

    [Test]
    [Issue("283")]
    public void Data_of_a_table_does_not_rename_the_fields_of_a_table_below()
    {
        using var wb = CreateTable(out var table);
        var other = table.Worksheet.Cell("A5").InsertTable(new[] { (1, 2), (3, 4) }, "U");

        table.AppendData(Enumerable.Repeat(new[] { "x", "x", "x", "x" }, 3));

        Assert.AreEqual("A8:B10", other.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { "Item1", "Item2" }, other.Fields.Select(field => field.Name));
    }

    [Test]
    [Issue("283")]
    public void Table_with_equal_header_texts_does_not_change_if_its_rows_can_not_change([Values("append", "replace", "less", "totals")] string method)
    {
        using var wb = CreateTable(out var table, secondHeader: "A");
        var data = new[] { new[] { 1, 2, 3 }, new[] { 4, 5, 6 }, new[] { 7, 8, 9 } };
        Action action = method switch
        {
            "append" => () => table.AppendData(data),
            "replace" => () => table.ReplaceData(data),
            "less" => () => table.ReplaceData(data.Take(1)),
            _ => () => table.ShowTotalsRow = true,
        };

        var oldValues = GetValues(table);

        Assert.Throws<ArgumentException>(() => action());

        Assert.AreEqual("A1:C3", table.RangeAddress.ToString());
        Assert.IsFalse(table.ShowTotalsRow);
        CollectionAssert.AreEqual(oldValues, GetValues(table));
    }

    [Test]
    [Issue("283")]
    public void Table_with_equal_header_texts_does_not_change_if_the_new_data_has_the_same_number_of_rows([Values] bool isTyped)
    {
        using var wb = CreateTable(out var table, secondHeader: "A");
        var data = new[] { new[] { 1, 2, 3 }, new[] { 4, 5, 6 } };
        var oldValues = GetValues(table);

        Assert.Throws<ArgumentException>(() => _ = isTyped ? table.ReplaceData(data, propagateExtraColumns: true) : table.ReplaceData((IEnumerable)data, propagateExtraColumns: true));

        CollectionAssert.AreEqual(oldValues, GetValues(table));
    }

    [Test]
    [Issue("283")]
    public void Table_with_equal_header_texts_can_get_new_rows([Values] bool insertAbove)
    {
        using var wb = CreateTable(out var table, secondHeader: "A");
        var row = table.DataRange.LastRow();

        _ = insertAbove ? row.InsertRowsAbove(1) : row.InsertRowsBelow(1);

        Assert.AreEqual("A1:C4", table.RangeAddress.ToString());
        Assert.AreEqual("Below", table.Worksheet.Cell("A5").Value);
    }

    [Test]
    [Issue("283")]
    public void Insert_that_throws_ends_the_read_of_the_records([Values("table", "data", "late")] string method)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B1").Value = "H";
        ws.Cell("C1").Value = "Y";
        ws.Range("B1:C3").CreateTable();
        var openReads = 0;

        // The table can't have the cells of a different table. The first record gives two fields the name x.
        TestDelegate insert = method switch
        {
            "table" => () => ws.Cell("A1").InsertTable(ReadRows(GetRows()), createTable: false),
            "data" => () => ws.Cell("B1").InsertData(ReadRecords(new object[] { "x", "x" })),
            _ => () => ws.Cell("XFD5").InsertData(ReadRecords(new object[] { 1 }, new object[] { 1, 2 }, new object[] { 1 })),
        };
        Assert.Throws(method == "table" ? typeof(InvalidOperationException) : typeof(ArgumentException), insert);

        Assert.AreEqual(0, openReads);

        IEnumerable<DataRow> ReadRows(DataTable source) => Read(source.Rows.Cast<DataRow>());

        IEnumerable<object[]> ReadRecords(params object[][] records) => Read(records);

        IEnumerable<T> Read<T>(IEnumerable<T> records)
        {
            ++openReads;
            try
            {
                foreach (var record in records)
                    yield return record;
            }
            finally
            {
                --openReads;
            }
        }
    }

    [Test]
    [Issue("283")]
    public void Insert_of_data_reads_a_sequence_of_records_one_time([Values] bool transpose, [Values("typed", "untyped", "rows")] string type)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var source = GetRows();
        IEnumerable data = type switch
        {
            "typed" => new OneTimeSequence<OneTimeSequence<int>>(new OneTimeSequence<int>(1, 2), new OneTimeSequence<int>(3, 4)),
            "untyped" => new OneTimeSequence<object>(new OneTimeSequence<int>(1, 2), new OneTimeSequence<int>(3, 4)),
            _ => new OneTimeSequence<DataRow>(source.Rows.Cast<DataRow>().ToArray()),
        };

        var range = ws.Cell("B2").InsertData(data, transpose);

        Assert.AreEqual("B2:C3", range.RangeAddress.ToString());
        CollectionAssert.AreEqual(transpose ? new XLCellValue[] { 1, 3, 2, 4 } : new XLCellValue[] { 1, 2, 3, 4 }, range.Cells().Select(cell => cell.Value));
    }

    [Test]
    [Issue("283")]
    public void Insert_of_a_table_reads_a_sequence_of_records_one_time([Values] bool createTable)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        var ofSequences = ws.Cell("A1").InsertTable(new OneTimeSequence<OneTimeSequence<int>>(new OneTimeSequence<int>(1, 2), new OneTimeSequence<int>(3, 4)), createTable);
        var ofRows = ws.Cell("D1").InsertTable(new OneTimeSequence<DataRow>(GetRows().Rows.Cast<DataRow>().ToArray()), createTable);

        CollectionAssert.AreEqual(new XLCellValue[] { 1, 2, 3, 4 }, GetValues(ofSequences.DataRange));
        CollectionAssert.AreEqual(new XLCellValue[] { "X", "Y", 1, 2, 3, 4 }, GetValues(ofRows));
    }

    [Test]
    [Issue("283")]
    public void Insert_of_an_empty_sequence_changes_no_cell([Values] bool isDataRow)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        IEnumerable data = isDataRow ? new OneTimeSequence<DataRow>() : new OneTimeSequence<int[]>();

        ws.Cell("B2").InsertData(data);

        Assert.IsTrue(ws.IsEmpty());
    }

    private static TException AssertThrowsWithoutChange<TException>(IXLTable table, Action action)
        where TException : Exception
    {
        var ws = table.Worksheet;
        var oldAddresses = ws.Tables.Select(t => t.RangeAddress.ToString()).ToList();
        var oldValues = GetValues(ws.Range("A1:J12"));

        var exception = Assert.Catch<TException>(() => action());

        CollectionAssert.AreEqual(oldAddresses, ws.Tables.Select(t => t.RangeAddress.ToString()));
        CollectionAssert.AreEqual(oldValues, GetValues(ws.Range("A1:J12")));
        return exception;
    }

    private static XLCellValue[] GetValues(IXLRangeBase range) => range.Cells().Select(cell => cell.Value).ToArray();

    private static IEnumerable<int> ThrowAfter(int count)
    {
        for (var i = 0; i < count; ++i)
        {
            if (i == 3)
                yield break;

            yield return i;
        }

        throw new InvalidOperationException("The source is not available.");
    }

    private static DataTable GetRows()
    {
        var source = new DataTable();
        source.Columns.Add("X", typeof(int));
        source.Columns.Add("Y", typeof(int));
        source.Rows.Add(1, 2);
        source.Rows.Add(3, 4);
        return source;
    }

    /// <summary>
    /// Creates a table with two data rows in A1:C3 and a text below it.
    /// </summary>
    private static XLWorkbook CreateTable(out IXLTable table, string secondHeader = "B")
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { new[] { "A", secondHeader, "C" }, new[] { "a2", "b2", "c2" }, new[] { "a3", "b3", "c3" }, new[] { "Below" } });
        table = ws.Range("A1:C3").CreateTable("T");
        return wb;
    }

    /// <summary>
    /// A sequence that throws if a caller reads it again. A reader of a database has the same behavior.
    /// </summary>
    private sealed class OneTimeSequence<T>(params T[] items) : IEnumerable<T>
    {
        private bool _isRead;

        public IEnumerator<T> GetEnumerator()
        {
            if (_isRead)
                throw new InvalidOperationException("The sequence allows only one read.");

            _isRead = true;
            return items.AsEnumerable().GetEnumerator();
        }

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    private sealed class CountingRecord
    {
        internal int Reads { get; private set; }

        public int Value => ++Reads;
    }

    private sealed class ThrowingRecord(bool isThrowing)
    {
        public int First => 1;

        public int Second => isThrowing ? throw new InvalidOperationException("The value is not available.") : 2;
    }
}
