******
Tables
******

Excel can create a table from a range in a worksheet.

.. image:: img/tables-ribbon.png
   :alt: A button in Excel ribbon menu to convert selected range to a table.

Table creation
==============

Table can be created during data insertion or from existing data.

* `IXLCell.InsertTable` - create table when data is being inserted.
* `IXLRange.CreateTable` - create table from existing data.

.. code-block:: csharp
   :caption: Sample to create a tables

   using ClosedXML.Excel;

   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();
   ws.ColumnWidth = 12;
   ws.FirstCell().InsertTable(new[]
   {
       new Pastry("Pie", 10),
       new Pastry("Cake", 7),
       new Pastry("Waffles", 17)
   }, "PastrySales", true);

   ws.Range("D2:D5").CreateTable("Table");

   wb.SaveAs("tables-create.xlsx");

   record Pastry(string Name, int Sales);

Since each column represents a field and each field must have a non-empty
unique name in the table, the table creation methods will autogenerate
a name for columns that are empty.

If a file has different values for the internal name and the display name of a table, ClosedXML uses the
display name. Formulas refer to the display name.

.. image:: img/tables-create.png
  :alt: Excel with a created tables.

Table resizing
==============

Table can be resized. If any header cell of a new range is empty, it will be
filled with a auto-generated column name.

.. code-block:: csharp
   :caption: Sample to resize a table

   using ClosedXML.Excel;

   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();

   ws.Cell(1, 1).Value = "Foo";
   ws.Cell(1, 2).Value = "Bar";
   ws.Range("A2:B5").Value = 10;
   var table = ws.Range("A1:B5").CreateTable();

   table.Resize("B1", "D3");

   wb.SaveAs("tables-resize.xlsx");


.. image:: img/tables-resizing.png
  :alt: Excel with a resized table.

The new range needs a header row and at least one data row.
If the table shows a totals row, the last row of the new range becomes the totals row. As in Excel, this is
different if the new range ends above the old totals row. The totals row is then the row below the new range. For
example, a table has the range *A5:C10* with the totals row 10. `Resize("A5:C8")` gives *A5:C9*, and
`Resize("A5:C12")` gives *A5:C12*.

If the table keeps its header row, the blank cells of the new rows below get the formula of their column. This applies
if all data cells of the column have the same formula, or if the file has a formula for the column.

The new range can't overlap a different table or the autofilter of the sheet. A move of the totals row also can't
move only some of their cells, and it can't move the header cells of the new range. `IXLTable.Resize` then throws
`InvalidOperationException` and does not change the sheet.

Table theme
===========

Every table has a theme. A newly created table has a *None* theme. Table theme
can be changed through `IXLTable.Theme` property to a member of `XLThemeTable`
class. In order to map the `XLThemeTable` member to an Excel theme, use a tooltip that
is displayed over the theme in the Excel.

.. image:: img/tables-themes-ribbon.png
   :alt: A tooltip that displays the name of a theme.

.. code-block:: csharp
   :caption: Sample showing the table structure modification.

   using ClosedXML.Excel;

   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();

   ws.Cell("A1").SetValue("First");
   ws.Cell("A2").InsertData(Enumerable.Range(1, 5));
   ws.Cell("B1").SetValue("Second");
   ws.Cell("B2").InsertData(Enumerable.Range(1, 5));

   var table = ws.Range("A1:B6").CreateTable();
   table.Theme = XLTableTheme.TableStyleLight16;

   table = table.CopyTo(ws.Cell("D1")).CreateTable();
   table.Theme = XLTableTheme.TableStyleDark2;

   table = table.CopyTo(ws.Cell("G1")).CreateTable();
   table.Theme = XLTableTheme.TableStyleMedium15;

   wb.SaveAs("tables-themes.xlsx");

.. image:: img/tables-theme.png
   :alt: A worksheet with three table, each one has a different theme.

Table style options
===================

Table has a style that can affect how it is displayed in a worksheet.
`IXLTable` contains several properties that can modify how is the table
displayed.

.. image:: img/tables-style-options.png
   :alt: Checkboxes in Excel that can modify table style.

.. code-block:: csharp
   :caption: Sample showing the table structure modification.

   using ClosedXML.Excel;

   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();

   ws.Cell("A1").SetValue("First");
   ws.Cell("A2").InsertData(Enumerable.Range(1, 5));
   ws.Cell("B1").SetValue("Second");
   ws.Cell("B2").InsertData(Enumerable.Range(1, 5));

   var table = ws.Range("A1:B6").CreateTable();
   table.CopyTo(ws.Cell("D1")).CreateTable();

   table
       .SetShowHeaderRow(false)
       .SetShowRowStripes(false)
       .SetShowColumnStripes(true)
       .SetShowAutoFilter(true)
       .SetShowTotalsRow(true);

   // Totals can be set only if the totals row is displayed
   table.Field("First").TotalsRowFunction = XLTotalsRowFunction.Sum;
   table.Field("Second").TotalsRowFunction = XLTotalsRowFunction.Average;

   wb.SaveAs("tables-structure.xlsx");

The sample sets the style options only for one table and has a second table
one for comparison.

.. image:: img/tables-structure.png
   :alt: Excel with a modified table structure.

Table name
==========

Table has a name. The table name can be used in formulas through structured references, e.g. `=SUM(PastryTable[Sales])`
instead of referencing column cells directly.

Name of the table must be unique across a workbook. `IXLTable.Name`, `CreateTable`, `InsertTable`, `IXLTables.Add` and
`AddWorksheet` with a ``DataTable`` check the full workbook. They throw ``ArgumentException`` before they change the workbook.
A table from `IXLRange.AsTable` or from `InsertTable` with ``createTable: false`` can have the name of a table on a different
sheet, because the file does not have such a table. A load accepts a file with equal names.

A table name can't have whitespace, and it can't be a cell reference or the name of a defined name. The API
documentation of ``IXLTable.Name`` has all rules. The setter throws ``ArgumentException`` for a name
that breaks a rule.

.. code-block:: csharp
   :caption: How to use table name in structural reference.

   using ClosedXML.Excel;

   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();
   ws.FirstCell().InsertTable(new[]
   {
       new Pastry("Pie", 10),
       new Pastry("Cake", 7),
       new Pastry("Waffles", 17)
   }, "PastrySales", true);

   ws.Cell("D2").Value = "Total pastry sales:";
   ws.Cell("D3").FormulaA1 = "SUM(PastrySales[Sales])";

   wb.SaveAs("tables-formula-reference.xlsx");

   record Pastry(string Name, int Sales);

.. image:: img/tables-table-name-structured-reference.png
  :alt: Excel with a formula referencing the table name.

You can change table name through `IXLTable.Name` property. The structured references of the workbook then get the new
name. This applies to cells, defined names, conditional formats, data validations, sparklines and totals. The formulas keep
their results. A pivot table that uses the table also gets the new name. A text in a formula stays the same, for example
the text of `INDIRECT`.

A removed table and the object from `IXLRange.AsTable` are not in the list of the sheet. A new name of such an object does
not change the formulas. The totals with a function get the new name when a sheet gets the table again.

A formula can also have only the name of the table, for example `=SUM(PastrySales)`. This is the data of the table without
the header row and the totals row. A set of a cell formula or of a defined name adds the brackets that a file has, so
`FormulaA1` is `SUM(PastrySales[])`. A defined name with the same text has priority. The table and the defined name must be
in the workbook before the set.

In a cell of the table, a formula can omit the name of the table. For example, `=[@Sales]*2` uses the value of the
column *Sales* in the row of the formula. `PastrySales[@Sales]` is the same reference. A file has a different form, so
`FormulaA1` is `[[#This Row],[Sales]]*2`. The saved file also has the name of the table.

For a column whose name starts with `@`, write an apostrophe before the character, for example `PastrySales['@Sales]`.
`FormulaA1` then has two pairs of brackets: `PastrySales[[@Sales]]`. The saved file has `PastrySales[@Sales]`, as Excel
writes it. In the text of `INDIRECT`, the apostrophe is also necessary.

The formula with the structured reference calculates again after a change of the
table or of its cells.

Copy a table
============

``IXLTable.CopyTo(IXLWorksheet)`` copies a table and its cells to the same address of a different sheet.
If the workbook already has a table with this name, the copy gets a number after the name. The formulas
in the copied cells then use the new name. The copied conditional formats and data validations also use it.

The copy has the conditions of the filter. With a condition, the hidden rows of the table are also hidden in
the copy. A hidden row also hides the cells beside the table. If such a cell has content, the copy has no
conditions and the method hides no row.

Append and replace data
=======================

`IXLTable.AppendData` adds rows with new data to the table. `IXLTable.ReplaceData` replaces all data rows.
The cells below the table move, so the table does not write over them. If the parameter `transpose` is *true*,
each record is a column. The number of data rows is then the number of items of the longest record.

Both methods read each record one time, before they change the table. If a record throws, the table does not change.

The data can have fewer columns than the table. In the other columns, the new rows get the calculated column formula,
as in Excel. This is the formula that all data cells of the column have, or the formula of the column in the file. A
column without such a formula has blank cells in the new rows. If the parameter `propagateExtraColumns` is *true*, the
new rows get the values and the formulas of the last data row.

.. code-block:: csharp

   // The table has the columns Name, Country and Length. All cells of Length have a formula.
   table.AppendData(new[] { "Ben" }, propagateExtraColumns: true);  // Country has the value of the row above.
   table.AppendData(new[] { "Anna" });                              // Country is blank, Length has the formula.

Sort data
=========

`IXLTable.Sort(String)` accepts a list of field names or column numbers with commas between them. Each one
can have the order *ASC* or *DESC* after it, for example *First Name DESC, Age*. A field name can have spaces.

If a field has the name *2024*, the text *2024* means this field and not a column number.

A field name can have commas, for example *Name, First DESC, Age*. If a text has more than one meaning, the first
names or numbers are as short as possible. For example, a table has the fields *A*, *B* and *A, B*. The text *A, B*
then means the fields *A* and *B*. To sort by the third field, use its column number:

.. code-block:: csharp

   table.Sort(table.Field("A, B").Index + 1);

A sort of a table does not move the header row and the totals row.

Header & Fields
===============

Table can display a header row. Header row displays names of the table
fields. Table field consists of data cells in a single column of the table.
Whether the header row is displayed or not is determined by the
`IXLTable.ShowHeaderRow` property.

As in Excel, a delete can't remove only the header row. For example, `IXLRow.Delete` throws
`InvalidOperationException` and does not change the sheet. ClosedXML also refuses a delete of the header row
together with a part of the data rows. Set
`IXLTable.ShowHeaderRow` to `false`, or delete all rows of the table.

ClosedXML table creation methods will use first values to deterine field names
and will always display header by default (though it can be hidden).

Field names must be of type `string`. Field name can be changed either through
`IXLTableField.Name` property or by setting a cell value, provided header column
is shown. Cell value is converted to string though.

A new name also goes to all structured references of the workbook. This applies to cells, defined names, conditional
formats, data validations and totals. Each reference stays at its column, also if two fields swap their names. For
example, `InsertData` can write the names *B* and *A* over the names *A* and *B*. A load does not change a formula.

If the table loses a field, the references to it become `#REF!` in the text of the formulas. Examples are a delete of the
column and a `Resize`. This also applies if a reference can't have the new name, because it has only spaces. So a
reference does not use a different field that gets the old name later.

A field can't have the name of another field. If a header cell, `IXLTableField.Name`, `IXLCell.InsertData`
or `IXLRange.Transpose` gives two fields the same name, ClosedXML throws `ArgumentException` and does not change the sheet. If a
header cell gets a blank value or an empty text, the field gets a name such as *Column1*.

`IXLRange.Transpose` can move the tables below and beside the range. If a table would overlap a different table or the
autofilter of the sheet, the method throws `InvalidOperationException` and does not change the sheet. It also throws
if a table would lose its last data row, or if an array formula with more than one cell would move into a table.
The method also throws this exception if it would move only some cells of a table.

The text of a rich text in a header cell is also the name of the field. Each change of the rich text
renames the field and keeps the formats. If another field has the new text, the change throws
`ArgumentException`. This includes the text after each `AddText`. After `ClearText`, the field and the
cell get a name such as *Column1*. The next `AddText` of the same object replaces this name.

A copy over a header cell does not throw. If another field has the copied text, the cell and the field get the text with
a number, for example *Sales2*. This also applies if the other field has the name from a header formula. A cleared
header cell gets a name that no other field has.

A `'` at the start of a set name is a quote prefix, as in the value of a cell. The cell and the field have the name
without it.

A new table can have equal names in its header row. The fields get their names when all names are unique.

A header cell can have a formula. The name of the field is then the text of the last result. If the result is
equal to the text of a different header cell, the name gets a number, for example *Sales2*.

During a calculation, a reference means the column that had the name before the calculation. After the calculation, all
formulas get the new names, and they keep their results. For example, the formula of the header cell of column *A* has
the result *Sales* and then the result *Costs*. The formula `SUM(Data[Sales])` becomes `SUM(Data[Costs])` and still
uses column *A*, also if a different header formula now has the result *Sales*. A name in a text, for example for
`INDIRECT`, does not change. It means the column that has the name after the calculation.

In Excel, a header cell of a table has a text and no formula. So a save writes the name of the field into the
cell of the file. If a header cell needs a calculation, the save first calculates the changed formulas of the
workbook. The workbook in memory keeps its formulas. The exception is an array formula with cells in the header row
and below it. A save or a hide of the header row replaces it with its results. A read of the fields also does this, if
a result is not a text.

A read of `IXLTableField.Name` does not calculate the formula. Some operations first calculate the header cells
that need it. Examples are `AsNativeDataTable`, `AsDynamicEnumerable`, a hide of the header row, and a copy of
the table or of its sheet. A pivot table that uses the table also does this.

A search by name also calculates first, for example `Field("Sales")` or `Sort("Sales")`. A name always means the
column that has this name now. So a search for the old name of a header formula throws
`ArgumentOutOfRangeException`. If you keep a name from `IXLTableField.Name` in a variable, calculate the workbook
before you read the name.

Before the calculation, each empty header cell gets its name, for example *Column1*. A header formula can read this
cell. A formula that fails, for example with a circular reference, keeps its last result as the name.

A formula such as `RAND()` can get a new result during a save or a copy. All parts of the file or of the copy have the
name from the start of the operation.

A copy has the same field names as the table. If a header formula has a different result in the new sheet, the name
replaces the formula in the copy.

Individual table fields can be accessed through `IXLTable.Field(string name)` method
or by `IXLTable.Fields` collection. There isn't an indexer.

Header row is not the source of truth for field name, the field name is only
projected to the header row cells. Fields have names, whether table has header
row or not, as demonstrated by the sample.

.. code-block:: csharp

   using ClosedXML.Excel;

   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();

   ws.Cell("A1").SetValue("Original Name");
   ws.Cell("A2").InsertData(Enumerable.Range(1, 5));

   var table = ws.Range("A1:A6").CreateTable("Table");
   table.ShowHeaderRow = false;
   ws.Cell("A1").Value = "Changed Name";

   // Reference original name of the field, although the actual value
   // in the cell where header used to be is changed.
   ws.Cell("D2").FormulaA1 = "SUM(Table[Original Name])";

   wb.SaveAs("tables-header.xlsx");


.. image:: img/tables-header.png
   :alt: Excel that displays a correctly calculated value through a formula with original name.

Totals
======

Table can display a totals row. Totals row usually contains formulas that
summarize the field values. Whether the totals row is displayed or not is
determined by the `IXLTable.ShowTotalsRow` property.

The totals row moves the cells below the table down. If this moves only some
columns of a different table, the property throws an ``InvalidOperationException``
and does not change the sheet. Excel also refuses such a change. An insert, a delete
and ``AppendData`` have the same rule. For a shift to the right or to the left, the
rule applies to the rows of a table.

Two tables cannot have the same cells. A change that puts a table on cells of
a different table or of the autofilter of the sheet throws the same exception.

Methods that modify totals row will throw an exception if the table doesn't
show totals row.

.. code-block:: csharp

   using ClosedXML.Excel;

   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();

   var table = ws.Cell("A1").InsertTable(new[]
   {
       new Pastry("Cake", 39, 3),
       new Pastry("Waffles", 15, 12),
       new Pastry("Pie", 19, 27)
   });

   table.ShowTotalsRow = true;
   table.Field(nameof(Pastry.Name)).TotalsRowLabel = "Avg.";
   table.Field(nameof(Pastry.UnitPrice)).TotalsRowFunction = XLTotalsRowFunction.Average;
   table.Field(nameof(Pastry.Sold)).TotalsRowFunction = XLTotalsRowFunction.Average;

   wb.SaveAs("tables-totals.xlsx");

   record Pastry(string Name, double UnitPrice, int Sold);

.. image:: img/tables-totals.png
   :alt: Excel with a table that has totals row with average values.

It's also possible to use a custom formula through `IXLTableField.TotalsRowFormulaA1`
property. Formula should reference table fields through structured
references to ensure correctness even after table resizing.

A field has a label or a formula in the totals row. If you set one, ClosedXML removes the other one.
The formula of a `TotalsRowFunction` follows a new name of its field. The function `None` removes the formula from
the cell.

The content of the totals cell is the total of the field. If you set a formula in the cell, it replaces the function or the
label. The function is then `Custom`. If the formula is the same as the formula of a function, for example
`SUBTOTAL(109,[Sold])`, the field gets this function. A value replaces the function with a label. If the table object is not
in the sheet, it reads the cells before the next operation that uses the totals.

If you hide the totals row and show it again, ClosedXML writes the labels and the formulas again. A cell reference to
the hidden totals row becomes `#REF!`, as in Excel. A structured reference stays. A save with a hidden totals
row does not write its labels and formulas.

If you delete the full totals row, for example with its sheet row, the table does not keep its labels and
formulas. An insert that moves the full totals row out of the sheet has the same result.

If a `Resize` removes a column, the function of its total also goes. A label or a formula of the user stays in the sheet. It
moves down with the totals row if the table gets more rows.

A `Resize` can also use a different header row. If a cell of this row has the name of a field, the total of the field moves
to the column of this cell.

Auto Filter
===========

Table can be filtered and sorted through auto filter feature. For more details, see
autofilter documentation.

.. code-block:: csharp

   using ClosedXML.Excel;

   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();

   var table = ws.Cell("B3").InsertTable(new[]
   {
       new Pastry("Cake", 39, 3),
       new Pastry("Waffles", 15, 12),
       new Pastry("Pie", 19, 27)
   });

   table.ShowAutoFilter = true;

   // Must enable the filter of a new table. The filter of a loaded table is enabled.
   table.AutoFilter.IsEnabled = true;

   // Sort by first column, desc
   table.AutoFilter.Sort(1, XLSortOrder.Descending);

   // Only pastries that sold more than 10 pieces (through column number in the table)
   table.AutoFilter.Column(3).GreaterThan(10);

   wb.SaveAs("tables-autofilter.xlsx");

   record Pastry(string Name, double UnitPrice, int Sold);


.. image:: img/tables-autofilter.png
   :alt: Excel displaying the result from the sample.
