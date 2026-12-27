************
Pivot tables
************

Pivot table is a tool that can summarize data from a range of cells and display
summarized data in a second table that is called pivot table.

.. image:: img/pivot-table-ribbon.png
   :alt: A button in Excel ribbon menu to create a new pivot table from selected range.

Pivot table structure
=====================

This chapter describes how is pivot table represented: 

* Pivot cache - a data store that contains all values from the source range.
* Pivot table - a table in a workbook that displays summarized data from the
  pivot cache.
* Pivot fields - a row or column in a pivot table. In most cases, it is
  a representation of a column from the cache, but it cann be also a part
  (year, month, day) of a date column.
* Pivot value fields - values displayed in a data area of a table.

Pivot Cache (`IXLPivotCache`)
-------------------------------

Pivot cache stores a copy of data from the original data source. It is a cache
and the data are not updated automatically, user has to call
`IXLPivotCache.Refresh()` to update them. Each column in the original source
represents a field that can be displayed in a pivot table.

One pivot cache can be used by multiple pivot tables. That allows for a
different summarization of a underlaying data without an expensive data
duplication.

.. image:: img/pivot-table-ribbon-refresh-button.png
   :alt: A button in Excel ribbon menu that refreshes pivot table cached data.

All pivot caches in a workbook are accessible through `XLWorkbook.PivotCaches`
collection. The cache for a specific pivot table can be retrieved through
`IXLPivotTable.PivotCache` property.

Pivot Table (`IXLPivotTable`)
-----------------------------

Pivot table transforms data from the pivot cache to display a summary
information. Pivot table takes data from a some fields from the cache and uses
them to display the data in a tabular form.

The rows/columns of the pivot table contain distinct values of the row/column
fields and the value fields contain calculated values (e.g. sum or average)
of all values in a cache that belong to the record that contains values of
respective row/column in the pivot table.

.. image:: img/pivot-table-structure.png

All pivot tables for a worksheet are accessible through `IXLWorksheet.PivotTables`
collection.

Row/Column Fields (`IXLPivotField`)
^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^

Row/Column pivot table fields of a pivot tables contain a distinct values from
the pivot cache for their field. The values are displayed across the axis of
the field.

.. image:: img/pivot-table-structure-two-fields.png

Notice that only *distinct* values are displayed and also only the combination
that exist in the cache. There is no "Sampling", "Pie" columns, because there
is no such row in the cache and thus no summarization can be done for such
values.

Row/Column pivot field determines

* order in which are values displayed in a row/column of a pivot table
* which values are shown and which are hidden in a row/column of a pivot table
* whether subtotals should be shown for a field values and how should subtotals be calculated.

Row fields of a pivot table are stored and can be added/deleted in the
`IXLPivotTable.RowLabels` collection and column fields in
`IXLPivotTable.ColumnLabels` collection.

Value Fields (`IXLPivotValue`)
^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^

Value pivot table fields are display data in a summarized form. It determines

* How should the value of a data cell be summarized (e.g. sum or count)
* How should the values be shown to the user (e.g. directly as a value or
  as a difference from previous value)
  
Value fields are stored and can be added/deleted through `IXLPivotTable.Values`
collection. The calculation method for the field can be set through
`IXLPivotValue.Calculation` property.

Report Fields (`IXLPivotField`)
^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^^

Report fields are used to filter all data in a pivot table. They are stored in
a `IXLPivotTable.ReportFilters` collection. Although they also use
`IXLPivotField` interface, many properties don't do anything.

Pivot Styles
------------

Pivot table can be stylized. The styling is a made out of a collection of
tuples `area-style`. Each cell of a pivot table is is evaluated against a list
of conditions and if cell satisfies all conditions, the style is applied to
the cell (multiple styles can apply and be composed). Conditions are varied,
e.g.

* Is cell in a column fields area?
* Does cell lie on a row of a specific field?
* Is the field collapsed?
* Does cell lie on a 3rd row of a field "Pastry"?

The conditions are dynamically evaluated and applied, e.g. when user collapses
a row in the pivot table and conditions are reevaluated and styles reapplied.

Styles are set through `IXLPivotField.StyleFormats`. The style itself is set to
the `IXLPivotStyleFormat.Style` property and conditions are set through other
properties.

A style follows its fields, items and value fields after a change of the pivot
table or a refresh of its cache. If one of them is removed, the style is
removed too. If a field moves to a different axis, its styles are also removed.

Basic usage
============

Classic pivot table
-------------------

In order to create a pivot tables, you have to 

* Create a range (or a table) with data. Each column must have a text value
  that is used as a field name and values.
* Add pivot table to the worksheet. Make sure there is enough space and don't
  overwrite data in the original range. A common practice is to to place the
  pivot table to a new worksheet, like Excel does.
* Add a label field to the pivot table row/column axis. The name of the field
  must be present in the pivot cache.
* Add a value field to summarize the data and specify the summary formula that
  will calculate the displayed value. The default method is a *sum*, but it's
  explicitely set in the sample for clarity.
* Set labels, styles ect.

.. code-block:: csharp

   using var wb = new XLWorkbook();            
   var ws = wb.AddWorksheet();
   var range = ws.FirstCell().InsertData(new object[]
   {
       ("Event", "Pastry", "Sold", "Cost"),
       ("Charity", "Pie", 14, 60),
       ("Sampling", "Cake", 8, 80),
       ("Charity", "Cake", 7, 75),
       ("Charity", "Pie", 8, 38),
   });
   
   var pivotTable = ws.PivotTables.Add("pvt", ws.Cell(7, 1), range);
   pivotTable.RowLabels.Add("Event");
   pivotTable.ColumnLabels.Add("Pastry");
   pivotTable.Values.Add("Sold").SetSummaryFormula(XLPivotSummary.Sum);
   pivotTable.SetShowGrandTotalsColumns(false);
   
   wb.SaveAs("pastry.xlsx");

            
.. image:: img/pivot-table-demo-row-and-column-fields.png 
   :alt: An output of the sample, with a data and pivot table.

Labels only on one axis
-----------------------

It's not necessary to set fields on both row and column axis. It's enough to
specify fields only on one axis and values fields. In such case, the columns
will be the calculation of the value fields. Excel displays it as a *Σ Values*
artificial field (see the screenshot).

.. code-block:: csharp

   using var wb = new XLWorkbook();   
   var ws = wb.AddWorksheet();
   var range = ws.FirstCell().InsertData(new object[]
   {
       ("Event", "Pastry", "Sold", "Cost"),
       ("Charity", "Pie", 14, 60),
       ("Sampling", "Cake", 8, 80),
       ("Charity", "Cake", 7, 75),
       ("Charity", "Pie", 8, 38),
   });
   
   var pivotTable = ws.PivotTables.Add("pvt", ws.Cell(7, 1), range);
   pivotTable.RowLabels.Add("Event");
   pivotTable.RowLabels.Add("Pastry");
   pivotTable.Values.Add("Sold").SetSummaryFormula(XLPivotSummary.Sum);
   pivotTable.Values.Add("Cost").SetSummaryFormula(XLPivotSummary.Sum);
   pivotTable.SetShowGrandTotalsColumns(false);
   
   wb.SaveAs("pastry.xlsx");

.. image:: img/pivot-table-demo-only-row-and-value-fields.png   
   :alt: An output of the sample, with a data and pivot table, highlighting the columns fields.

Pivot Table Cache
==================

Pivot cache is a cache of data from a worksheet that are used to display the
pivot table. Each column from the source range is represented by a field in the
pivot cache.

Refresh
-------

Data in the pivot cache are not updated automatically, when the data in
a worksheet change. In order to update the data from the source, they must be
refreshed. The refresh updates the definition of the pivot table. E.g.

* If a field was removed, it is also removed from the pivot table.
* Values across row/column axis can change.

The cells of the pivot table change only when Excel opens the file. See `Cells of a pivot table`_.

Refresh data from the source through `IXLPivotCache.Refresh()` method.

A refresh removes the filters of the fields. A field with a slicer keeps its filter:

* A selected value stays selected.
* A new value is not selected. It is selected if the slicer selected all values, or if the field
  includes new items in its filter.
* If the source has none of the selected values, the slicer selects all values.

A field with a timeline keeps its date filter. A new pivot cache for the pivot table has the same
result. If only one pivot table of a slicer gets a new pivot cache, a save removes this pivot table
from the slicer. If the pivot cache no longer has the field, a save removes the slicer.

If you change the filter of a pivot table, a save also changes the selection of its slicer. The other
pivot tables of the slicer keep their filter until the next refresh, so change them too.

A pivot cache has no type for a time. It has the time 14:30 as the date 1899-12-30T14:30, as in Excel.
`SelectedValues` gets the date that a cell shows for the same number, 1899-12-31T14:30.
`AddSelectedValue` accepts the time and both dates. If the field does not have the value, the method
throws an `ArgumentException`.

A negative duration is a date before 1899-12-30, for example 1899-12-29T18:00 for -06:00.
`SelectedValues` gets this date. The numbers from 60 to 61 mean the day 1900-02-29, which `DateTime`
does not have. For such a value, use `GetUnifiedNumber()`.

A file of an old ClosedXML version can have dates before 1900-03-01 that are one day too late. The load
does not correct them. A refresh gets the correct dates from the source, so a filter on such a date can
go or select the wrong date.

If the source is a table, the pivot cache contains the header and the data of the table, but not
the totals row. If the source cells move, the pivot cache uses the new place. If the source sheet or
the source table gets a new name, the pivot cache uses the new name. If a delete removes the whole
source, the pivot cache keeps the old area. A delete of many rows or columns with one call, such as
`Rows(1, 4).Delete()`, has the same result as one delete of the full range.

A copy of a pivot table in another workbook has its own copy of the pivot cache. A refresh of the
copied cache looks for the source in the workbook of the copy, not in the original workbook.

.. image:: img/pivot-table-ribbon-refresh-button.png 

If you need to refresh all pivot tables, iterate over the individual caches
from `XLWorkbook.PivotCaches` and call `IXLPivotCache.Refresh()`
individually.

Cells of a pivot table
----------------------

Only Excel writes the values of a pivot table to the cells of the sheet. A load and a save keep the cells. They have the
values of the last refresh in Excel, also after a change of the pivot table or of its cache. Excel refreshes the pivot
tables when it opens a file of ClosedXML.

These operations clear the cells of the area that the file has for the pivot table:

* a delete of the pivot table,
* a new ``IXLPivotTable.TargetCell``, or a change of the report filters that moves the pivot table,
* a copy of the sheet, for the cells of the copy.

The cells of the report filters above the area stay. The area follows an insert or a delete of rows and columns. The new
cells of an insert are not a part of it. So a value below the pivot table stays.
Excel does not allow an insert of rows or columns in a pivot table. ClosedXML allows it, and the last cells of the
pivot table then move out of its area. A refresh in Excel does not clear these cells.

A new pivot table has no values until Excel opens the file.

Changes of a pivot table
------------------------

If you remove a label, a filter or a value, the other uses of the same field stay the same. The
items of the removed field stay, but lose their hidden and collapsed state. The field gets the
automatic subtotal back and loses its other subtotal functions.

Excel can't open a file that has the *Values* field on an axis with fewer than two values. Thus
ClosedXML removes the *Values* field from its axis when fewer than two values remain in
`IXLPivotTable.Values`. When you add a second value, ClosedXML adds the *Values* field to the column
labels again.

A pivot table with two or more values needs the *Values* field on an axis. If you remove the field from
its axis, ClosedXML adds it to the column labels. To move the field, add it to the row labels.

If an insert or a delete of rows or columns moves all cells of a pivot table, the pivot table also
moves. Its conditional formats move with it. If the change moves only a part of the pivot table, the
pivot table and its conditional formats stay at their place.

A delete of rows that starts above the pivot table can also include its first rows. The pivot table then
moves up by the number of deleted rows above it and keeps its size. A delete of columns does the same.

A pivot table does not move if its new area is on top of a different pivot table of the sheet. The filters
are a part of the area. If two pivot tables would move on top of each other, both stay at their place. The
order of the pivot tables has no effect. ClosedXML knows only the sizes that a file has. A new pivot table
has the size of one cell until Excel refreshes it.

The conditional formats also move with the pivot table after these changes:

* a new value of ``IXLPivotTable.TargetCell``
* an add or a removal of a filter, or a change of the layout of the filters
* a refresh or a new pivot cache that removes the field of a filter

The formulas of these conditional formats follow the move:

* A reference to cells of the pivot table moves with it.
* A relative reference to other cells keeps its distance to the cell of the formula.
* An absolute reference to other cells changes only if an insert or a delete moves these cells.

Field names
-----------

Names of fields in a pivot cache can be retrieved from `IXLPivotCache.FieldNames`
property. Every field name is unique string and field names are case-insensitive.

Field names are taken from top row of the source range. If value isn't
a string, it is converted to a string and used as a field name (e.g. number 12
will bu turned into a string *12*).

If the source range contains potentially duplicate field names, the field names
will be different in the pivot cache than in the range. That will be achieved
by adding a number at the end of a field name, e.g. if there are two columns
with name *Cost*, the pivot cache will contain field *Cost* and field *Cost2*.

.. image:: img/pivot-table-cache-field-names-unique.png
   :alt: A pivot table with adjusted field names.

Options
-------

`IXLPivotCache` can set options that affect what should Excel do with pivot cache.

* `IXLPivotCache.SaveSourceData` - Should pivot cache be saved to the file?
  Saving data will cause file to be larger, but it will load faster. Also,
  the source of data might be an external workbook that might not be available
  in the future. Default is *true*.
* `IXLPivotCache.RefreshDataOnOpen` - Should Excel refresh pivot caches and
  tables when it opens the workbook? Default is *false*, though Excel refreshes
  them anyway, because ClosedXML doesn't save content of a pivot table properly
  at the moment.
* `IXLPivotCache.ItemsToRetainPerField` - This option influences, whether
  field values should be shown in various filters of pivot tables, even after
  they were deleted from the source range and the pivot cache was refreshed.
  Example: Pivot table is updated with pastry sales each month. In some months,
  there won't be any sales of strudel. Should strudel still be displayed in
  variosu filters as an option, even though it is not in the sales data? If
  the option is set to `XLItemsToRetain.None`, it won't be an option in
  filters, because the `ItemsToRetainPerField` option says no to retain
  deleted items.

Options can be set through sheet *Data* of pivot table properties dialog.

.. image:: img/pivot-table-cache-options.png
   :alt: A pivot options with properites