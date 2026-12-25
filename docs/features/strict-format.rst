*************
Strict format
*************

Excel can save a workbook in two forms of the ``.xlsx`` format:

* **Excel Workbook** - the transitional format. Most files have it.
* **Strict Open XML Spreadsheet** - the strict format. It has different XML
  namespaces and some different values, for example ISO 8601 dates in cells.

ClosedXML loads both formats. A load does not change the file.

A save always writes the transitional format, also if the workbook comes from a
strict file. A save to the same file replaces the strict file with a
transitional file. Excel can save that file in the strict format again.

.. code-block:: csharp

   using var wb = new XLWorkbook("Strict.xlsx");
   wb.Worksheet(1).Cell("A1").Value = "Hello";

   // The file is in the transitional format.
   wb.SaveAs("Transitional.xlsx");

A strict file can store a date, a time or a duration as ISO 8601 text. A date
keeps its day. A time or a duration becomes a ``TimeSpan`` if the number format
of the cell shows a time. A date before the first day of the date system
becomes a text.

The load of a strict file makes a transitional copy of the file in memory.
