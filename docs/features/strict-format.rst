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

A strict file can store a date, a time or a duration as ISO 8601 text:

* A time or a duration without a date becomes a ``TimeSpan``.
* A value with a date becomes a ``DateTime``. If the number format of the cell
  shows a time but no day, month name or year, it becomes a ``TimeSpan``.
* A time on the date 1899-12-30 becomes a ``TimeSpan`` with that time.
* A different date before the first day of the date system becomes a text. The
  first day of the 1904 date system is 1904-01-01.
* A value that is not a date, a time, a duration or a number becomes a text.

A workbook has no time zone. The load ignores the ``Z`` or the offset of a
value and keeps its date and time.

The load of a strict file makes a transitional copy of the file in memory.
The limit for this copy is 2 GB. The limit for each XML part without
compression is also 2 GB.
