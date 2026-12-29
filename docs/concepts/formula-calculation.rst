*******************
Formula calculation
*******************

Each cell in a sheet contains a value. For most cells, the value is
``Blank.Value``. Sheet can also contain formulas that determine values of
other cells during recalculation.

Formula can modify one of more cells, normal formula are only for one cell,
array or data table formula can change many cells.

Please do read the `Excel Recalculation <https://learn.microsoft.com/en-us/office/client-developer/excel/excel-recalculation>`_
artible by Microsoft that describes the fundamentals.

Cell values
===========

``IXLCell`` provides two properties that give access to value of a cell:
``IXLCell.Value`` and ``IXLCell.CachedValue``.

There is an important difference between them:

* ``IXLCell.Value`` will check if cell contains a dirty formula and if it
  does, **the cell value is recalculated** before the value is returned.
  The getter always returns up-to-date value.
* ``IXLCell.CachedValue`` returns a value of a cell, even if the value is
  stale.

Using the ``IXLCell.Value`` thus carries a performance impact and if possible, the
``IXLCell.CachedValue`` should be used instead.

In order to acheve a performant code while working with formulas

* Use ``IXLCell.InsertData`` to insert data. It marks all formulas dependent
  on the inserted cells as dirty.
* Use ``IXLCell.Value`` setter for setting a single cell value. Setting a
  single value also triggers dirty marking (among other things), but only
  for the single cell. It is better to use ``IXLCell.InsertData`` for larger
  amount of data.
* Use ``IXLCell.CachedValue`` getter to retrieve a value of a cell.
* Use ``SaveOptions.EvaluateFormulasBeforeSaving`` to recalculate dirty
  formulas before saving the data to a file.
* Use ``IXLWorkbook.RecalculateAllFormulas()`` or
  ``IXLWorksheet.RecalculateAllFormulas()`` to update formulas. Note that this
  recalculates all formulas, not just non-dirty ones.
* Use ``IXLWorkbook.RecalculateDirtyFormulas()`` to recalculate only the dirty
  formulas, e.g. after a change of a few cells. The overload with a collection
  of failed cells doesn't stop at a cell that fails.

Dirty tracking
==============

Each formula can be dirty or non-dirty. Formula is dirty, if the value is
calculated last time might no longer be accurate. That can happen for several
reasons:

* Another cell the formula depends on changed value (e.g. ``=A1+2`` and ``A1``
  changed value from ``1`` to ``2``).
* Worksheet has been added or removed and thus some values might be available
  or are no longer available (e.g. ``=Test!A1``, but sheet ``Test`` didn't
  exist previously and was just added).
* A defined name that the formula uses was added, removed or renamed, or its
  formula changed.

Whether a formula is dirty can be checked through ``IXLCell.NeedsRecalculation``
property. Cells without formulas are never dirty.

Use ``IXLCell.InvalidateFormula()`` to mark the formula as dirty.

Some changes don't set a value of a cell, so they don't mark a formula as
dirty. Examples are a hide of a row for ``SUBTOTAL(109, ...)`` or for
``AGGREGATE`` with the options 1, 3, 5 and 7, and a new time for ``NOW()``. Use ``IXLWorkbook.MarkDependentsDirty(range)`` to mark the
formulas that read the range as dirty:

.. code-block:: csharp

   ws.Row(2).Hide();
   wb.MarkDependentsDirty(ws.Row(2));
   wb.RecalculateDirtyFormulas();

A change of an autofilter marks each formula with ``SUBTOTAL`` or ``AGGREGATE`` as dirty. It also
marks a formula if only a calculation can find its cells, e.g. a formula with
``INDIRECT`` or ``OFFSET``.

The mark doesn't go past a formula that is already dirty. After
``IXLCell.InvalidateFormula()``, call ``MarkDependentsDirty(cell.AsRange())``
so that the formulas that read the cell become dirty too.

A loaded formula keeps the value of the file until a change of a cell that the
formula reads. A formula that a change of an autofilter, a table or a defined
name marks keeps the value only until this change. A save to a file with a new name marks each formula with ``INDIRECT`` or
``CELL``. If the workbook has such a formula, it also marks each formula with ``OFFSET``. The first read of a formula
value after the first change parses all formulas of the workbook one time to find
the dependencies. A load, a change and a save without evaluation don't need this
step. A sort by a column with formulas and an autofilter with a condition for such a
column read the values, so they need it.

A formula with a structured reference, e.g. ``SUM(Table1[Value])``, depends on the
cells of the reference. It becomes dirty when one of these cells changes. It also
becomes dirty when the table changes. Examples are a resize, an add or a remove of
the table and a change of a header cell.

A new name of the table changes the text of the formula, but the formula keeps its
result. These formulas become dirty:

* A formula that already used the new name, e.g. with the result ``#REF!``.
* A formula with ``INDIRECT`` or ``FORMULATEXT``.
* A formula that uses the table, if the workbook has a ``CalculationNameFilter``.

A change of a defined name marks each formula that uses the name as dirty, also
through a different name. The formula then depends on the cells of the new
reference:

.. code-block:: csharp

   ws.Cell("A1").FormulaA1 = "Cost+1";
   var missing = ws.Cell("A1").Value; // #NAME?
   var name = wb.DefinedNames.Add("Cost", "Sheet1!$B$1");
   var first = ws.Cell("A1").Value;   // B1+1
   name.RefersTo = "Sheet1!$B$2";
   var second = ws.Cell("A1").Value;  // B2+1

A new text in ``IXLDefinedName.Name`` changes the text of each formula that uses the
name, e.g. ``Cost+1`` to ``Price+1``. A name in a text does not change, e.g. in
``INDIRECT("Cost")``.

A sheet-scoped name hides the workbook-scoped name with the same text in its
sheet. So a change of a sheet-scoped name marks only the formulas that look for
the name in this sheet.

A change of a table or a defined name also marks a formula if only a calculation
can find its cells, e.g. a formula with ``INDIRECT``. The change itself only
stores the name. The next read of a formula value finds the formulas.

Transitive nature
-----------------

ClosedXML holds information about what areas formula depends on in a
`r-tree <https://en.wikipedia.org/wiki/R-tree>`_ (e.g. ``=SUM(A1:D4) + C7``
depends on ``A1:D4`` and ``C7:C7``). When an area of a sheet changes (e.g.
``B2`` is now ``7`` instead of ``5``), the r-tree finds all overlapping
areas that formulas depends on (e.g. ``A1:D4`` intersects with ``B2``) and
marks all those formulas as dirty.

This process continues, because cell of the formula is now also dirty and that
can affect other formulas.

Loaded formulas
---------------

When a formula is loaded and the cell also contains a value, the formula is not
marked as dirty on load. That is done under assumption that file contains the
truth about what value of a cell should be.

If a cell contains a formula, but not a value, the formula is marked as a dirty
during load.

Time of the calculation
=======================

``TODAY`` and ``NOW`` return the local time of the clock of the workbook. The
conversion of a date text without a year (e.g. ``"5-Jul"``) uses the year of
this time, and so does the century of a two-digit year (e.g. ``"Mar-35"``).
The default clock is ``TimeProvider.System``. Set ``LoadOptions.TimeProvider``
to use a fixed time or the time zone of a user:

.. code-block:: csharp

   var options = new LoadOptions { TimeProvider = userClock };
   using var wb = new XLWorkbook(options);

``TimeProvider.GetLocalNow()`` gives the local time in the
``TimeProvider.LocalTimeZone``. A change of the time doesn't mark a formula as
dirty. Call ``RecalculateAllFormulas()`` to calculate the formulas again.
A conversion outside of a formula (e.g. ``XLCellValue.TryConvert``) uses the
system clock.

Calculation chain
=================

Calculation chain contains all formula cells. The cells in the chain are in
the order in which they were evalualted during last formula calculation. Cell
should be in order of dependencies (e.g. if ``A2`` depends on ``A1``, ``A1``
should be positioned before the ``A2`` in the chain).

.. image:: img/calc-chain-formulas.png 
  :alt: Formulas in a sheet with precedent arrows

The "correct" order of the chain from the image might be any of following:

* B1, C1, D1, B4, C4
* B1, B4, C1, C4, D1
* B1, C1, B4, C4, D1
* B1, C1, B4, D1, C4 
* ...

The chain does't have to have correct order, it has the correct order during
last calculation (or any order, if no calculation was yet done). In the
beginning, the chain could look like this: D1, C1, B1, B4, C4.

When calc engine calculates formulas, it goes through the chain and tries to
evaluate each formula. If the formula depends on a cell that is dirty, it
stops evaluation of the current formula and moves the supporting formula before
the current one and start to evaluate the new current formula.

This way, chain should end up with a correct order.

.. note::
   The order of cells changes most during the first calculation and far less in
   subsequent calculations. That is the reason why first calculation is
   generally the slowest.

Cyclic dependencies
-------------------

Calc engine will throw an ``InvalidOperationException``, when it encounteres a
cycle in a calculation chain.

Blocked names
=============

A workbook from an unknown source can have defined names with formulas that
the application doesn't trust, or tables that it doesn't support. Set
``LoadOptions.CalculationNameFilter`` to block defined names and tables. The
function gets the sheet name of a sheet-scoped name, or ``null`` for a
workbook-scoped name, a table or a name that the workbook doesn't have, and the
name. It returns ``false`` to block the name:

.. code-block:: csharp

   var trusted = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Rate" };
   var options = new LoadOptions
   {
       CalculationNameFilter = (sheetName, name) => sheetName is null && trusted.Contains(name)
   };
   using var wb = new XLWorkbook(stream, options);

The function gets the stored name of a defined name or a table. For a name that
the workbook doesn't have, it gets the text of the formula, so compare names
without case (``StringComparer.OrdinalIgnoreCase`` above). A name of a different
workbook, e.g. ``[1]Sheet1!Rate``, is also a name that the workbook doesn't have.
If the workbook has no name or table with the text of a function, the text is the
function, e.g. ``Rate`` in ``Rate*2``. The filter does not get the name of a function.

A formula that uses a blocked name throws an ``InvalidOperationException``,
also through ``INDIRECT`` or a structured reference.
``RecalculateAllFormulas(failed)`` adds the cell to the failed cells. The
calculation doesn't read the formula of a blocked name. A sheet-scoped name
hides the workbook-scoped name with the same name on its sheet, also when the
function blocks the sheet-scoped name.

Records of a recalculation
==========================

The result of some operations depends on the locale of the application that
calculates the formula, e.g. ``="1.5"*2`` or ``=TEXT(A1,"0.0")``. For some
other operations, ClosedXML can give another result than Excel. Use the
overload with records to find the formula cells that use such an operation:

.. code-block:: csharp

   var failed = new List<IXLCell>();
   var records = new List<XLCalculationRecord>();
   wb.RecalculateAllFormulas(failed, records);
   foreach (var (cell, kind) in records)
       Console.WriteLine($"{cell.Address}: {kind}");

``XLCalculationRecordKind.LocaleOperation`` marks these operations:

* A conversion of a text with a digit to a number or a date.
* A conversion of a number or a logical value to a text.
* A text read as a logical value.
* A criterion with the name of a logical or an error value in English or German.
* A text criterion on a logical or an error value.
* An order comparison of two texts.
* An equality of two texts that both have ``i``, ``I``, ``ı`` or ``İ``.
* An equality of two texts that both have a different form of these letters,
  e.g. ``í``, ``ﬁ`` or ``ⅳ``. This applies to the operators ``=`` and ``<>``,
  ``XMATCH``, ``XLOOKUP``, a criterion without a wildcard and the labels of the
  database functions.
* An equality of a text with ``æ``, ``œ``, ``þ`` or ``å`` and a text with
  ``ae``, ``oe``, ``th`` or ``aa``. This applies to the same operators and
  functions. The letters can have an accent, e.g. ``ǽ`` and ``aé``.
* ``UNIQUE``, ``GROUPBY`` and ``PIVOTBY`` of a text with one of the characters in the last three points.
* ``TEXT``, ``FIXED``, ``DOLLAR`` and ``USDOLLAR`` of a number.
* ``TEXT`` of a text or a logical value, if the format has a letter, a separator, a space or an
  apostrophe, e.g. ``[Red]@``.
* ``NUMBERVALUE`` without the third argument, if the text has no letter, e.g.
  ``,,``.
* ``ARRAYTOTEXT`` of an array with more than one item.
* ``FORMULATEXT`` of a cell with a formula.
* ``SEARCH``, if both texts have ``i``, ``I``, ``ı`` or ``İ``.
* A text of ``GROUPBY`` and ``PIVOTBY`` for a total or for a generated header.
* ``ASC``, ``DBCS`` and ``JIS``.
* ``CELL("format")`` of a cell with the number format 14 or 22, which have the short date of the region. The result for
  a number format with a text, e.g. ``"CHF" 0.00``, also depends on the culture.
* ``UPPER``, ``LOWER`` and ``PROPER`` of a text with ``i``, ``I``, ``ı`` or
  ``İ``.

``XLCalculationRecordKind.EngineDifference`` marks these texts and arguments:

* A pattern or a replacement of ``REGEXTEST``, ``REGEXEXTRACT`` or
  ``REGEXREPLACE`` with an item that .NET does not have. This also applies to
  a pattern of ``XLOOKUP`` or ``XMATCH`` with the match mode ``3``.
* A pattern of one of these functions that is too long after the change to a
  pattern of .NET.
* A text whose search with one of these functions needs too much time.
* A criterion of a database function longer than 255 characters, e.g. of ``DSUM``.
* A criterion of a database function that is a formula below an unknown or empty label.
* A wildcard pattern of ``XLOOKUP`` or ``XMATCH`` longer than 255 characters.
* A criterion of a database function with a ``~`` at the end and without a comparison such as ``=`` or ``<>``.
* ``PIVOTBY`` with column fields and headers, but without values. Excel does not end this calculation.
* A lambda of ``GROUPBY`` or ``PIVOTBY`` that returns a range, e.g. ``LAMBDA(x,A1:B2)``.
* One function of ``GROUPBY`` or ``PIVOTBY`` with a text next to it, e.g. ``HSTACK(SUM,"Sum")``, for several columns with values. If
  the result has several groups of rows, or a group and a total, some results are missing in Excel.

A cell gets at most one record of each kind. The records don't change the
values. ``RecalculateDirtyFormulas(failed, records)`` gives the records of the
dirty formulas that it calculates. The other overloads don't collect records.

Texts of numbers
================

The conversion of a number to a text keeps at most 15 significant digits, e.g.
``=0.1+0.2&""`` gives ``0.3``. The text has no exponent if it has 20 characters
or less. This applies to ``&`` and to each text argument of a function, e.g.
``CONCAT`` or ``LEN``.

The minus sign in the result of a formula is a hyphen in each culture. Some
cultures of .NET have a different sign, e.g. ``sv-SE``. The methods
``XLCellValue.ToString`` and ``IXLCell.GetFormattedString`` use the sign of the
culture.

Hidden rows in SUBTOTAL and AGGREGATE
=====================================

``SUBTOTAL`` ignores the rows that a filter hides, for each function number. The
function numbers 101 to 111 also ignore the other hidden rows. The sheet doesn't
know who hid a row. So each hidden row in the data range of an autofilter with a
condition is a row that the filter hides.

``AGGREGATE`` ignores all hidden rows with the options 1, 3, 5 and 7. With the
other options, it uses each hidden row, also a row that a filter hides. With the
options 0 to 3, it ignores the cells with a formula that has ``SUBTOTAL`` or
``AGGREGATE``.

1904 date system
================

If ``IXLWorkbook.Use1904DateSystem`` is ``true``, the calculation uses the serial
dates of the 1904 date system. The serial date of 1904-01-01 is ``0``, and each
serial date is 1462 less than in the 1900 date system, e.g. ``=DATE(2020,1,1)``
gives ``42369`` and not ``43831``. A date before 1904-01-01 has a negative serial
date.

A cell with a ``DateTime`` value has the same date in each date system. A formula
that reads the cell and the saved file get the serial date of the date system:

.. code-block:: csharp

   using var wb = new XLWorkbook { Use1904DateSystem = true };
   var ws = wb.AddWorksheet();
   ws.Cell("A1").Value = new DateTime(2020, 1, 1);
   ws.Cell("A2").FormulaA1 = "A1+1";

   var number = ws.Cell("A2").GetDouble();           // 42370
   var date = ws.Cell("A2").GetValue<DateTime>();    // 2020-01-02
   var text = ws.Evaluate("TEXT(A1,\"yyyy-mm-dd\")"); // 2020-01-01 in English

These rules apply to the other values:

* A number is a serial date of the date system of the workbook. This applies to
  the result of a formula and to a number that code sets. The save writes the
  number without a change. If the cell has a date format, a load of the file
  gives a ``DateTime``.
* ``IXLCell.GetValue<DateTime>()`` converts such a number with the date system of
  the workbook.
* ``IXLCell.GetFormattedString()`` formats the number of the date system of the
  workbook, as ``TEXT`` does. This also applies to a ``DateTime`` value. A date
  before 1904-01-01 has a text with a minus sign, e.g. ``-1904-01-02`` for
  1903-12-31.
* An ``XLCellValue`` doesn't know its workbook. So ``GetUnifiedNumber()`` and
  ``IXLCell.GetValue<double>()`` of a ``DateTime`` value give the serial date of
  the 1900 date system.
* A ``TimeSpan`` value has the same number in each date system.
* The date criteria of a data validation, a filter and a sort use the date system
  of the workbook.
* ``XLWorkbook.EvaluateExpr`` has no workbook, so it uses the 1900 date system.

The change of ``Use1904DateSystem`` marks all formulas as dirty. It doesn't change
numbers, defined names and data validations. A copy of a sheet to a workbook with
the other date system also keeps the numbers. In both cases, a cell with a
``DateTime`` value keeps its date.

The functions have these rules in the 1904 date system. They agree with recorded
results of Excel, except for ``DATE``, ``WORKDAY``, ``WORKDAY.INTL`` and
``COUPPCD``. For a date before 1904-01-01 in these functions, there is no recorded
result. ``EDATE``, ``EOMONTH`` and ``YEARFRAC`` have no recorded result for a
negative serial date and for a text without a date.

* A text with a date before 1904-01-01 is not a date, e.g.
  ``=DATEVALUE("1903-12-31")`` gives ``#VALUE!``.
* ``DATE``, ``WORKDAY`` and ``WORKDAY.INTL`` don't give a date before 1904-01-01.
  ``=DATE(1903,12,31)`` gives ``#NUM!``.
* ``EDATE``, ``EOMONTH`` and ``COUPPCD`` give a negative serial date for a date
  before 1904-01-01, e.g. ``=EOMONTH(DATE(1904,1,1),-1)`` gives ``-1``. The lowest
  result is ``-1462``. An earlier date is ``#NUM!``.
* ``EDATE``, ``EOMONTH`` and ``YEARFRAC`` also accept these negative serial dates.
  The other date functions, e.g. ``YEAR`` and ``WORKDAY``, the functions for
  securities, e.g. ``COUPPCD``, ``AMORLINC`` and ``AMORDEGRC`` give ``#NUM!``.
  ``XIRR`` and ``XNPV`` give ``#VALUE!``.
* ``YEARFRAC``, ``AMORLINC``, ``AMORDEGRC`` and most functions for securities add one
  day to each date before they count the days. The ends of the months and
  February 29 are then at a different place. For example, ``=DISC(35795,36890,97,100,0)``
  counts the days from 2002-01-02 to 2005-01-01. ``ACCRINT``, ``COUPNUM``, ``TBILLEQ``,
  ``TBILLPRICE`` and ``TBILLYIELD`` do not add the day.
* ``TEXT`` formats a negative serial date with a minus sign, e.g.
  ``=TEXT(-1,"yyyy-mm-dd")`` gives ``-1904-01-02`` in English. The letters of the
  number format depend on the language of the culture.
* ``EDATE``, ``EOMONTH`` and ``YEARFRAC`` use the date that is 1462 days before the
  date of a text, e.g. ``=EDATE("2024-03-15",0)`` gives the serial date of
  2020-03-14. Use ``DATE`` or ``DATEVALUE`` to get the correct date. A text without
  a date has its number, e.g. ``"43904"``.

Wrong number of arguments
=========================

Excel doesn't accept a formula that calls a function with too few or too many
arguments, e.g. ``=YEAR()`` or ``=NOW(1)``. A file from another application can
still contain such a formula. By default, the parse of the formula throws an
``ExpressionParseException``, so the cell isn't calculated. A read of a formula
value that starts a recalculation throws too.
``RecalculateAllFormulas(failed)`` adds the cell to the failed cells.

Set ``LoadOptions.WrongArgumentCountAsErrorValue`` to ``true`` to calculate
such a formula as ``#VALUE!``. LibreOffice writes ``#VALUE!`` to an xlsx file
for a formula that it refuses for this reason:

.. code-block:: csharp

   using var wb = new XLWorkbook(stream, new LoadOptions { WrongArgumentCountAsErrorValue = true });
   wb.Evaluate("YEAR()");            // #VALUE!
   wb.Evaluate("IFERROR(NOW(1),0)"); // #VALUE!

The whole formula is ``#VALUE!``, so a function in the formula, e.g.
``IFERROR``, doesn't change the result. A formula in another cell that reads
the cell gets ``#VALUE!``. The numbers of arguments are the numbers of Excel.
LibreOffice accepts some calls that Excel refuses, e.g. ``ROUND(1)``. A syntax
error is a parse error with each option value. A call of a function that
ClosedXML doesn't know is ``#NAME?`` with each option value, if the formula has
no wrong number of arguments.
