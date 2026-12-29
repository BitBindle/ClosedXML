########
Formulas
########

****************
Feature overview
****************

Cell of a workbook can have formulas, i.e. a recipe to calculate the output
value from other cell values, constants, operations and functions.

Excel supports five types of formulas:

* Normal - Formula calculates a single value and the result of the calculation
  is set as a value of the cell.
* Array - A range of cells are calculated at once, using a single formula.
  Array formula can be set even on a single cell, which results in a 1x1 array
  formula.
* Dynamic array - A cell has the formula. If the result is an array, the values
  spill to the cells below and to the right of the cell.
* Data table - Used for what-if analysis, uses a formula along with a set of
  values to calculates a range of values (e.g. calculate monthly payment based
  on the mortgage rate and amount financed).
* Shared - this is basically a memory optimization, where many cells reference
  the same formula.

*************
Available API
*************

Array formulas
==============

Set an array formula
--------------------

Select an area of cells to set the array formula and then set the formula
through `IXLRangeBase.FormulaArrayA1` setter.

.. code-block:: csharp
   
   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();
   ws.Cell("A1").Value = "Interest: 2yrs";
   ws.Cell("B1").Value = 1000;
   ws.Cell("C1").Value = 2000;
   ws.Cell("D1").Value = 3000;
   ws.Cell("A2").SetValue(0.02)
       .Style.NumberFormat.SetNumberFormatId((int)XLPredefinedFormat.Number.PercentInteger);
   ws.Cell("A3").SetValue(0.05)
       .Style.NumberFormat.SetNumberFormatId((int)XLPredefinedFormat.Number.PercentInteger);
   
   ws.Range("B2:D3").FormulaArrayA1 = "B1:D1*POWER(1+A2:A3, 2)";
   
   wb.SaveAs("array-formula-create.xlsx");


.. image:: img/formulas-array-formula-create.png

When a cell is a part of an array formula,

* its ``IXLCell.FormulaA1`` getter will return the array formula (no braces).
* the ``IXLCell.HasArrayFormula`` getter return ``true``
* the ``IXLCell.FormulaReference`` getter return the area of the array formula.

It's not possible to create an array formula that would intersect with a merged
range or table, or partially overlaps another array formula or a data table. Doing so will throw
``InvalidOperationException``. If new array formula completely covers existing
array formula, there isn't an exception.

An insert or a delete of cells, rows or columns that changes only a part of an array formula throws
``InvalidOperationException``. A clear of the contents or a copy of only a part of an array formula also throws it.
A copy to only a part of an array formula throws it too. The target of a copied row or column is the full row or column.

A new value or a new formula for only some cells of an array formula throws it too, for example
``IXLCell.Value``. Change all cells of the array formula with one call instead.

Some writes do not throw. They remove an array formula or a data table from all its cells:

* the data of ``InsertData``, and of ``InsertTable`` when it does not create a table,
* the data that ``AppendData`` and ``ReplaceData`` write. Their insert or delete of table rows can still throw,
* the field names, the labels and the formulas of the totals row of a table.

``Merge()`` and a transpose that moves cells of an array formula throw it too, also if the range has the
full array formula. ``Merge(false)`` does not check the array formulas.

Clear array formula
-------------------

In order to clear an array formula, set a range covering the formula to a
value. Any value will do, though it will be ``Blank.Value`` in most cases.
The range can be determined through the ``IXLCell.FormulaReference`` property
or explicitely set.

.. code-block:: csharp

   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();
   ws.Range("A1:C2").FormulaArrayA1 = "SIN(PI()/2)";
   
   // This will clear the formula.
   ws.Range(ws.Cell("A1").FormulaReference).Value = Blank.Value;
   
   wb.SaveAs("array-formula-clear.xlsx");


Dynamic array formulas
======================

Set a dynamic array formula
---------------------------

Use ``IXLCell.SetDynamicFormulaA1`` to set a dynamic array formula. The formula
calculates without implicit intersection. A formula that you set through
``IXLCell.FormulaA1`` keeps the implicit intersection.

.. code-block:: csharp

   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();
   ws.Cell("A1").InsertData(new[] { 1, 2, 3 });

   ws.Cell("C1").SetDynamicFormulaA1("A1:A3*2");
   ws.Cell("E1").FormulaA1 = "SUM(C1#)";

   var last = ws.Cell("C3").Value; // 6
   var sum = ws.Cell("E1").Value; // 12

   wb.SaveAs("dynamic-array.xlsx", new SaveOptions { EvaluateFormulasBeforeSaving = true });

The range of the values is the *spill range*. In the example, it is ``C1:C3``.

* ``IXLCell.HasDynamicFormula`` is ``true`` for the cell of the formula. The
  other cells of the spill range have no formula.
* ``IXLCell.HasArrayFormula`` is ``false`` for the cell of the formula.
* ``IXLCell.FormulaReference`` of the cell of the formula is the spill range of
  the last calculation. You can't set it.
* The operator ``#`` after a reference to the cell of the formula gives the spill
  range, e.g. ``SUM(C1#)``. After a cell with a normal formula, it gives only this cell. After the first
  cell of an array formula, it gives the range of the formula. For each other cell, the result is ``#REF!``.
* A file has functions for the operators ``#`` and ``@``. The save writes
  ``_xlfn.ANCHORARRAY(C1)`` for ``C1#``, and ``_xlfn.SINGLE(A1:A3)`` for ``@A1:A3``.
  The load puts the operator ``#`` back if the
  argument is a cell or a name, e.g. ``C1#``. A loaded formula keeps ``SINGLE``.
* The operators ``.:.``, ``.:`` and ``:.`` remove the blank rows and columns at the edges of a range,
  e.g. ``SUM(A1.:.A10)``. The operator can be between two cells, two columns or two rows. Only
  the first reference can have the name of a sheet, e.g. ``Sheet1!A1:.A10``. If you set
  ``FormulaA1`` or a defined name, ClosedXML replaces the operator with the function of the file, e.g.
  ``_xlfn._TRO_ALL(A1:A10)``. ``.:`` is ``_xlfn._TRO_LEADING`` and ``:.`` is ``_xlfn._TRO_TRAILING``. Write the
  function in ``FormulaR1C1``, a data validation and a conditional format, because ClosedXML does not replace
  the operator there.
* ``SORT``, ``SORTBY``, ``XLOOKUP`` and ``XMATCH`` use the order of texts of Excel,
  as ``IXLRange.Sort`` does. An approximate search of ``MATCH``, ``VLOOKUP``, ``HLOOKUP`` and
  ``LOOKUP`` also uses this order. See :ref:`order-of-texts`.
* ``TAKE`` and ``DROP`` of a range give a reference, e.g. ``SUM(DROP(A1:A9,1):A4)``. The other
  functions that change the shape of an array give values, e.g. ``VSTACK`` and ``CHOOSECOLS``.
* ``HSTACK``, ``VSTACK``, ``TOCOL`` and ``TOROW`` accept a reference to the cells of more than one sheet,
  e.g. ``VSTACK('Jan:Mar'!A2:C9)``.
* An array without items is ``#CALC!``, e.g. ``TAKE(A1:A3,0)``.
* The result of ``CHOOSECOLS``, ``CHOOSEROWS``, ``EXPAND``, ``HSTACK``, ``VSTACK``, ``WRAPCOLS`` and
  ``WRAPROWS`` is ``#NUM!`` if it does not fit in the sheet or has more than 16,777,216 items. The
  result of ``TOCOL`` and ``TOROW`` is ``#NUM!`` if it does not fit in one column or one row.
* The match modes ``-1`` and ``1`` of ``XLOOKUP`` and ``XMATCH`` find the next smaller and the next larger
  item. All values have one order: numbers, texts, logical values, errors and blank cells. The errors have the
  order of ``ERROR.TYPE``. So the next larger item can be a text, an error or a blank cell, e.g.
  ``XMATCH(9,{1;"a"},1)`` is ``2``.
* The match mode ``3`` of ``XLOOKUP`` and ``XMATCH`` finds the first item with a match of a regular expression,
  as ``REGEXTEST`` does. The case of the letters matters, and a match with a part of the text is enough. A
  number, a logical value and a blank cell are texts for the search. An error never matches.
* With more than one lookup value, the argument ``if_not_found`` of ``XLOOKUP`` must be one value. For a
  range or an array with more values, the result is ``#VALUE!`` for each value that the search does not find. A
  normal formula uses only the first lookup value, so the result can be the complete ``if_not_found``.
* An array that the calculation creates can have at most 67,108,864 items. This is the number of cells in
  64 full columns. A formula that needs a larger array gives ``#NUM!``, e.g. ``SUM(1:1048576*2)`` or
  ``MDETERM(1:1048576)``. The limit also applies to the array that ``IXLWorksheet.EvaluateFormula``
  returns. Without this limit, one formula needs hundreds of gigabytes of memory.
* A binary search of ``XLOOKUP`` or ``XMATCH`` can find the nearest item more than one
  time in the array. It then gives the first or the last of these items. The
  linear search always gives the first one in its direction.
* An exact match of ``XLOOKUP`` and ``XMATCH``, ``UNIQUE``, the operator ``=`` and a criterion
  of ``COUNTIF`` without a wildcard have the same equality. For example, ``ß`` is equal to ``ss``.
  In a Turkish or an Azerbaijani culture, a criterion also finds ``I`` with ``i``, but the operator
  ``=`` does not. There, ``SEARCH`` does not find ``I`` with ``i``.
  An exact match of ``MATCH``, ``VLOOKUP`` and ``HLOOKUP`` compares the characters without case.

Spill range
-----------

The value of the formula cell is ``#SPILL!`` (``XLError.Spill``), and the other
cells stay as they are, in these cases:

* A different cell of the spill range has a value or a formula.
* A cell of the spill range is in a merged range, in a table or in the spill range
  of a different formula.
* The spill range doesn't fit in the sheet.
* The result has more than 16,777,216 cells. This is the number of cells in 16
  full columns.

These rules apply to the spill range:

* The cells of the spill range keep the values. A read of
  ``IXLCell.Value`` calculates the formula first, if it is necessary. This is also
  the case for a blank cell, because a dynamic array formula can put a value in it.
* ``CellsUsed``, ``RangeUsed``, ``IXLCell.IsEmpty``, ``IXLCell.CachedValue``,
  ``IXLCell.NeedsRecalculation`` and a copy do not calculate. A filter, a new table and a
  new pivot table also do not. A sort calculates only if a cell that it compares has a
  formula that needs it. Call
  ``IXLWorkbook.RecalculateAllFormulas`` first, if the spill cells must be in their
  result.
* A change of a cell in the spill range, except the cell of the formula, removes
  all values of the spill. The next calculation gives ``#SPILL!`` if the cell is
  not blank. If the cell is blank, the formula spills again.
* An insert, a delete or a sort of cells also removes the values. The formula moves
  with its cell, and the next calculation spills from the new cell. So an insert
  in a spill range does not split it.
* A copy of the formula cell has its own spill range. A copy of the other cells has
  only the values.

Recalculation order
-------------------

The size of a spill range is known only after the calculation of the formula. If
the size changes, the engine marks the formulas that use a cell of the old or the
new spill range as dirty. It then calculates the dirty formulas again in the same
recalculation.

A formula that uses a cell of its own spill range is part of a cycle. A formula is
also part of a cycle if its spill range never stops changing. In both cases, the
calculation throws an ``InvalidOperationException``.
``IXLWorkbook.RecalculateAllFormulas(ICollection<IXLCell>)`` adds the cell to the
failed cells instead.

Dynamic array formulas in a file
--------------------------------

A dynamic array formula in a file is an array formula with a property in the
metadata part of the workbook. The load reads this property and the save writes it.

The save writes ``#SPILL!`` and ``#CALC!`` as ``#VALUE!``, as Excel does. So a load
marks a dynamic array formula with the value ``#VALUE!`` as dirty, and the next
calculation finds the correct error.

If ``#VALUE!`` is the correct result, the calculation also replaces it. If the
calculation doesn't have a function of the formula, the new value is an error of
the calculation, e.g. ``#NAME?``.

Last addition or subtraction
============================

The last operation of a formula can be an addition or a subtraction. If its result is almost zero, the formula gives
``0``, as in Excel. For example, ``0.1+0.2-0.3`` gives ``0`` and not ``5.55E-17``. The limit is a difference of less
than 8 units in the last place of the left operand.

An operation in braces or in a function does not use this rule, e.g. ``(0.1+0.2-0.3)`` and ``ABS(0.1+0.2-0.3)``. A
lambda that the formula calls directly is an exception: ``LAMBDA(a,b,a-b)(0.1+0.2,0.3)`` gives ``0``.

``SUM``, ``AVERAGE``, ``AVERAGEA``, ``SUBTOTAL`` and ``AGGREGATE`` use the same rule for the last number that they add.
They add the numbers in the order of the arguments, and the cells of a range row by row. For example,
``SUM(0.1,0.2,-0.3)`` gives ``0``. ``PERCENTOF`` divides two results of ``SUM``. The other functions, for example
``SUMIF``, ``DSUM`` and ``SUMPRODUCT``, do not use it.

Last digit of a result
======================

Excel for Windows rounds the result of each operation two times, at first to 64 bits and then to 53 bits. The operators ``+``,
``-``, ``*`` and ``/``, and functions such as ``SUM``, ``AVERAGE``, ``PRODUCT`` and ``SUMPRODUCT``, do the same. In rare
cases the last digit is not the nearest one. For example, ``0.00995*8786.7`` is ``87.42766500000002`` and not ``87.427665``.

Powers and very small numbers
=============================

The operator ``^`` and ``POWER`` calculate with the steps of Excel, so the result has the same rounding error. A whole power
uses repeated squares, a different power uses a logarithm, and a negative power is a reciprocal. For example,
``8^(1/3)`` is ``1.9999999999999998``. A text, a comparison and the rounding functions use 15 digits, so ``8^(1/3)=2`` is
``TRUE`` and ``INT(8^(1/3))`` is ``2``.

A product, a quotient or a power below 2.2250738585072014E-308 is ``0``. A sum, a difference, ``EXP`` and a positive
power that uses a logarithm can be smaller. A number below this limit in the text of a formula is also ``0``.
The operator ``/`` gives ``#DIV/0!`` for a divisor below this limit, and ``QUOTIENT`` gives ``#NUM!``.
``CEILING.MATH``, ``FLOOR.MATH``, ``CEILING.PRECISE``, ``FLOOR.PRECISE`` and ``ISO.CEILING`` give ``#DIV/0!`` for such a
significance.

``IF``, ``NOT`` and ``SIGN`` read a positive number below 2\ :sup:`-1026` (approximately 1.39E-309) as ``0``.
``^`` and ``POWER`` also do this for the exponent 0, so the result is ``#NUM!``.

Functions with the steps of Excel
=================================

Some functions calculate with the steps of Excel, also where a result of Excel is less exact:

* The functions of complex numbers. For example, ``IMSQRT("1e-300-1e9i")`` is ``31622.7766016838``. A part whose square is too large
  or too small for a number can give ``#NUM!`` or ``0``.
* The financial functions. For example, ``PDURATION(1E-12,1,2)`` is ``693085564849.96448``, and the exact result is
  ``693147180560.29``. ``ODDLPRICE`` and ``ODDLYIELD`` give ``#NUM!`` if a coupon date is after the year 9999.
  ``RATE``, ``IRR``, ``YIELD`` and ``ODDFYIELD`` give an error if the search of Excel does not find a result. The error is
  ``#NUM!``. ``RATE`` and ``IRR`` can also give ``#DIV/0!``.
* The Bessel functions, for example ``BESSELJ``. They are approximations with an error of about 1E-8, so ``BESSELJ(0,0)`` is
  ``1.00000000283141``. ``BESSELI`` gives ``#NUM!`` for a number above 709.7 or below -709.7. ``BESSELJ`` and ``BESSELI`` can give
  ``#NUM!`` for a number near zero, for example ``BESSELJ(1E-200,3)``. ``BESSELK`` gives ``0`` for a number above 705.4.
* ``SIN``, ``COS``, ``TAN``, ``COT``, ``SEC`` and ``CSC``. Excel for Windows has pi with 64 bits, so the error grows with the
  angle. For example, ``SIN(1E8)`` is ``0.9316390271103062``, and ``0.931639027109726`` in Excel for Mac.
* The logarithms, the inverse circular functions and the hyperbolic functions. For example, ``LOG(1000,10)`` is
  ``2.9999999999999996`` and ``ASINH(1E-20)`` is ``0``. ``ASINH`` and ``ACOSH`` give ``#NUM!`` if the square of the number is
  too large. ``ATAN2`` gives ``#NUM!`` if the quotient of the coordinates is too large.
* ``COMBIN``, ``COMBINA``, ``PERMUT``, ``PERMUTATIONA``, ``FACTDOUBLE`` and ``MULTINOMIAL``. For example,
  ``MULTINOMIAL(2,3)`` is ``9.999999999999998``. ``MULTINOMIAL`` gives ``#NUM!`` if the sum of the numbers is more than 170.
* The binomial, negative binomial, hypergeometric, Poisson, gamma, chi-squared and normal distributions. For example,
  ``CHISQ.INV.RT(1E-20,1)`` is ``#NUM!``.
* The error functions, ``CHISQ.TEST``, ``GAMMALN`` and ``FISHER``. The variance and the standard deviation. ``LINEST``,
  ``LOGEST``, ``TREND`` and ``GROWTH``.
* The means ``GEOMEAN``, ``HARMEAN`` and ``TRIMMEAN``, the regression lines and the other functions of samples, for example
  ``CORREL``, ``KURT``, ``SKEW`` and ``Z.TEST``. The mean of equal numbers can have a different last digit. So
  ``SKEW(0.1,0.1,0.1)`` is ``-2.449489742783179`` and not ``#DIV/0!``. This value comes from the steps, and it is not a
  recorded result. ``STEYX`` gives ``#NUM!`` if a rounding error makes the sum of the squares negative.
* The beta, F and Student's t-distributions, ``F.TEST``, ``T.TEST``, ``CONFIDENCE``, ``CONFIDENCE.NORM`` and ``CONFIDENCE.T``.
  The right tail of the F distribution has fewer digits for 2 degrees of freedom of the numerator, so
  ``F.DIST.RT(100,2,200002)`` is ``0``. The inverse functions can stop too early for a very small probability. For
  example, ``F.INV.RT(1E-100,5,200002)`` is about ``39916``, and the exact result is about ``95``. These two
  values come from the steps, and they are not recorded results.
* ``GAMMA`` and the exponential, lognormal and Weibull distributions. The density of the
  Weibull distribution for the number 0 is ``0`` for all shapes, so ``WEIBULL.DIST(0,0.5,1,FALSE)`` is ``0``.

Rounding
========

The functions that round a number use the steps of Excel:

* ``ROUND``, ``ROUNDUP``, ``ROUNDDOWN`` and ``TRUNC`` first round the number to 15 significant digits. The same applies to
  ``INT`` for a number below 1E15. For example, ``ROUNDDOWN(0.01234567890123456,99)`` is ``0.0123456789012346``.
* Excel calculates the digits with 64 bits, so a half of the last digit does not always go up. The number 1234567890123455
  gives ``1234567890123450`` in ``ROUND``, ``TEXT`` and ``&``. A comparison uses ``1234567890123460``.
* ``CEILING``, ``FLOOR`` and their variants round the quotient to 15 significant digits. For example, ``CEILING(0.3,0.1)``
  uses the quotient ``3``.
* ``ROUNDUP`` adds a unit of the last place to the binary number. So ``ROUNDUP(3.535,2)`` is ``3.5399999999999996``.
* ``MOD`` gives the exact remainder of the binary numbers. So ``MOD(10,0.1)`` is ``0.09999999999999945``.
* ``QUOTIENT`` does not correct the quotient. So ``QUOTIENT(0.3,0.1)`` is ``2``.
* ``GCD`` and ``LCM`` accept numbers up to 2\ :sup:`53`.

Arrays in a normal formula
==========================

In a normal formula, a function calculates one result for each item of an array. The array is a constant or the
result of a function or an operator. The other functions then read all these results:

* ``SUM(COUNTIF(A1:A9,{"a","b"}))`` counts the cells with ``a`` or ``b``.
* ``VLOOKUP("x",CHOOSE({1,2},B1:B9,A1:A9),2,FALSE)`` searches in column ``B`` and gives the value of column ``A``.
* ``SUM(LEN(SORT(B1:B9)))`` adds the lengths of all texts.

But Excel uses only the first result of some values, as if the formula has the operator ``@`` before them. These values are:

* a name of ``LET`` or a parameter of ``LAMBDA``, a defined name, and the result of ``LET`` or of a call of a ``LAMBDA``
* the result of ``IF``, ``CHOOSE``, ``INDEX``, ``OFFSET``, ``INDIRECT`` and ``XLOOKUP``, but not of ``IFS`` and ``SWITCH``

The place that uses such a value selects the rule:

* An operator for values, e.g. ``*`` or ``&``, a parameter for one value and the cell use only the first result. So
  ``SUM(IF({1;0},5,7)*2)`` is ``10``, and ``LET(x,{1;2},SUM(x*1))`` is ``1``.
* If the first result is a range, it gets implicit intersection. ``XLOOKUP`` is an exception, see below. So ``CHOOSE({1;1},A1:A2)&"x"`` is ``#VALUE!`` if the formula is not
  in the row 1 or 2.
* A parameter that accepts an array uses all results. So ``SUM(IF({1;0},5,7))`` is ``12``. ``TRANSPOSE`` is an exception.
* An array formula, a dynamic array formula and an argument that needs an array, e.g. of ``SUMPRODUCT``, use all results.
  ``IXLWorksheet.Evaluate`` without a formula address also uses them.

``TAKE``, ``DROP``, ``IFS``, ``SWITCH`` and ``XLOOKUP`` can return a range. An operator and a parameter for one value use all cells of
this range, without implicit intersection. So ``SUM(TAKE(A1:A3,2)*2)`` and ``SUM(LEN(TAKE(A1:A3,2)))`` use two cells. The range that
``IF``, ``CHOOSE`` or ``TRIMRANGE`` returns has implicit intersection. The same applies to a name of ``LET`` with a range.

Some parameters for one value do not use all cells of this range:

* The indexes of ``INDEX`` and the lookup value of ``VLOOKUP``, ``HLOOKUP`` and ``XLOOKUP`` have implicit intersection. The column number of
  ``VLOOKUP`` and the row number of ``HLOOKUP`` have the same rule.
* Functions that refuse a range, e.g. ``EDATE`` and ``MROUND``, give ``#VALUE!``. The field of a database function, e.g. ``DSUM``, also gives it.
* The match type of ``MATCH`` gives ``#REF!``.

The cell shows only the first item, e.g. ``1`` for ``LEN({"a","bb"})``. ``IXLWorksheet.EvaluateFormula`` returns all items.
``INDEX`` uses the first item of an array in its arguments. ``VLOOKUP``, ``HLOOKUP`` and ``XLOOKUP`` use only the first lookup value,
e.g. in ``SUM(XLOOKUP({1;2},A1:A9,B1:B9))``. An argument of a function such as ``SUMPRODUCT`` uses all lookup values.

``INDEX`` of a range with more than one row and more than one column needs two indexes. So ``INDEX(A1:C3,2)`` is ``#REF!``,
and ``INDEX(A1:C3,2,0)`` is the second row. An array needs only one index, e.g. ``INDEX({1,2;3,4},2)``.

The column number of ``VLOOKUP`` and the row number of ``HLOOKUP`` have an additional rule:

* If the lookup value is an array, each item of the result uses only the first number. So the array formula
  ``VLOOKUP({1;2},A1:B9,{1,2},FALSE)`` has two items and not four items.
* A normal formula uses only the first number and the first lookup value. So
  ``SUM(VLOOKUP({2;3},A1:B9,{1,2},FALSE))`` is the value of the first column for the lookup value 2.
* An array formula, a dynamic array formula and an argument that needs an array, e.g. of ``SUMPRODUCT``, use all numbers.
* If one of these numbers is not valid, the complete result is the error of the first such number. For example, the array
  formula ``VLOOKUP(2,A1:B9,{1,3},FALSE)`` is ``#REF!``.

The match type of ``MATCH`` always uses the cell of a range in the same row or column, also in an array formula. If the range
has no such cell or the cell has no number, the result is ``#REF!``.

In a normal formula, a different range in an argument of one value is still the cell in the same row or column. For the range of ``TAKE``, ``DROP``,
``IFS``, ``SWITCH`` and ``XLOOKUP``, see above.

``TRANSPOSE`` also uses only this cell of a range in the normal formula of a cell, e.g. in ``SUMPRODUCT(TRANSPOSE(A1:A3*1))``.
Use an array formula or a dynamic array formula to transpose the complete range. An array of constants does not change.
The same applies to a range with an operator, e.g. ``A1:A3*1``, in ``FVSCHEDULE``, ``Z.TEST``, ``ZTEST``, ``TEXTBEFORE``,
``TEXTAFTER`` and ``TEXTSPLIT``.

A reference without ``$`` in the formula of a defined name is relative to the cell ``A1``. In a cell formula, it moves with
the cell and continues at the other side of the sheet. For example, a name with the formula ``Sheet1!$A1`` is ``Sheet1!A4``
in a formula of row 4, and ``Sheet1!XFD1`` is the cell to the left. Use ``Sheet1!$A$1`` for a fixed cell. The property
``IXLDefinedName.Ranges`` gives the ranges of the text and does not move them.

An insert or a delete of rows and columns changes only the rows and columns with ``$`` in this formula. An insert before column
``A`` changes ``Sheet1!$A1`` to ``Sheet1!$B1``, and an insert before row ``1`` does not change it.

All rows after the last used row of the sheet have the same result. The calculation of a full column needs only one of them.
For example, ``VLOOKUP("x",IF({1,0},B:B,A:A),2,FALSE)`` calculates ``IF`` only for the used rows and for one more row.
The same applies to the operators, e.g. ``SUM((A:A>5)*B:B)``. A function with random numbers, e.g. ``RANDBETWEEN``, still
calculates each row. ``MAKEARRAY``, ``GROUPBY`` and ``PIVOTBY`` also do this, because their lambda can have random numbers.
The rows of ``ROW(A:A)`` have different numbers, so a formula with this array also calculates each row.

More than one reference from ``OFFSET`` or ``INDIRECT``
=======================================================

With an array in an argument, ``OFFSET`` and ``INDIRECT`` return one reference for each item. For example,
``OFFSET(A1,{0;1},0,3)`` returns ``A1:A3`` and ``A2:A4``. The other functions read these references with these rules:

* ``AREAS``, ``AVERAGEIF``, ``AVERAGEIFS``, ``COUNTIF``, ``COUNTIFS``, ``MAXIFS``, ``MINIFS``, ``N``, ``SUBTOTAL``,
  ``SUMIF``, ``SUMIFS`` and ``T`` have one result for each reference. For example,
  ``SUMPRODUCT(SUBTOTAL(103,OFFSET(A2,ROW(A2:A9)-ROW(A2),0))*(B2:B9="x"))`` counts the visible rows with ``x``.
* In a normal formula, all other functions and the operators use only the first reference.
* In an array formula or a dynamic array formula, a few more functions have one result for each reference, e.g. ``ROW``
  and ``RANK``.
* In these formulas, functions such as ``SUM``, ``MAX`` and ``AVERAGE`` read the first cell of each reference. The
  operators and most other functions read each reference as ``#VALUE!``. A cell also shows ``#VALUE!``. Only the unary plus
  gives the value of a reference to one cell, e.g. in ``SUM(+VSTACK(OFFSET(A1,{0;1},0),5))``.
* In these formulas, functions that move items keep the references in their results, e.g. ``VSTACK``, ``SORT``, ``FILTER`` and
  ``TRANSPOSE``. So ``SUM(VSTACK(OFFSET(A1,{0;1},0),5))`` adds the values of ``A1`` and ``A2`` and ``5``.
* ``INDEX`` and ``XLOOKUP`` return the reference that they find. ``VLOOKUP``, ``HLOOKUP`` and ``LOOKUP`` return the values of its
  cells.
* ``SORT`` puts the references in the order of their first rows. ``UNIQUE`` keeps one of the references with the same first row.
  It keeps each reference with the name of a sheet, e.g. ``ROWS(UNIQUE(INDIRECT({"A1";"Sheet1!A1"})))`` is 2 in ``Sheet1``.
  A reference from a spill range, e.g. ``D1#``, from a table, from a defined name or from an intersection has the same rule.

``N`` gives the values of the cells, e.g. ``SUM(N(OFFSET(A1,{0;2;4},0)))``.

Arguments of functions
======================

The functions read their arguments as Excel does:

* A few functions use the next whole number, if a number is at most 2\ :sup:`-22` below it. For example,
  ``INDEX({4,5,6},2.9999999)`` gives ``6``. The other functions remove the fraction. These are the functions with the
  rule: ``ADDRESS``, ``DATE``, ``DOLLAR``, ``FACT``, ``FIND``, ``FIXED``, ``HLOOKUP``, ``INDEX``, ``LEFT``, ``MAKEARRAY``,
  ``MUNIT``, ``RANDARRAY``, ``REPLACE``, ``RIGHT``, ``ROUND``, ``SEARCH``, ``SEQUENCE``, ``SUBSTITUTE``, ``TEXTAFTER``,
  ``TEXTBEFORE``, ``TIME``, ``VLOOKUP``, ``WEEKDAY``, ``WEEKNUM``, ``XLOOKUP``, ``XMATCH`` and the database functions.
  ``SORT`` uses the next lower whole number for the index and the order, also if a number is negative.
  For a negative number, the limit of ``ADDRESS``, ``DATE``, ``TIME``, ``XLOOKUP`` and ``XMATCH`` is 2\ :sup:`-23`.
* ``ISEVEN`` and ``ISODD`` use the next whole number, if a number is less than 1E-10 below it. For example,
  ``ISODD(2.99999999999)`` is ``TRUE``.
* ``YEAR``, ``MONTH``, ``DAY``, ``WEEKDAY``, ``DAYS360``, ``HOUR``, ``MINUTE`` and ``SECOND`` round the serial date to the
  nearest second.
* The year of ``DATE`` is below 10000 also if a negative month gives an earlier date. A year below 1900 gets 1900 years
  more, and the result is not before 1900.
* The number of digits of ``DEC2BIN`` and similar functions is from 1 to 10 also for a negative number.
* Some functions use the default value of an optional argument that has a comma but no value. For example,
  ``FIXED(2.344,)`` gives ``2.34``. A blank cell is ``0``. These are the functions with the rule: ``ACCRINT``,
  ``ACCRINTM``, ``ADDRESS``, ``BASE``, ``BIN2HEX``, ``BIN2OCT``, ``CEILING.MATH``, ``DEC2BIN``, ``DEC2HEX``,
  ``DEC2OCT``, ``EXPAND``, ``FIXED``, ``FLOOR.MATH``, the ``FORECAST.ETS`` functions, ``HEX2BIN``, ``HEX2OCT``,
  ``OCT2BIN``, ``OCT2HEX``, ``PERCENTRANK``, ``PERCENTRANK.EXC``, ``PERCENTRANK.INC``, ``TEXTJOIN``, ``WEEKNUM`` and
  ``XIRR``.
* The delimiter of ``TEXTJOIN`` can be a range, a range of sheets or an array. The function uses the delimiters one after the other, and then
  it starts again with the first one. For example, ``TEXTJOIN({",",";"},TRUE,"a","b","c","d")`` is ``a,b;c,d``.
* If a condition of ``IFS`` is an array, a blank cell in the result is ``0``. ``IF``, ``SWITCH`` and ``CHOOSE`` have the
  same rule for an array of conditions or indexes.
* ``SHEETS`` of a range of sheets, e.g. ``SHEETS(Jan:Mar!A1)``, also counts the chart sheets in the range. ``SUM`` and the other
  functions use only the worksheets.
* If the result has more than 32,767 characters, ``CONCAT`` and ``TEXTJOIN`` give ``#CALC!``.
* A required argument without a value is ``#N/A`` in the functions that Excel had in the Analysis ToolPak, e.g.
  ``EDATE(,3)``. An error in an earlier argument comes first. For example, ``MROUND(#REF!,)`` is ``#REF!``.
* ``GCD``, ``IMPRODUCT``, ``IMSUM``, ``LCM`` and ``MULTINOMIAL`` ignore an argument without a value after the first one. For
  example, ``LCM(6,,8)`` is ``24``.
* The same functions give ``#VALUE!`` for a reference to more than one cell in an argument of one value, e.g.
  ``EDATE(A1:A3,1)``. A unary plus makes an array from the range. So ``EDATE(+A1:A3,1)`` has a result for each cell in
  an array formula. In a normal formula, it has the result for the cell in the same row. The weekend of
  ``NETWORKDAYS.INTL`` and ``WORKDAY.INTL`` accepts a range.
* Some functions do not accept a range of sheets, e.g. ``Jan:Mar!A1``. The result is ``#VALUE!`` in ``HLOOKUP``,
  ``IRR``, ``ISFORMULA``, ``LOOKUP``, ``MATCH``, ``N``, ``PHONETIC``, ``SUBTOTAL``, ``T``, ``VLOOKUP`` and the functions that Excel had
  in the Analysis ToolPak. The result is ``#REF!`` in ``ARRAYTOTEXT``, ``EXPAND``, ``F.TEST``, ``FTEST``, ``MODE``,
  ``MODE.MULT``, ``MODE.SNGL``, ``SORT``, ``SORTBY``, ``TEXTAFTER``, ``TEXTBEFORE``, ``TEXTSPLIT``, ``UNIQUE``, ``WRAPCOLS`` and
  ``WRAPROWS``. The numbers of ``CHOOSECOLS`` and ``CHOOSEROWS`` also give ``#REF!``. In an array formula, these functions
  give ``#VALUE!`` if a function returns the range of sheets, e.g. ``TEXTAFTER(1,IF(TRUE,Jan:Mar!A1))``.
* A range of sheets in parentheses is not a reference. So ``AREAS((Jan:Mar!A1))`` is ``#NAME?``.
* In ``Data!A1:B3:C5``, the reference ``C5`` is on the sheet of the formula. So ``SUM(Data!A1:B3:C5)`` is ``#VALUE!`` in a
  different sheet. Write ``SUM(Data!A1:B3:Data!C5)``.
* Functions such as ``SUM``, ``MAX``, ``NPV`` and ``AND`` read the single values before the arrays and the references. So
  ``SUM(B2,"a")`` is ``#VALUE!``, also if ``B2`` has a different error. ``MODE`` also reads a single cell before a larger
  range. If the single cell is blank, the result is ``#VALUE!``. A single cell with a text or a logical value has no effect.
* ``AND``, ``OR`` and ``XOR`` skip a text that is not ``TRUE`` or ``FALSE``, e.g. in ``AND(TRUE,"x")``. If no argument has
  a logical value, the result is ``#VALUE!``.
* A union is ``#VALUE!`` in ``MODE``, ``MODE.MULT``, ``MODE.SNGL``, ``COUNTBLANK`` and the functions with a criterion, e.g.
  ``COUNTIF``. It is ``#N/A`` in ``XMATCH`` and ``XLOOKUP``.
* ``WORKDAY.INTL`` reads a blank cell of the holidays as the first day of the calendar. The similar functions ignore the cell.
* ``SERIESSUM`` skips a blank coefficient. So ``SERIESSUM(2,0,1,B1:B3)`` with a blank ``B2`` is ``B1+2*B3``.
* ``CUMIPMT``, ``CUMPRINC``, ``FACTDOUBLE``, ``MROUND``, ``QUOTIENT``, ``RANDBETWEEN``, ``SERIESSUM``, ``SQRTPI``,
  ``WEEKNUM``, ``WORKDAY``, ``WORKDAY.INTL``, the rate of ``XNPV`` and the guess of ``XIRR`` don't accept a logical
  value. The result is ``#VALUE!``.
* A text with separators of thousands is a number only if the separators are at correct positions:

  * A digit that is not zero is before the first separator.
  * Three digits are between two separators. A culture with groups of a different size also accepts this size.
  * Three digits or more are after the last separator.

  For example, ``"2,500"*1`` gives ``2500`` in the culture ``en-US``. But ``"3,7"*1``, ``"0,750"*1`` and
  ``"1,23,456"*1`` give ``#VALUE!``.
* A text with more than 255 characters is not a number.
* A formula uses the first 15 significant digits of a number in its text. The other digits are zeros, and Excel does
  not round the number. For example, ``=3.2999999999999998`` is ``3.29999999999999``. The same applies to a text that
  a formula converts to a number, and to the parts of a complex number. A cell with a number keeps all digits.
* A number in a formula is not always the nearest number of its text. For example, ``=4022800.8089836`` is
  ``4022800.8089835998``, as in Excel. The same applies to a text that a formula or a method such as
  ``GetValue<double>()`` converts to a number. The zeros at the end have an effect, e.g. ``VALUE("538.9231957760")`` is
  ``538.9231957760001``.
* A formula, a cell and a file can have the error ``#GETTING_DATA``. ClosedXML never calculates this error.
* A text for a number of ``1E308`` or more is ``#VALUE!``. The same applies to a text below ``1E-309`` that is not
  zero. The rule uses the number without its sign. A text between ``1E-309`` and ``2.2250738585072014E-308`` is ``0``.
  The exponent of a zero has the same limit, e.g. ``"0E-309"*1`` is ``#VALUE!``.
* A number in a text can have spaces between its parts, e.g. ``"( 10 % )"*1`` is ``-0.1`` and ``"- 5"*1`` is ``-5``. A
  currency and a percent sign in the same text give ``#VALUE!``.
* Two numbers with ``/`` or ``-`` between them are a date, e.g. ``"1/2"*1``. The order of the culture decides if the first
  number is the month or the day. If this is not a date, the numbers are a month and a year, e.g. ``"3/2020"*1`` in the
  culture ``en-US``. A culture with the year first needs the year first here too, e.g. ``"2020/3"*1``.
* The name of a month needs its first three letters. It can be with a day, with a year or with both, e.g. ``"1jan5"*1``,
  ``"jan 2020"*1`` and ``"1 sept 2020"*1``. A number after the name is the day if the culture does not have the day first
  and the month has this day. Otherwise, it is the year. So ``"Mar 15"*1`` is 15 March of the current year in the culture
  ``en-US``, and 1 March 2015 in ``en-GB``.
* A date without a year is in the current year. A year with two digits is between 1930 and 2029.
  After 2029, the last two digits of the current year after the name of a month are the current year.
* An operator and an argument do not accept a date or a time with a space before it, e.g. ``YEAR(" 2024-03-15")`` is
  ``#VALUE!``. A day and the name of a month is the exception, e.g. ``MONTH(" 5 Mar")`` is ``3``. The functions
  ``VALUE``, ``DATEVALUE`` and ``TIMEVALUE`` ignore the space. Excel accepts ``" 3 jan 12:00"*1``, but it gives a wrong date.
  ClosedXML gives ``#VALUE!``.
* A text with a tab or an end of a line is not a number, a date or a time. So ``VALUE("5"&CHAR(10))`` is ``#VALUE!``.
* A time with ``AM`` or ``PM`` needs a space before these letters. It can have only an hour, e.g. ``"6 PM"*1``.
* A date and a time can be in both orders, e.g. ``"6 PM 2026/7/7"*1``. A time of 24 hours or more after a date gives
  the next day.
* The euro is a currency symbol in each culture, e.g. ``"12€"*1``. The symbol of the culture must be on the side of the
  number where the culture writes it. So ``"1$"*1`` is ``#VALUE!`` in the culture ``en-US``.
* A criterion reads the euro only if the culture writes it on this side. So ``COUNTIF(A1:A9,"€5")`` does not count the number
  5 in the cultures ``en-US`` and ``de-DE``. Excel has this result for ``"€5"``. Its results for other criteria are not
  recorded.
* In some cultures, the separator of a date is a point. There, and in Korean, a time can't have a point after its minutes or
  seconds. For example, ``"22:30:15.5"`` is ``#VALUE!`` in the cultures ``de-CH`` and ``ko-KR``. After a date, the point and the digits
  after it have no effect. Before a date, the time is ``#VALUE!``. The rule also
  applies if the culture has a point and the user changes the separator in Windows.
* The separator of a time is a colon in each culture. So ``"18.30"*1`` is ``#VALUE!`` in the culture ``fi-FI``, although .NET has a point
  there.
* A sign after a number gives ``#VALUE!``, e.g. ``"5-"*1``. A hyphen after a time is valid, e.g. ``"1:30-"*1``.
* The digits of other scripts are digits in each culture, e.g. the Arabic digits. Chinese, Japanese and Korean cultures also
  accept the full-width characters, e.g. ``"２５％"*1``, and the dollar sign, e.g. ``"$1"*1`` and ``"US$1"*1``.
* The whole number of a fraction can have group separators, e.g. ``"1,000 1/2"*1``. A point can be after ``PM``, if the point is a
  separator of the culture, e.g. ``"6 PM."*1``.
* In some cultures, a comma can't be directly after the month. So ``"2 Jan, 2026"*1`` is ``#VALUE!`` in a culture with the month
  first, and in a Chinese, Japanese or Korean culture with the year first.
* Chinese, Japanese, Korean and Thai cultures accept the English names of the months, e.g. ``"15 March 2024"*1``.
* Japanese and traditional Chinese cultures accept a time with ``時``, ``分`` and ``秒``. Korean cultures accept ``시``, ``분`` and
  ``초``. Japanese cultures also accept a date with an era, e.g. ``"令和6年4月1日"*1`` and ``"R6.4.1"*1``.
  Japanese and simplified Chinese cultures accept a date without a year, e.g. ``"1月2日"*1``.
* The ASCII percent sign is valid in each culture. A culture of .NET can have other separators for a currency than for a
  number, e.g. ``de-AT``. A text can then have the separators of both.

The functions that search a value have these rules:

* A text of more than 255 characters is ``#VALUE!`` in ``MATCH``, ``LOOKUP``, ``VLOOKUP`` and ``HLOOKUP``. The same
  applies to ``INDIRECT`` and to the criterion of ``COUNTIF``, ``COUNTIFS``, ``SUMIF``, ``SUMIFS``, ``AVERAGEIF``,
  ``AVERAGEIFS``, ``MAXIFS`` and ``MINIFS``.
* The character ``~`` in a criterion is an escape only if the criterion has a wildcard. Thus ``"a~b"`` finds the text
  ``a~b``, and ``"a~~b*"`` also finds it.
* Only the sign of the match type of ``MATCH`` has an effect, so ``0.5`` is the same as ``1``. ``XMATCH`` and
  ``XLOOKUP`` use the next lower number, so ``-0.5`` is the same as ``-1``.
* The search mode ``-2`` of ``XMATCH`` and ``XLOOKUP`` finds the last one of equal items, and the mode ``2`` finds the
  first one.
* ``LOOKUP`` continues after the end of a short result range. A single cell continues to the right. A change of a cell after
  the end calculates the formula again.

``INDIRECT`` accepts only the text of one reference or of one name:

* The text cannot have a space at the start, an equals sign or parentheses.
* The name of a sheet needs apostrophes if it has a character such as ``;`` or ``$``, or if it is ``TRUE`` or ``FALSE``.
* In a structured reference, ``@`` means the row of the formula, e.g. ``T[@a]``. The column ``@a`` is ``T['@a]``.
* The row of a cell or of a range can have zeros at the start, e.g. ``A01`` or ``Sheet1!A01:B02``.
* The reference can have the name of its own workbook, e.g. ``[Book1.xlsx]Sheet1!A1``. A save calculates the formula before
  the workbook has the new file name. So the saved file has the result for the previous name.

``ASC``, ``DBCS`` and ``JIS`` change the text only if ``CultureInfo.CurrentUICulture`` is Chinese, Japanese or Korean. In Excel, the
display language decides. With another language, the result is the text of the argument.

``CELL("format",A1)`` gives the code of a number format. The number formats 14 and 22 have the short date of the culture. The code is
``D1`` if the day is first, e.g. in ``en-CH``, and ``D4`` in ``en-US``. If the year is first, e.g. in ``en-ZA``, the code is ``G``.
A number format has a currency code, e.g. ``C2``, only if it has the currency symbol of the culture as a text. In ``en-US``,
``"$"0.00`` has the code ``C2``, but ``"CHF"0.00`` and ``[$€-407]0.00`` have the code ``F2``.

The operator ``&`` and ``CONCATENATE`` keep the first 32,767 characters of a longer text.

The number format of ``TEXT`` has these rules:

* A character outside of ASCII and a letter without a meaning are a part of the text, e.g. ``TEXT(123,"0円")``.
* The letters of a date are the letters of the language of the culture. In the culture ``de-DE``, write
  ``TEXT(A1,"TT.MM.JJJJ")``. There, ``TEXT(A1,"yyyy")`` gives the text ``yyyy``, because ``y`` is not a letter of a date in
  German. Excel does the same with the region of Windows. An elapsed time has the same rule, e.g. ``[t]:mm`` in the culture ``fi-FI``. There,
  ``[h]:mm`` is ``#VALUE!``.
* ClosedXML knows the letters of these languages: Czech, Danish, Dutch, Finnish, French, German, Hungarian, Italian, Norwegian,
  Polish, Portuguese, Russian, Spanish, Swedish and Turkish. For the other languages, it uses the English letters.
* The decimal separator and the group separator are also those of the culture. With ``1234.5`` in ``A1`` and the culture
  ``de-DE``, ``TEXT(A1,"#.##0,00")`` gives ``1.234,50``, and ``TEXT(A1,"#,##0.00")`` gives ``1234,5000``.
* If the group separator is a space, e.g. in ``fr-FR``, a space after a digit has the function of the comma in English.
  A space after the last digit divides the number by 1,000. With ``1234567`` in ``A1``, ``TEXT(A1,"# ##0 k")`` gives ``1 235k``.
  For the full number, write the space in quotes, e.g. ``# ##0" kg"``. A percentage has the same rule, e.g. ``0" "%``.
  These rules are recorded in an Excel with the region South Africa.
* In such a culture, a fraction with a space, e.g. ``# ?/?``, is ``#VALUE!``. A no-break space (U+00A0) is a text.
* A space before the currency symbol of the culture is a text, also if the symbol is in brackets. For example,
  ``TEXT(A1,"# ##0 €")`` gives ``1 234 567 €`` in the culture ``fr-FR``. A space beside ``AM/PM`` is also a text.
* For the same result in each culture, set the culture of the calculation, e.g.
  ``CultureInfo.CurrentCulture = CultureInfo.InvariantCulture``.
* The names of the colors can be in English or in the language of the culture, e.g. ``[Rot]`` in the culture ``de-DE``.
  The name ``General`` has the same rule, but it is ``#VALUE!`` in French, German and Japanese.
  In Turkish, Excel reads the letters of ``General`` one by one.
* The function does not write the fill character after ``*``.
* Excel reads the complete format. So a section that is not valid gives ``#VALUE!`` for each value, also for a text.
* A section has only one kind of parts: the parts of a number, the parts of a date or ``@``. For example, ``0 mmm`` is
  ``#VALUE!``. A number can also have ``AM/PM``, e.g. ``0 AM/PM``. The fraction of a second is valid with at most three
  digits, e.g. ``ss.000``.
* In the cultures ``en-ZA`` and ``en-CH``, ``A/P`` is a text after a part of a date, e.g. ``TEXT(0.75,"h A/P")`` is
  ``18 A/P``. Before the first part, it is ``#VALUE!``. In the other cultures, ``A/P`` is a part of a time.
* A format has at most four sections. Only the last section can have ``@``. The fourth section has no number and no date.
* The exponent has a capital ``E``, e.g. ``0.00E+00``.
* The languages ``[$-F800]`` and ``[$-x-sysdate]`` select the long date of the culture. The languages ``[$-F400]`` and
  ``[$-x-systime]`` select the time. If the section has number codes that cannot show the number, the result is ``#VALUE!``,
  e.g. ``[$-F400]0/5`` for ``45000.75``. In the 1900 date system, the codes show a negative number, e.g.
  ``TEXT(-5,"0;[$-F400]0")`` is ``5``.
* A condition reads the longest number after its sign, e.g. ``[>1,5]`` is ``[>1]`` in English. It is valid in the first two
  sections.
* If a format has two conditions and no other section, a number that meets none of them is ``#VALUE!``. With one section, the
  result has the format ``General``. With one section for numbers and a section for texts, e.g. ``[>5]0;@``, it is ``#VALUE!``.
  If the format has one section with only a condition, e.g. ``[<0]``, a number that does not meet the condition is ``#VALUE!``.
* An unknown name in brackets and more than 127 decimal places give ``#VALUE!``.
* A slash without digits or a part of a date gives ``#VALUE!``. The function also refuses a fraction after a
  placeholder for decimal places, e.g. ``0.0 ?/?``.
* The letter ``n`` without quotes is also ``#VALUE!``, if it is not a letter of a date in the language.
* A date after a decimal point or a slash is also ``#VALUE!``, e.g. ``jj/mm`` in English.
* A text of more than 255 characters for a number is ``#VALUE!``. ``FIXED`` and ``DOLLAR`` have the same limit.
* A language in the format, e.g. ``[$-407]`` or ``[$-de-DE]``, selects the names of the months and the days that Excel
  has for this language. For example, ``TEXT(DATE(2023,3,1),"[$-407]mmm")`` gives ``Mrz``.
* The names of the Japanese eras need a Japanese language, e.g. ``[$-411]``, or the culture ``ja-JP``, e.g.
  ``TEXT(DATE(2019,5,1),"[$-411]ggge")`` gives ``令和1``.
* A fraction of ``0`` has no sign, if the format has no whole number, e.g. ``0/0``.
* A fraction with a fixed denominator, e.g. ``?/8``, and a numerator above 32,767 is ``#VALUE!``.
  Without a whole number and a fixed denominator, e.g. ``?/?``, the number must be below 2,147,483,647.
* A date rounds to the next day, if its time is less than half a second before midnight. After 9999-12-31, the result
  is ``#VALUE!``.
* A negative number is valid for an elapsed time without other parts, e.g. ``TEXT(-1.75,"[h]")`` is ``-42``. Other formats of
  a date give ``#VALUE!``, except in the 1904 date system. A negative number is also valid for a number
  format with ``AM/PM``, e.g. ``TEXT(-0.25,"0 AM/PM")`` is ``0 am`` in the culture ``en-CH``.
* ``bb`` and ``bbbb`` are the Buddhist year, e.g. ``TEXT(45000.5,"bbbb")`` is ``2566``. ``上午/下午`` is the Chinese form of
  ``AM/PM``.
* ``[DBNum1]``, ``[DBNum2]`` and ``[DBNum3]`` need a Japanese, Chinese or Korean language in the format. For example,
  ``TEXT(12,"[DBNum1][$-804]0")`` is ``一二``.

Forecasts with exponential smoothing
====================================

``FORECAST.ETS``, ``FORECAST.ETS.CONFINT``, ``FORECAST.ETS.SEASONALITY`` and ``FORECAST.ETS.STAT`` find the step of the
timeline and the season as Excel does. Microsoft does not document this calculation. The rules are from the project DnaCalc,
which found them with recorded results of Excel. The file ``THIRD-PARTY-NOTICES.md`` has its license.

.. code-block:: csharp

   ws.Cell("D1").FormulaA1 = "FORECAST.ETS(DATE(2027,1,1),B2:B37,A2:A37)";

* The points can be in any order. The sort of a large timeline is slow for some orders. A cancellation token stops it.
* A step can also be a month, a quarter, a half year or a number of years.
* The timeline can have 30% missing points. More missing points, or intervals without a usual length, give ``#NUM!``.
* The timeline and the values can have at most 1,048,576 cells each. This is one full column. More cells give ``#NUM!``. Excel
  has no documented limit.
* If an interval is larger than 2,147,483,647 steps, it counts as one step. If a time is so large that the step is lost in its
  digits, the result can be ``#DIV/0!`` or different from Excel.
* Two seasons can have almost the same quality. Then Excel can select the other one.
* The intervals of a timeline can be very different, for example 25, 995, 881, 3024 and 995 days. Then the result can be
  different from Excel.

Local names and lambdas
=======================

``LET`` gives a name to a value. ``LAMBDA`` creates a function, and a name can call it.

.. code-block:: csharp

   using var wb = new XLWorkbook();
   var ws = wb.AddWorksheet();
   ws.Cell("A1").Value = 5;

   ws.Cell("B1").FormulaA1 = "LET(x,A1*2,x+1)";
   var result = ws.Cell("B1").Value; // 11

   wb.DefinedNames.Add("Factorial", "LAMBDA(n,IF(n<2,1,n*Factorial(n-1)))");
   ws.Cell("B2").FormulaA1 = "Factorial(A1)";
   var factorial = ws.Cell("B2").Value; // 120

* A file has the prefix ``_xlpm.`` for each of these names, e.g.
  ``_xlfn.LET(_xlpm.x,1,_xlpm.x+1)``. A set of a cell formula or of a defined name adds the
  prefixes. A formula with ``x:y`` keeps the columns ``X`` to ``Y``.
* A local name can be the name of a function, e.g. ``LET(max,MAX(A1:A3),MAX(max,1))``. ``MAX(max,1)`` then
  calls the function, as in Excel. This is also true if the value of the name is a ``LAMBDA``. To call this
  lambda, write the prefix, e.g. ``_xlpm.max(1)``.
* A recursion that is too deep stops the calculation of the complete formula, and its result is ``#NUM!``. ``IFERROR`` in
  the same formula does not get this error, but a formula in another cell gets it. An unused name of ``LET`` has the same
  effect.
* ``IF``, ``IFERROR``, ``IFNA`` and ``CHOOSE`` evaluate only the argument that they use. If the first argument is an array, they
  evaluate all arguments, also for an array with one item. So ``IF({1}*n=0,0,n+F(n-1))`` does not stop a recursion.
  In a normal formula, they read only the first value of a larger array from a name of ``LET``, so they use one argument.
* A defined name with the scope of a sheet can use other names in its formula. The calculation looks for them
  first in the sheet of the name, not in the sheet of the cell.
* ``IXLWorksheet.Evaluate`` can call a lambda of a defined name. ``XLWorkbook.Evaluate`` can't.
  ``Factorial(5)`` is then ``#NAME?``, and ``(Factorial)(5)`` throws an exception.
* A cell with a lambda that nothing calls is ``#CALC!``. A lambda in a formula is not an error: ``ISERROR`` gives
  ``FALSE`` and ``TYPE`` gives ``128``. An operator or a function that needs a value gives ``#VALUE!``, e.g.
  ``SUM(LAMBDA(x,x))``.
* A call with a wrong number of arguments is ``#VALUE!``. A call of a cell is ``#REF!``, e.g. ``(A1)(5)``.
* A lambda can call itself through a defined name. ``IF``, ``IFERROR``, ``IFNA`` and ``CHOOSE`` can stop the calls. The other
  functions calculate all their arguments, also ``IFS`` and ``SWITCH``. The formula is
  ``#NUM!`` if more than 1024 calls are in each other, or if the stack of the thread is full.
* A parameter in brackets is optional, e.g. ``LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))``. It must be after the other
  parameters. A file has the prefix ``_xlop.`` for it, e.g. ``_xlfn.LAMBDA(_xlpm.x,_xlop.y,_xlpm.x)``. If a column
  of the table that contains the cell has the same name, the brackets are still a parameter.
* A call can be directly after the function, e.g. ``LAMBDA(x,x+1)(5)``. It can also be after another
  function that returns a lambda, or after another call. The function or a name can be in braces, e.g.
  ``(LAMBDA(x,x+1))(5)`` and ``(Factorial)(5)``. A call directly after ``IFERROR`` or ``IFNA`` is not
  a valid formula.

Functions that call a lambda
============================

``MAP``, ``REDUCE``, ``SCAN``, ``BYROW``, ``BYCOL`` and ``MAKEARRAY`` call the lambda in their last argument for each
item, row or column.

.. code-block:: csharp

   ws.Cell("D1").SetDynamicFormulaA1("MAP(A1:A9,B1:B9,LAMBDA(a,b,a*b))");
   ws.Cell("F1").SetDynamicFormulaA1("BYROW(A1:C9,SUM)");
   ws.Cell("G1").SetDynamicFormulaA1("SCAN(0,A1:A9,LAMBDA(total,x,total+x))");

* The name of a function can replace the lambda. It is also a value in other places, so ``TYPE(SUM)`` is ``128``, and
  ``LET(g,LAMBDA(f,f(4)),g(SQRT))`` is ``2``.
* The calculation looks for a defined name and for a table first, e.g. for ``Rate`` in ``A1*Rate`` or for ``Even`` in ``MAP(A1:A9,Even)``. If
  there is none, the name is the function. If a table with the text comes after the formula, the name is ``#NAME?``.
  A name with the prefix ``_xleta.`` is always the function.
* A file has the prefix ``_xleta.`` for a function without a call. A save of a cell formula or of a defined name adds it. The formula of a
  conditional format or of a data validation needs the prefix.
* A lambda or a function can be an item of an array, e.g. of ``HSTACK(SUM,MAX)``. ``INDEX``, ``XLOOKUP`` and the functions that move items
  keep it, so ``INDEX(HSTACK(SUM,MAX),1,2)(2,3)`` is ``3``. The cell of such an item has the value ``#CALC!``. A
  function that calculates each item does not keep the lambda, e.g. ``IF({1,0},SUM,MAX)`` has ``#CALC!``. ``LEN(HSTACK(SUM,12))`` has ``#VALUE!`` for
  the function.
* The lambda gets a reference for each cell of a range, so it can call ``ROW(x)`` or ``OFFSET(x,0,1)``.
* If the lambda gives an array with more than one item, the result is ``#CALC!``. Only ``REDUCE`` accepts such a
  result.
* The functions call the lambda at most 16,777,216 times. A larger array is ``#NUM!``. If the result of the lambda can't
  depend on the position of a cell, the functions calculate one of the blank cells after the used cells. So
  ``MAP(A:A,LAMBDA(x,x*2))`` is fast.
* A cancellation stops the calculation between two calls.

GETPIVOTDATA
============

``GETPIVOTDATA`` reads the cell of a pivot table that shows the value, as in Excel. It does not calculate a value from the
source data.

.. code-block:: csharp

   ws.Cell("E1").FormulaA1 = "GETPIVOTDATA(\"Amount\",$A$3,\"Region\",\"East\",\"Product\",\"Alpha\")";

* The result is ``#REF!`` for a value that the pivot table does not show. Examples are a hidden item, a hidden grand total and
  an item of a report filter that is not selected.
* The result is ``0`` for a combination of items without data.
* The first argument is the name of a value field or of its source column. The name of a field and an item ignore the case.
* An item can be the text of the label or the value. An item with a new name matches the new name and the old name.
* The pivot table must have the values of Excel. So the result is ``#REF!`` for a new pivot table. It is also ``#REF!`` after
  a change of its labels, subtotals, grand totals, value fields or report filters, until Excel refreshes it. A refresh of the pivot cache
  and an insert or a delete of rows in the pivot table have the same effect.
* After a change of a name, e.g. of a value field, call ``XLWorkbook.RecalculateAllFormulas``.
* A subtotal with a selected function, e.g. ``Average``, is ``#REF!``. Only the automatic subtotals have a result.
* An item of a grouped field, e.g. a quarter, and an item of a calculated field are ``#REF!``.
* The old form with the pivot table as the first argument, e.g. ``GETPIVOTDATA(A3,"East")``, is ``#N/A``.

GROUPBY and PIVOTBY
===================

The argument ``function`` accepts the name of a function or a lambda.

.. code-block:: csharp

   ws.Cell("E1").SetDynamicFormulaA1("GROUPBY(A1:A9,B1:B9,SUM)");
   ws.Cell("H1").SetDynamicFormulaA1("GROUPBY(A1:A9,B1:B9,LAMBDA(x,MAX(x)-MIN(x)))");

* A file has the prefix ``_xleta.`` for the name of a function as an argument, e.g.
  ``_xlfn.GROUPBY(A1:A9,B1:B9,_xleta.SUM)``. A save of a cell formula or of a defined name adds the prefix. If a
  defined name has the same name as a function, the formula uses the defined name.
* ``HSTACK(SUM,COUNT)`` calculates several functions. ``VSTACK(HSTACK(SUM,COUNT),{"Sum","Count"})`` also gives the
  texts above the results.
* Functions below each other, e.g. ``VSTACK(SUM,COUNT)``, give one row for each group and function. A column after the row
  fields has the names of the functions. ``HSTACK(VSTACK(SUM,COUNT),{"Sum";"Count"})`` gives other texts in this column.
  If the result has headers and there are several columns with values, the next column has the headers of the values.
* One function can also have a text next to it, e.g. ``HSTACK(SUM,"Sum")``. If there are several columns with values, the result has
  one row for each group and column. Only the first column with values has a header. If there are several groups of rows, or a
  group and a total, Excel has an error and some results are missing. ClosedXML keeps all results.
* The functions must be the complete first row or the complete first column. So ``HSTACK(1,SUM)`` gives ``#VALUE!``. If both have
  several functions, e.g. ``VSTACK(HSTACK(SUM,MAX),HSTACK(MIN,MIN))``, the result is also ``#VALUE!``.
* The name of a ``LAMBDA`` is ``CUSTOM``. Several of them have the names ``CUSTOM1``, ``CUSTOM2`` and so on.
* If ``PIVOTBY`` shows the headers, the names of the column fields are one text, e.g. ``Year, Month``. The text is above the group
  that is the first one in the order of the keys. A sort by a total can move this group. If the text is too long for a cell, it is
  ``#CALC!``.
* If one function calculates several columns with values, the totals and subtotals of the columns in ``PIVOTBY`` are empty
  texts. They have results if the function has a text next to it. With one function for each column with values, they have results.
* A formula can omit the row fields, the column fields or the values, e.g. ``PIVOTBY(A1:A9,,B1:B9,SUM)``. The result has no rows or
  columns for omitted fields. ``GROUPBY`` without row fields has only the line of the total. If the depth of this total is 0, the result
  is ``#VALUE!``. ``PIVOTBY`` gives ``#VALUE!`` for a depth or a sort order of omitted fields.
* Without values, the formula does not read the function. The result has only the fields. ``PIVOTBY`` has an empty column for each group
  of the columns.
* A sort order with a text, a logical value, a number that is not whole or the same column two times gives ``#VALUE!``.
* The filter has one item for each row. It can omit the item for the row with the headers. A filter with one item is for all rows.
* The first argument with an error gives the error of the formula. An error in an array of the filter or of the sort order gives
  ``#VALUE!``. A reference to one cell with an error as the only field also gives ``#VALUE!``.
* An array or a reference as the result of a lambda is ``#VALUE!`` in its cell. A formula can read the items of this array. For example,
  ``SUM(INDEX(GROUPBY(A1:A9,B1:B9,LAMBDA(x,{7,8}),0,0),1,2))`` is 15.
* ``SUM``, ``COUNT``, ``COUNTA`` and ``PERCENTOF`` read all values of these arrays. Many functions that calculate one number from
  the values give ``#N/A``, e.g. ``MAX``, ``MEDIAN`` and ``AND``. ``SUMPRODUCT`` ignores the arrays. ``COVAR``
  gives ``#NUM!`` for the first argument, and it ignores the arrays of the second argument.
* In a normal formula, an operator and a function with one result for each item use only the first value of such an array. In an
  array formula and a dynamic array formula, they use all values. Excel saves ``INDEX(GROUPBY(...),1,2)*10`` as a normal formula.
  They also use all values in an argument of e.g. ``SUMPRODUCT``, and in a ``LAMBDA``. ``IFERROR``, ``IFNA``, the last argument of
  ``FILTER`` and a ``LET`` in the argument are exceptions. They use only the first value.
* ``N`` and ``T`` are different. As a complete normal formula, they give ``#VALUE!`` for such an array. A dynamic array formula shows
  all values. ``SUM(N(...))`` uses all values.
* ``ISEVEN``, ``ISODD`` and the functions of the former Analysis ToolPak, e.g. ``EDATE``, are the opposite. As a complete dynamic
  array formula, they give ``#VALUE!``. A normal formula shows the first value. In a ``LAMBDA``, these functions give all values.
* If ``IF``, ``CHOOSE`` or ``LET`` returns such a result with the error, the cell and the operators use the first value.
  ``SUMPRODUCT`` uses all values. ``SWITCH`` and ``IFS`` give all values.
* Two arrays as row fields are in the same group only if they have the same size and the same values. Their order is the order of
  these arrays in a sort.
* A sort by a column with these arrays compares the items of the arrays, e.g. ``{5}`` is before ``{5,1}``. The arrays are after the
  logical values and before the errors.
* A total sorts the rows of ``PIVOTBY`` only if the result has the column with the totals. The totals sort the outer groups of the
  columns only if these groups have a subtotal.
* The texts of the totals and of the generated headers are always English, e.g. ``Total`` and ``Row Field 1``.

The text of a formula
=====================

``FORMULATEXT`` gives the formula of a cell as Excel shows it. The text has no prefix of a file, e.g. ``=SORT(A1:A9)``
for ``_xlfn._xlws.SORT(A1:A9)``. An array formula is in braces, e.g. ``{=A1:A3*2}``.

The text has the separators of the current culture, e.g. ``=SUM(1,5;{1,5\2;3\4})`` in the culture ``de-DE``. The names of the
functions are in English. ``ARRAYTOTEXT`` and ``VALUETOTEXT`` use the same separators.

* A change of the formula, a new name of a sheet and an insert of cells mark ``FORMULATEXT`` as dirty, although the
  value of the cell can be the same. A protection of the sheet does not.
* The result is ``#N/A`` for a cell without a formula, for a formula with more than 8,192 characters and for a hidden
  formula on a protected sheet.
* A structured reference to this row has the short form, e.g. ``=T[@a]`` for ``T[[#This Row],[a]]`` and
  ``=T[@[a b]:[c]]`` for ``T[[#This Row],[a b]:[c]]``. In the table ``T``, the text is ``=[@a]``. A change of a table
  marks ``FORMULATEXT`` as dirty. The text for a reference to the full table is ``=ROWS(T)`` and not ``=ROWS(T[])``.
* The name of a column has an apostrophe before ``@``, e.g. ``=SUM(T['@a])`` for ``SUM(T[[@a]])``.
* The names of functions, the references, the logical values and the errors are in upper case. A number has at most 15
  digits, but a number that needs an exponent keeps its text. The names of sheets are as in the workbook, with
  apostrophes only if a name needs them. The names of parameters have the case of their definition.
* A reference to a different workbook keeps the index of the file, e.g. ``=[1]Sheet1!A1``. Excel shows the name of the
  workbook.

Regular expressions
===================

``REGEXTEST``, ``REGEXEXTRACT`` and ``REGEXREPLACE`` use the syntax of PCRE2, as Excel does. The calculation changes
the pattern to a pattern of .NET.

* These items have no equivalent, so the result is ``#VALUE!``: a call of a group (``(?1)``, ``(?R)``), a condition for
  such a call (``(?(R)a|b)``, ``(?(DEFINE)a)``), a verb (``(*SKIP)``), a branch reset (``(?|a|b)``), groups with the same
  name (``(?J)``), ``\X`` and ``\C``. The properties ``\p{…}`` can only be a category, ``Any``, ``L&``, ``Xan``, ``Xps``,
  ``Xsp`` or ``Xwd``, not a script (``\p{Han}``).
* The replacement text can have groups (``$1``, ``${name}``, ``\1``) and a change of the case (``\U``, ``\L``,
  ``\u``, ``\l``, ``\E``). Conditions such as ``${1:+a:b}`` give ``#VALUE!``.
* A search for one match has a limit of 1 second. The search in one text stops after at most 2 seconds. The result is
  then ``#VALUE!``. Excel has a limit for the number of steps.
* The preparation of a pattern has no time limit, and a cancellation does not stop it. A pattern with 32,767 characters
  needs approximately 1 second or less. The calculation keeps the last patterns of the formulas
  for the next cells. Their patterns of .NET have at most 2 million characters in total.
* The pattern of .NET is longer than the pattern of the formula. If it has more than 500,000 characters, the result is
  ``#VALUE!``. The limit for a usual text is approximately 2,800 times ``\S`` or 12,000 times ``\w``. For a text with an
  emoji, it is 2,700 times ``\b``.
* The quantifier ``{,2}`` is the same as ``{0,2}``. Spaces and tabs can be before and after its numbers.
* The language of the workbook does not change the result.

References to a different workbook
==================================

A file can have formulas with references to a different workbook, e.g. ``[1]Sheet1!A1``. The number is the position of the
link in the file. The file also has the values of the used cells at the last update of the link. ClosedXML calculates with
these values. It does not open the different workbook.

* The functions follow Excel with a closed different workbook. ``AVERAGEIF``, ``AVERAGEIFS``, ``COUNTIF``, ``COUNTIFS``,
  ``MAXIFS``, ``MINIFS``, ``OFFSET``, ``SUMIF``, ``SUMIFS`` and the database functions give ``#VALUE!``.
  ``CELL``, ``FORMULATEXT`` and ``ISFORMULA`` give ``#N/A``. ``INDIRECT`` gives ``#REF!`` for
  a text such as ``[1]Sheet1!A1``.
* A cell without a value in the file is blank. If Excel could not update the sheet, it is ``#REF!``.
* A name of the different workbook works, if it refers to one range, e.g. ``[1]!Rate``.
* A formula throws ``NotImplementedException``, if the file does not have the link, the sheet, the values of the sheet or the
  name. It also throws it, if a value of the sheet is not readable. Other causes are a name that does not refer to one range and
  a link to data of a different program (DDE and OLE).
* If the link has a sheet name that Excel does not accept, all formulas with the link throw ``NotImplementedException``. An
  example is a name with more than 31 characters.
* ``IXLWorksheet.EvaluateFormula`` gives the values of a reference to a different workbook, not a range.
* A load reads the values of all links, because it closes the file at its end. So a file with many values of a different workbook
  needs more time and memory.
* A structured reference to a table of the different workbook is ``#REF!``.
* A copy of a formula to a different ``XLWorkbook`` keeps its file. The formula gets the number that the target has for the same
  file. If the target does not have the file, the copy adds a link with its values.
* If both workbooks have the link, the target gets the missing values. A cell without a value in both workbooks is blank, also if
  Excel or ClosedXML could not read the sheet of the source. If ClosedXML can't read the values of the sheet of the target, the
  sheet gets no values. Then the copied formula throws ``NotImplementedException``.
* A sheet that only the link of the source has is after the last sheet in the link of the target. A reference to a range of sheets
  uses this order. So the copy of ``SUM([1]Jan:Mar!A1)`` can use other sheets.
* The path of a link can be relative to the folder of its workbook. If the target is in a different folder or has no file, the
  new link has the absolute path. ClosedXML does not know the folder of a workbook that it loads from a stream. If the source has no
  known folder, the copy compares and keeps the text of the path. So load both workbooks from files, if their paths are relative.
* A save keeps the text of a relative path. So a save to a different folder changes the file of the link.
* A copy of a formula also keeps a link to data of a different program (DDE and OLE). If the target does not have an equal link,
  the copy adds the link with its last values. Two links with different last values are not equal, so the target can get two
  links to the same data.
* If ClosedXML can't read a link or a workbook link has no file, a copy of the formula keeps the old number. If the target has
  a link with this number, the formula uses that link.
* In a new file, ClosedXML can't write a link that it can't read and the links after it. An example is a workbook from
  ``XLWorkbook.OpenFromTemplate``. A formula with such a link then has no file.

Data table
==========

A data table ("What-if analysis") has the results of a formula for different values of one or two input cells. ClosedXML
reads, calculates and writes data tables. It has no method that creates one.

* The calculation does not change the input cells.
* The calculation uses the input value in each formula between the input cell and the formula of the table.
* A formula with a random number has a different result for each input value. So a simulation can use a blank input cell.
* The calculation mode "Automatic except for data tables" has no effect in ClosedXML.
* If the input cell is in the range of an array formula with more than one cell, each cell of the table is ``#REF!``. This also
  applies to a dynamic array formula.
* If the input cell was deleted, the values above the table or beside it have no effect.
* A data table that needs the results of a different data table throws ``NotImplementedException``, if the input cell can
  change these results. The cells below and to the right of a dynamic array formula can change with its spill range. So a
  different data table in these cells also causes the exception, if the input cell changes the dynamic array formula.
* The same exception occurs if the different data table uses a random number, ``INDIRECT`` or ``OFFSET``.
* If two dynamic array formulas need the same cell only for an input value, the calculation throws the same exception. In
  Excel, the order of the calculation selects the formula that gets the cell.
* A change of a cell that the table uses makes the table dirty, also after a load. If the table throws, a read of a different
  dirty formula can also throw, as for each formula that ClosedXML cannot calculate. ``RecalculateAllFormulas(failed)`` does
  not throw for such a table.
