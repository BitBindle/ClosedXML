*********
Functions
*********

ClosedXML can evaluate formula functions. 

.. note::
   Excel has a a list of functions that are defined in ISO-29500 and newer
   ones that were added in some subsequent version (future functions).
   The future functions generally have a prefix ``_xlfn``. The prefix is hidden
   in the GUI, but is present in the file (e.g. ``_xlfn.CONCAT(A1:A2)`` is
   displayed as a ``=CONCAT(A1:B1)`` in the Excel).
   
   The cell formula that uses a future functions that were added in later
   version of Excel must use a correct name of a function, including the prefix.

   Version 0.105 and newer automatically translates future function names in
   formulas:

   .. code-block:: csharp

      // Formula setters automatically translate future functions
      // to correct prefixed names from version 0.105 onward.
      ws.Cell(1,1).FormulaA1 = "CONCAT(A1:A2)";
      Assert.AreEqual("_xlfn.CONCAT(A1:A2)", ws.Cell(1,1).FormulaA1);

   For pre-0.105 versions, user must use correct name in formulas:

   .. code-block:: csharp

      ws.Cell(1,1).FormulaA1 = "_xlfn.CONCAT(A1:A2)";

   **Excel won't recognize future functions without a prefix!** It will try
   to match the function, but won't find anything and it will display
   a ``#NAME?`` error.

   See the `list of future functions <https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5d1b6d44-6fc1-4ecd-8fef-0b27406cc2bf>`_


.. note::
   ClosedXML doesn't calculate and save values of a formula cells by default.
   The saved cell contains only formula and when the file is opened in the Excel,
   it recalculates values of formulas.
   
   You can save values by setting ``SaveOptions.EvaluateFormulasBeforeSaving``
   to ``true`` and passing the options to the ``XLWorkbook.SaveAs`` or
   ``XLWorkbook.Save`` method.
   
   Workbook without formula values can exhibit slighly odd behavior in some cases:
   
   * ``IXLCell.Style.Alignment.WrapText`` doesn't correctly auto-size cell height
     when opened in Excel (#1833).

.. note::
   The database functions, for example ``DSUM``, do not calculate a criterion that is a formula.
   Below a label that the database does not have, the result is then ``#VALUE!``. Excel calculates such a criterion
   for each record.

   A value without a formula below such a label is a condition, as in Excel. A number that is not 0,
   ``TRUE`` and the text ``TRUE`` select each record. All other values select no record. A blank cell is not a condition.
   An empty text below a label of the database selects the records with a text in this column.

.. note::
   A hide of a row does not mark ``SUBTOTAL`` with the numbers 101 to 111 as dirty. The same
   applies to ``AGGREGATE`` with the options 1, 3, 5 and 7. Call ``IXLWorkbook.MarkDependentsDirty``
   after the hide.

.. note::
   The second argument of ``ROMAN`` can be a logical value. ``TRUE`` gives the classic form
   and ``FALSE`` gives the simplified form.

.. note::
   The functions for bytes are ``FINDB``, ``LEFTB``, ``LENB``, ``MIDB``, ``REPLACEB``, ``RIGHTB`` and ``SEARCHB``.
   They count each character as one byte, for each culture. So they have the same result as ``FIND``, ``LEFT``,
   ``LEN``, ``MID``, ``REPLACE``, ``RIGHT`` and ``SEARCH``. Excel does the same, unless its default language is
   Japanese, Chinese or Korean. In these languages, Excel counts some characters as two bytes.

.. note::
   The engineering functions for complex numbers, for example ``IMSUM``, use the decimal separator of the
   current culture. A part of the result has 15 digits. It has an exponent only if it needs more than 21 digits
   before the decimal separator or more than 19 digits after it. A part of 2.2250738585072014E-308 or less is
   ``0``, or ``-0`` if it is negative. A part of a text has the limits of ``VALUE``, so ``IMREAL("1.5E308")`` is ``#NUM!``.

   A part of a text can be each text that an argument accepts as a number, e.g. a percentage or a date. So
   ``IMREAL("50%")`` is ``0.5``. A part can't have a tab or a line break. The first ``+`` or ``-`` after the first character is the sign between the two
   parts, if it is not in an exponent. Because of this, ``IMREAL("2020-01-16i")`` is ``2020``, and the rest of the text is the date of the
   imaginary part. The letter ``e`` in the first part must start an exponent, so ``IMREAL("Feb 1")`` is ``#NUM!``.

   A part that is the largest number or that is not finite gives ``#NUM!``. There are three exceptions for a part that is
   not finite. ``IMPRODUCT`` gives ``#VALUE!``. ``IMSUM`` gives ``#VALUE!`` if a text is the number that makes the sum too
   large. ``IMSUB`` uses ``0`` for this part.

   ``IMCOT``, ``IMCSC``, ``IMSEC`` and ``IMTAN`` give ``#NUM!`` for a real part of 134 217 728 or more, as ``SIN`` does.
   ``IMCOS`` and ``IMSIN`` give it for a real part above 134 217 727. The sign has no effect on these limits.
   There are two exceptions. ``IMCOT`` of a real number then gives ``0``. If the imaginary part is also large, ``IMCSC`` and ``IMSEC``
   give ``0``, and ``IMCOT`` and ``IMTAN`` give ``i`` or ``-i``.

.. note::
   The order of a Bessel function, for example ``BESSELJ``, can't be more than 10 000 000. The result is then
   ``#NUM!``.

.. note::
   ``FILTERXML`` reads the XML and the XPath 1.0 expression only from its arguments. It has these rules:

   * A document type (``<!DOCTYPE>``) is not permitted. The result is then ``#VALUE!``. So the function never reads a
     file or a URL.
   * The expression can use the prefixes that the XML declares. A name without a prefix also selects the elements of
     the default namespace, and ``namespace-uri()`` of such an element is an empty text. So a prefix with the same
     namespace does not select such an element. A prefix with two different namespaces in the XML gives ``#VALUE!``.
   * A text that a formula can read as a number, a date or a time in the current culture is a number. The texts ``TRUE``
     and ``FALSE`` are logical values. The other texts stay texts.
   * The value of a namespace node is the name of the namespace. The namespace of the prefix ``xml`` is the first one of each
     element.
   * The value of an element is its own text, without the text of its child elements. An element without its own text
     has the value ``#VALUE!``.
   * The result is ``#VALUE!`` if the expression reads more than 16 777 216 characters of long texts. A cancellation
     stops the evaluation of the expression.
   * The result is also ``#VALUE!`` if the evaluation can store more than 2 000 000 nodes. For the largest XML text,
     this permits an expression with approximately 100 of the characters ``/``, ``[``, ``|`` and ``:``. These nodes do
     not count for ``LoadOptions.MaxCalculationMemoryBytes``.

.. note::
   ``CELL`` accepts only the English names of the information types. The function has these limits:

   * Without the second argument, the result is ``#N/A``. Excel uses the selected cell of its window.
   * ``"filename"`` gives the path that the workbook was loaded from or saved to. It is an empty text for a new
     workbook and for a workbook from a stream.
   * A save calculates the formula before the workbook has the new file name. So the saved file has the result for
     the previous name. A load keeps the result of the file.
   * A change of a format or of a column width does not calculate the formula again. Call
     ``XLWorkbook.RecalculateAllFormulas``.

.. note::
   ``INFO`` supports ``"numfile"``, ``"recalc"``, ``"mode"``, ``"osreturncode"`` and ``"release"``. The value of ``"numfile"`` is
   the number of sheets in the workbook. The value of ``"release"`` is ``16.0``. The other types describe the Excel application or its computer, for
   example ``"directory"`` and ``"system"``. Their result is ``#N/A``.

.. note::
   The cube functions and ``RTD`` need a data source outside of the workbook. The calculation has no access to it, so their result is ``#N/A``.
   Excel has the same result if it can't find the connection or the program. An error in an argument has priority. A load of a file
   keeps the results of the file until the next calculation of the formula.

Standard functions
##################

.. flat-table:: Standard function implementation status
   :header-rows: 1

   * - Category
     - Function
     - Implemented

   * - :rspan:`6` Cube
     - CUBEKPIMEMBER
     - **Yes**

   * - CUBEMEMBER
     - **Yes**

   * - CUBEMEMBERPROPERTY
     - **Yes**

   * - CUBERANKEDMEMBER
     - **Yes**

   * - CUBESET
     - **Yes**

   * - CUBESETCOUNT
     - **Yes**

   * - CUBEVALUE
     - **Yes**

   * - :rspan:`11` Database
     - DAVERAGE
     - **Yes**

   * - DCOUNT
     - **Yes**

   * - DCOUNTA
     - **Yes**

   * - DGET
     - **Yes**

   * - DMAX
     - **Yes**

   * - DMIN
     - **Yes**

   * - DPRODUCT
     - **Yes**

   * - DSTDEV
     - **Yes**

   * - DSTDEVP
     - **Yes**

   * - DSUM
     - **Yes**

   * - DVAR
     - **Yes**

   * - DVARP
     - **Yes**

   * - :rspan:`22` Date and Time
     - DATE
     - **Yes**

   * - DATEDIF
     - **Yes**

   * - DATEVALUE
     - **Yes**

   * - DAY
     - **Yes**

   * - DAYS360
     - **Yes**

   * - EDATE
     - **Yes**

   * - EOMONTH
     - **Yes**

   * - HOUR
     - **Yes**

   * - MINUTE
     - **Yes**

   * - MONTH
     - **Yes**

   * - NETWORKDAYS
     - **Yes**

   * - NETWORKDAYS.INTL
     - **Yes**

   * - NOW
     - **Yes**

   * - SECOND
     - **Yes**

   * - TIME
     - **Yes**

   * - TIMEVALUE
     - **Yes**

   * - TODAY
     - **Yes**

   * - WEEKDAY
     - **Yes**

   * - WEEKNUM
     - **Yes**

   * - WORKDAY
     - **Yes**

   * - WORKDAY.INTL
     - **Yes**

   * - YEAR
     - **Yes**

   * - YEARFRAC
     - **Yes**

   * - :rspan:`38` Engineering
     - BESSELI
     - **Yes**

   * - BESSELJ
     - **Yes**

   * - BESSELK
     - **Yes**

   * - BESSELY
     - **Yes**

   * - BIN2DEC
     - **Yes**

   * - BIN2HEX
     - **Yes**

   * - BIN2OCT
     - **Yes**

   * - COMPLEX
     - **Yes**

   * - CONVERT
     - **Yes**

   * - DEC2BIN
     - **Yes**

   * - DEC2HEX
     - **Yes**

   * - DEC2OCT
     - **Yes**

   * - DELTA
     - **Yes**

   * - ERF
     - **Yes**

   * - ERFC
     - **Yes**

   * - GESTEP
     - **Yes**

   * - HEX2BIN
     - **Yes**

   * - HEX2DEC
     - **Yes**

   * - HEX2OCT
     - **Yes**

   * - IMABS
     - **Yes**

   * - IMAGINARY
     - **Yes**

   * - IMARGUMENT
     - **Yes**

   * - IMCONJUGATE
     - **Yes**

   * - IMCOS
     - **Yes**

   * - IMDIV
     - **Yes**

   * - IMEXP
     - **Yes**

   * - IMLN
     - **Yes**

   * - IMLOG10
     - **Yes**

   * - IMLOG2
     - **Yes**

   * - IMPOWER
     - **Yes**

   * - IMPRODUCT
     - **Yes**

   * - IMREAL
     - **Yes**

   * - IMSIN
     - **Yes**

   * - IMSQRT
     - **Yes**

   * - IMSUB
     - **Yes**

   * - IMSUM
     - **Yes**

   * - OCT2BIN
     - **Yes**

   * - OCT2DEC
     - **Yes**

   * - OCT2HEX
     - **Yes**

   * - :rspan:`52` Financial
     - ACCRINT
     - **Yes**

   * - ACCRINTM
     - **Yes**

   * - AMORDEGRC
     - **Yes**

   * - AMORLINC
     - **Yes**

   * - COUPDAYBS
     - **Yes**

   * - COUPDAYS
     - **Yes**

   * - COUPDAYSNC
     - **Yes**

   * - COUPNCD
     - **Yes**

   * - COUPNUM
     - **Yes**

   * - COUPPCD
     - **Yes**

   * - CUMIPMT
     - **Yes**

   * - CUMPRINC
     - **Yes**

   * - DB
     - **Yes**

   * - DDB
     - **Yes**

   * - DISC
     - **Yes**

   * - DOLLARDE
     - **Yes**

   * - DOLLARFR
     - **Yes**

   * - DURATION
     - **Yes**

   * - EFFECT
     - **Yes**

   * - FV
     - YES

   * - FVSCHEDULE
     - **Yes**

   * - INTRATE
     - **Yes**

   * - IPMT
     - YES

   * - IRR
     - **Yes**

   * - ISPMT
     - **Yes**

   * - MDURATION
     - **Yes**

   * - MIRR
     - **Yes**

   * - NOMINAL
     - **Yes**

   * - NPER
     - **Yes**

   * - NPV
     - **Yes**

   * - ODDFPRICE
     - **Yes**

   * - ODDFYIELD
     - **Yes**

   * - ODDLPRICE
     - **Yes**

   * - ODDLYIELD
     - **Yes**

   * - PMT
     - **Yes**

   * - PPMT
     - **Yes**

   * - PRICE
     - **Yes**

   * - PRICEDISC
     - **Yes**

   * - PRICEMAT
     - **Yes**

   * - PV
     - **Yes**

   * - RATE
     - **Yes**

   * - RECEIVED
     - **Yes**

   * - SLN
     - **Yes**

   * - SYD
     - **Yes**

   * - TBILLEQ
     - **Yes**

   * - TBILLPRICE
     - **Yes**

   * - TBILLYIELD
     - **Yes**

   * - VDB
     - **Yes**

   * - XIRR
     - **Yes**

   * - XNPV
     - **Yes**

   * - YIELD
     - **Yes**

   * - YIELDDISC
     - **Yes**

   * - YIELDMAT
     - **Yes**

   * - :rspan:`16` Information
     - CELL
     - **Yes**

   * - ERROR.TYPE
     - **YES**

   * - INFO
     - **Yes**

   * - ISBLANK
     - **YES**

   * - ISERR
     - **YES**

   * - ISERROR
     - **YES**

   * - ISEVEN
     - **YES**

   * - ISLOGICAL
     - **YES**

   * - ISNA
     - **YES**

   * - ISNONTEXT
     - **YES**

   * - ISNUMBER
     - **YES**

   * - ISODD
     - **YES**

   * - ISREF
     - **YES**

   * - ISTEXT
     - **YES**

   * - N
     - **YES**

   * - NA
     - **YES**

   * - TYPE
     - **YES**

   * - :rspan:`6` Logical
     - AND
     - **YES**

   * - FALSE
     - **YES**

   * - IF
     - **YES**

   * - IFERROR
     - **YES**

   * - NOT
     - **YES**

   * - OR
     - **YES**

   * - TRUE
     - **YES**

   * - :rspan:`17` Lookup and Reference
     - ADDRESS
     - **YES**

   * - AREAS
     - **Yes**

   * - CHOOSE
     - **YES**

   * - COLUMN
     - **YES**

   * - COLUMNS
     - **YES**

   * - GETPIVOTDATA
     - **YES**

   * - HLOOKUP
     - **YES**

   * - HYPERLINK
     - **YES**

   * - INDEX
     - **YES**

   * - INDIRECT
     - **YES**

   * - LOOKUP
     - **YES**

   * - MATCH
     - **YES**

   * - OFFSET
     - **YES**

   * - ROW
     - **YES**

   * - ROWS
     - **YES**

   * - RTD
     - **Yes**

   * - TRANSPOSE
     - **Yes**

   * - VLOOKUP
     - **YES**

   * - :rspan:`61` Math and Trig
     - ABS
     - **YES**

   * - ACOS
     - **YES**

   * - ACOSH
     - **YES**

   * - ASIN
     - **YES**

   * - ASINH
     - **YES**

   * - ATAN
     - **YES**

   * - ATAN2
     - **YES**

   * - ATANH
     - **YES**

   * - CEILING
     - **YES**

   * - COMBIN
     - **YES**

   * - COS
     - **YES**

   * - COSH
     - **YES**

   * - DEGREES
     - **YES**

   * - ECMA.CEILING
     - **Yes**

   * - EVEN
     - **YES**

   * - EXP
     - **YES**

   * - FACT
     - **YES**

   * - FACTDOUBLE
     - **YES**

   * - FLOOR
     - **YES**

   * - GCD
     - **YES**

   * - INT
     - **YES**

   * - ISO.CEILING
     - **Yes**

   * - LCM
     - **YES**

   * - LN
     - **YES**

   * - LOG
     - **YES**

   * - LOG10
     - **YES**

   * - MDETERM
     - **YES**

   * - MINVERSE
     - **YES**

   * - MMULT
     - **YES**

   * - MOD
     - **YES**

   * - MROUND
     - **YES**

   * - MULTINOMIAL
     - **YES**

   * - ODD
     - **YES**

   * - PI
     - **YES**

   * - POWER
     - **YES**

   * - PRODUCT
     - **YES**

   * - QUOTIENT
     - **YES**

   * - RADIANS
     - **YES**

   * - RAND
     - **YES**

   * - RANDBETWEEN
     - **YES**

   * - ROMAN
     - **YES**

   * - ROUND
     - **YES**

   * - ROUNDDOWN
     - **YES**

   * - ROUNDUP
     - **YES**

   * - SERIESSUM
     - **YES**

   * - SIGN
     - **YES**

   * - SIN
     - **YES**

   * - SINH
     - **YES**

   * - SQRT
     - **YES**

   * - SQRTPI
     - **YES**

   * - SUBTOTAL
     - **YES**

   * - SUM
     - **YES**

   * - SUMIF
     - **YES**

   * - SUMIFS
     - **YES**

   * - SUMPRODUCT
     - **YES**

   * - SUMSQ
     - **YES**

   * - SUMX2MY2
     - **YES**

   * - SUMX2PY2
     - **YES**

   * - SUMXMY2
     - **YES**

   * - TAN
     - **YES**

   * - TANH
     - **YES**

   * - TRUNC
     - **YES**

   * - :rspan:`82` Statistical
     - AVEDEV
     - **YES**

   * - AVERAGE
     - **YES**

   * - AVERAGEA
     - **YES**

   * - AVERAGEIF
     - **Yes**

   * - AVERAGEIFS
     - **Yes**

   * - BETADIST
     - **Yes**

   * - BETAINV
     - **Yes**

   * - BINOMDIST
     - **Yes**

   * - CHIDIST
     - **Yes**

   * - CHIINV
     - **Yes**

   * - CHITEST
     - **Yes**

   * - CONFIDENCE
     - **Yes**

   * - CORREL
     - **Yes**

   * - COUNT
     - **YES**

   * - COUNTA
     - **YES**

   * - COUNTBLANK
     - **YES**

   * - COUNTIF
     - **YES**

   * - COUNTIFS
     - **YES**

   * - COVAR
     - **Yes**

   * - CRITBINOM
     - **Yes**

   * - DEVSQ
     - **YES**

   * - EXPONDIST
     - **Yes**

   * - FDIST
     - **Yes**

   * - FINV
     - **Yes**

   * - FISHER
     - **YES**

   * - FISHERINV
     - **Yes**

   * - FORECAST
     - **Yes**

   * - FREQUENCY
     - **Yes**

   * - FTEST
     - **Yes**

   * - GAMMADIST
     - **Yes**

   * - GAMMAINV
     - **Yes**

   * - GAMMALN
     - **Yes**

   * - GEOMEAN
     - **YES**

   * - GROWTH
     - **Yes**

   * - HARMEAN
     - **Yes**

   * - HYPGEOMDIST
     - **Yes**

   * - INTERCEPT
     - **Yes**

   * - KURT
     - **Yes**

   * - LARGE
     - **Yes**

   * - LINEST
     - **Yes**

   * - LOGEST
     - **Yes**

   * - LOGINV
     - **Yes**

   * - LOGNORMDIST
     - **Yes**

   * - MAX
     - **YES**

   * - MAXA
     - **YES**

   * - MEDIAN
     - **YES**

   * - MIN
     - **YES**

   * - MINA
     - **YES**

   * - MODE
     - **YES**

   * - NEGBINOMDIST
     - **Yes**

   * - NORMDIST
     - **Yes**

   * - NORMINV
     - **Yes**

   * - NORMSDIST
     - **Yes**

   * - NORMSINV
     - **Yes**

   * - PEARSON
     - **Yes**

   * - PERCENTILE
     - **Yes**

   * - PERCENTRANK
     - **Yes**

   * - PERMUT
     - **Yes**

   * - POISSON
     - **YES**

   * - PROB
     - **Yes**

   * - QUARTILE
     - **Yes**

   * - RANK
     - **Yes**

   * - RSQ
     - **Yes**

   * - SKEW
     - **Yes**

   * - SLOPE
     - **Yes**

   * - SMALL
     - **YES**

   * - STANDARDIZE
     - **Yes**

   * - STDEV
     - **YES**

   * - STDEVA
     - **YES**

   * - STDEVP
     - **YES**

   * - STDEVPA
     - **YES**

   * - STEYX
     - **Yes**

   * - TDIST
     - **Yes**

   * - TINV
     - **Yes**

   * - TREND
     - **Yes**

   * - TRIMMEAN
     - **Yes**

   * - TTEST
     - **Yes**

   * - VAR
     - **YES**

   * - VARA
     - **YES**

   * - VARP
     - **YES**

   * - VARPA
     - **YES**

   * - WEIBULL
     - **Yes**

   * - ZTEST
     - **Yes**

   * - :rspan:`35` Text and Data
     - ASC
     - **YES**

   * - BAHTTEXT
     - **Yes**

   * - CHAR
     - **YES**

   * - CLEAN
     - **YES**

   * - CODE
     - **YES**

   * - CONCATENATE
     - **YES**

   * - DBCS
     - **Yes**

   * - DOLLAR
     - **YES**

   * - EXACT
     - **YES**

   * - FIND
     - **YES**

   * - FINDB
     - **Yes**

   * - FIXED
     - **YES**

   * - JIS
     - **Yes**

   * - LEFT
     - **YES**

   * - LEFTB
     - **Yes**

   * - LEN
     - **YES**

   * - LENB
     - **Yes**

   * - LOWER
     - **YES**

   * - MID
     - **YES**

   * - MIDB
     - **Yes**

   * - PHONETIC
     - **Yes**

   * - PROPER
     - **YES**

   * - REPLACE
     - **YES**

   * - REPLACEB
     - **Yes**

   * - REPT
     - **YES**

   * - RIGHT
     - **YES**

   * - RIGHTB
     - **Yes**

   * - SEARCH
     - **YES**

   * - SEARCHB
     - **Yes**

   * - SUBSTITUTE
     - **YES**

   * - T
     - **YES**

   * - TEXT
     - **YES**

   * - TRIM
     - **YES**

   * - UPPER
     - **YES**

   * - USDOLLAR
     - **YES**

   * - VALUE
     - **YES**


Future functions
################

.. flat-table:: Future functions
   :header-rows: 1

   * - Category
     - Function
     - Implemented

   * - :rspan:`1` Date and Time
     - _xlfn.DAYS
     - **Yes**

   * - _xlfn.ISOWEEKNUM
     - **Yes**

   * - :rspan:`14` Engineering
     - _xlfn.BITAND
     - **Yes**

   * - _xlfn.BITLSHIFT
     - **Yes**

   * - _xlfn.BITOR
     - **Yes**

   * - _xlfn.BITRSHIFT
     - **Yes**

   * - _xlfn.BITXOR
     - **Yes**

   * - _xlfn.ERF.PRECISE
     - **Yes**

   * - _xlfn.ERFC.PRECISE
     - **Yes**

   * - _xlfn.IMCOSH
     - **Yes**

   * - _xlfn.IMCOT
     - **Yes**

   * - _xlfn.IMCSC
     - **Yes**

   * - _xlfn.IMCSCH
     - **Yes**

   * - _xlfn.IMSEC
     - **Yes**

   * - _xlfn.IMSECH
     - **Yes**

   * - _xlfn.IMSINH
     - **Yes**

   * - _xlfn.IMTAN
     - **Yes**

   * - :rspan:`1` Financial
     - _xlfn.PDURATION
     - **Yes**

   * - _xlfn.RRI
     - **Yes**

   * - :rspan:`2` Information
     - _xlfn.ISFORMULA
     - **Yes**

   * - _xlfn.SHEET
     - **Yes**

   * - _xlfn.SHEETS
     - **Yes**

   * - :rspan:`12` Logical
     - _xlfn.BYCOL
     - **Yes**

   * - _xlfn.BYROW
     - **Yes**

   * - _xlfn.IFNA
     - **Yes**

   * - _xlfn.IFS
     - **Yes**

   * - _xlfn.ISOMITTED
     - **Yes**

   * - _xlfn.LAMBDA
     - **Yes**

   * - _xlfn.LET
     - **Yes**

   * - _xlfn.MAKEARRAY
     - **Yes**

   * - _xlfn.MAP
     - **Yes**

   * - _xlfn.REDUCE
     - **Yes**

   * - _xlfn.SCAN
     - **Yes**

   * - _xlfn.SWITCH
     - **Yes**

   * - _xlfn.XOR
     - **Yes**

   * - :rspan:`1` Lookup and Reference
     - _xlfn.FORMULATEXT
     - **Yes**

   * - _xlfn.SINGLE
     - **Yes**

   * - :rspan:`21` Lookup and Reference
     - _xlfn.ANCHORARRAY
     - **Yes**

   * - _xlfn.CHOOSECOLS
     - **Yes**

   * - _xlfn.CHOOSEROWS
     - **Yes**

   * - _xlfn.DROP
     - **Yes**

   * - _xlfn.EXPAND
     - **Yes**

   * - _xlfn._xlws.FILTER
     - **Yes**

   * - _xlfn.GROUPBY
     - **Yes**

   * - _xlfn.HSTACK
     - **Yes**

   * - _xlfn.PIVOTBY
     - **Yes**

   * - _xlfn.SEQUENCE
     - **Yes**

   * - _xlfn._xlws.SORT
     - **Yes**

   * - _xlfn.SORTBY
     - **Yes**

   * - _xlfn.TAKE
     - **Yes**

   * - _xlfn.TOCOL
     - **Yes**

   * - _xlfn.TOROW
     - **Yes**

   * - _xlfn.TRIMRANGE
     - **Yes**

   * - _xlfn._TRO_ALL
     - **Yes**

   * - _xlfn._TRO_LEADING
     - **Yes**

   * - _xlfn._TRO_TRAILING
     - **Yes**

   * - _xlfn.UNIQUE
     - **Yes**

   * - _xlfn.VSTACK
     - **Yes**

   * - _xlfn.WRAPCOLS
     - **Yes**

   * - _xlfn.WRAPROWS
     - **Yes**

   * - _xlfn.XLOOKUP
     - **Yes**

   * - _xlfn.XMATCH
     - **Yes**

   * - :rspan:`19` Math and Trig
     - _xlfn.ACOT
     - **Yes**

   * - _xlfn.ACOTH
     - **Yes**

   * - _xlfn.AGGREGATE
     - **Yes**

   * - _xlfn.ARABIC
     - **Yes**

   * - _xlfn.BASE
     - **Yes**

   * - _xlfn.CEILING.MATH
     - **Yes**

   * - _xlfn.CEILING.PRECISE
     - **Yes**

   * - _xlfn.COMBINA
     - **Yes**

   * - _xlfn.COT
     - **Yes**

   * - _xlfn.COTH
     - **Yes**

   * - _xlfn.CSC
     - **Yes**

   * - _xlfn.CSCH
     - **Yes**

   * - _xlfn.DECIMAL
     - **Yes**

   * - _xlfn.FLOOR.MATH
     - **Yes**

   * - _xlfn.FLOOR.PRECISE
     - **Yes**

   * - _xlfn.MUNIT
     - **Yes**

   * - _xlfn.PERCENTOF
     - **Yes**

   * - _xlfn.RANDARRAY
     - **Yes**

   * - _xlfn.SEC
     - **Yes**

   * - _xlfn.SECH
     - **Yes**

   * - :rspan:`61` Statistical
     - _xlfn.BETA.DIST
     - **Yes**

   * - _xlfn.BETA.INV
     - **Yes**

   * - _xlfn.BINOM.DIST
     - **Yes**

   * - _xlfn.BINOM.DIST.RANGE
     - **Yes**

   * - _xlfn.BINOM.INV
     - **Yes**

   * - _xlfn.CHISQ.DIST
     - **Yes**

   * - _xlfn.CHISQ.DIST.RT
     - **Yes**

   * - _xlfn.CHISQ.INV
     - **Yes**

   * - _xlfn.CHISQ.INV.RT
     - **Yes**

   * - _xlfn.CHISQ.TEST
     - **Yes**

   * - _xlfn.CONFIDENCE.NORM
     - **Yes**

   * - _xlfn.CONFIDENCE.T
     - **Yes**

   * - _xlfn.COVARIANCE.P
     - **Yes**

   * - _xlfn.COVARIANCE.S
     - **Yes**

   * - _xlfn.EXPON.DIST
     - **Yes**

   * - _xlfn.F.DIST
     - **Yes**

   * - _xlfn.F.DIST.RT
     - **Yes**

   * - _xlfn.F.INV
     - **Yes**

   * - _xlfn.F.INV.RT
     - **Yes**

   * - _xlfn.F.TEST
     - **Yes**

   * - _xlfn.FORECAST.ETS
     - **Yes**

   * - _xlfn.FORECAST.ETS.CONFINT
     - **Yes**

   * - _xlfn.FORECAST.ETS.SEASONALITY
     - **Yes**

   * - _xlfn.FORECAST.ETS.STAT
     - **Yes**

   * - _xlfn.FORECAST.LINEAR
     - **Yes**

   * - _xlfn.GAMMA
     - **Yes**

   * - _xlfn.GAMMA.DIST
     - **Yes**

   * - _xlfn.GAMMA.INV
     - **Yes**

   * - _xlfn.GAMMALN.PRECISE
     - **Yes**

   * - _xlfn.GAUSS
     - **Yes**

   * - _xlfn.HYPGEOM.DIST
     - **Yes**

   * - _xlfn.LOGNORM.DIST
     - **Yes**

   * - _xlfn.LOGNORM.INV
     - **Yes**

   * - _xlfn.MAXIFS
     - **Yes**

   * - _xlfn.MINIFS
     - **Yes**

   * - _xlfn.MODE.MULT
     - **Yes**

   * - _xlfn.MODE.SNGL
     - **Yes**

   * - _xlfn.NEGBINOM.DIST
     - **Yes**

   * - _xlfn.NORM.DIST
     - **Yes**

   * - _xlfn.NORM.INV
     - **Yes**

   * - _xlfn.NORM.S.DIST
     - **Yes**

   * - _xlfn.NORM.S.INV
     - **Yes**

   * - _xlfn.PERCENTILE.EXC
     - **Yes**

   * - _xlfn.PERCENTILE.INC
     - **Yes**

   * - _xlfn.PERCENTRANK.EXC
     - **Yes**

   * - _xlfn.PERCENTRANK.INC
     - **Yes**

   * - _xlfn.PERMUTATIONA
     - **Yes**

   * - _xlfn.PHI
     - **Yes**

   * - _xlfn.POISSON.DIST
     - **Yes**

   * - _xlfn.QUARTILE.EXC
     - **Yes**

   * - _xlfn.QUARTILE.INC
     - **Yes**

   * - _xlfn.RANK.AVG
     - **Yes**

   * - _xlfn.RANK.EQ
     - **Yes**

   * - _xlfn.SKEW.P
     - **Yes**

   * - _xlfn.STDEV.P
     - **Yes**

   * - _xlfn.STDEV.S
     - **Yes**

   * - _xlfn.T.DIST
     - **Yes**

   * - _xlfn.T.DIST.2T
     - **Yes**

   * - _xlfn.T.DIST.RT
     - **Yes**

   * - _xlfn.T.INV
     - **Yes**

   * - _xlfn.T.INV.2T
     - **Yes**

   * - _xlfn.T.TEST
     - **Yes**

   * - _xlfn.VAR.P
     - **Yes**

   * - _xlfn.VAR.S
     - **Yes**

   * - _xlfn.WEIBULL.DIST
     - **Yes**

   * - _xlfn.Z.TEST
     - **Yes**

   * - :rspan:`14` Text and Data
     - _xlfn.ARRAYTOTEXT
     - **Yes**

   * - _xlfn.CONCAT
     - **Yes**

   * - _xlfn.ENCODEURL
     - **Yes**

   * - _xlfn.FILTERXML
     - **Yes**

   * - _xlfn.NUMBERVALUE
     - **Yes**

   * - _xlfn.REGEXEXTRACT
     - **Yes**

   * - _xlfn.REGEXREPLACE
     - **Yes**

   * - _xlfn.REGEXTEST
     - **Yes**

   * - _xlfn.TEXTAFTER
     - **Yes**

   * - _xlfn.TEXTBEFORE
     - **Yes**

   * - _xlfn.TEXTJOIN
     - **Yes**

   * - _xlfn.TEXTSPLIT
     - **Yes**

   * - _xlfn.UNICHAR
     - **Yes**

   * - _xlfn.UNICODE
     - **Yes**

   * - _xlfn.VALUETOTEXT
     - **Yes**
