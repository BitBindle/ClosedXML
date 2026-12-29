using ClosedXML.Excel.CalcEngine.Exceptions;
using ClosedXML.Excel.Exceptions;
using System.Globalization;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Parser;
using System;
using System.Runtime.CompilerServices;
using System.Threading;
using ClosedXML.Excel.CalcEngine.Functions;

namespace ClosedXML.Excel.CalcEngine;

internal sealed class CalcContext
{
    private readonly IXLAddress? _formulaAddress;

    /// <summary>
    /// The context that counts the allocated bytes. A formula and the names that it uses have one limit.
    /// </summary>
    private readonly CalcContext _memoryOwner;

    private long _allocatedBytes;

    public CalcContext(XLCalcEngine calcEngine, CultureInfo culture, XLCell cell)
        : this(calcEngine, culture, cell.Worksheet.Workbook, cell.Worksheet, cell.Address)
    {
    }

    public CalcContext(XLCalcEngine calcEngine, CultureInfo culture, XLWorkbook? workbook, XLWorksheet? worksheet, IXLAddress? formulaAddress, bool recursive = false)
    {
        CalcEngine = calcEngine;
        Workbook = workbook;
        Worksheet = worksheet;
        _formulaAddress = formulaAddress;
        _memoryOwner = this;
        HasFormulaAddress = formulaAddress is not null;
        HasWorksheet = worksheet is not null;
        HasWorkbook = workbook is not null;
        IsRecursive = recursive;
        Culture = culture;

        // If workbook is null, the context is from XLWorkbook.EvaluateExpr. Ignore limits in such case.
        CancellationToken = workbook?.CancellationToken ?? CancellationToken.None;
        MaxCalculationMemoryBytes = workbook?.MaxCalculationMemoryBytes ?? 0;
        TimeProvider = workbook?.TimeProvider ?? TimeProvider.System;
        Use1904DateSystem = workbook?.Use1904DateSystem ?? false;
    }

    /// <summary>
    /// Create a context for the formula of a defined name.
    /// </summary>
    /// <param name="user">The context of the formula that uses the name. The name reads the cells with the same rules.</param>
    /// <param name="nameScope">The sheet of the name, or <c>null</c> for a name with the scope of the workbook.</param>
    internal CalcContext(CalcContext user, XLWorksheet? nameScope)
        : this(user.CalcEngine, user.Culture, user.Workbook, user.Worksheet, user._formulaAddress, user.IsRecursive)
    {
        _memoryOwner = user._memoryOwner;
        NameScope = nameScope;
        RecalculateSheetName = user.RecalculateSheetName;
        WhatIf = user.WhatIf;
        LambdaDepth = user.LambdaDepth;

        // The name has no cell, so an implicit intersection of an operand is not possible.
        HasFormulaAddress = false;
        IsArrayCalculation = true;
        IsArrayFormula = true;
    }

    // LEGACY: Remove once legacy functions are migrated
    internal XLCalcEngine CalcEngine => field ?? throw new MissingContextException();

    /// <summary>
    /// Worksheet of the cell the formula is calculating.
    /// </summary>
    public XLWorkbook Workbook => field ?? throw new MissingContextException();

    /// <summary>
    /// Worksheet of the cell the formula is calculating.
    /// </summary>
    public XLWorksheet Worksheet => field ?? throw new MissingContextException();

    /// <summary>
    /// Address of the calculated formula. For a formula of a defined name, it is the address of the formula that uses the name.
    /// </summary>
    public IXLAddress FormulaAddress => _formulaAddress ?? throw new MissingContextException();

    /// <summary>
    /// The sheet of the defined name whose formula is calculated. A name without a sheet in this formula is first a
    /// name of this sheet. It is <c>null</c> for a cell formula and for a name with the scope of the workbook.
    /// </summary>
    internal XLWorksheet? NameScope { get; }

    /// <summary>
    /// Is the formula calculated for a cell? E.g. a formula of a defined name isn't.
    /// </summary>
    internal bool HasFormulaAddress { get; }

    /// <summary>
    /// Does the formula have a worksheet? A formula of <see cref="XLWorkbook.EvaluateExpr"/> or of
    /// <see cref="XLWorkbook.Evaluate"/> doesn't. Such a formula can't use a defined name.
    /// </summary>
    internal bool HasWorksheet { get; }

    internal bool HasWorkbook { get; }

    /// <inheritdoc cref="FunctionNames.IsFunctionValue"/>
    internal bool IsFunctionValue(string name)
    {
        return FunctionNames.IsFunctionValue(name, HasWorkbook ? Workbook : null, NameScope ?? (HasWorksheet ? Worksheet : null));
    }

    /// <summary>
    /// The names of <c>LET</c> and the parameters of <c>LAMBDA</c> that the evaluated part of the formula can use.
    /// </summary>
    internal LocalNames<AnyValue>? LocalNames { get; set; }

    /// <summary>
    /// Is the evaluated reference a text, for example for <c>INDIRECT</c>? A new name of a table field does not change the text.
    /// </summary>
    internal bool IsReferenceText { get; set; }

    /// <summary>
    /// The number of lambda calls that are in progress.
    /// </summary>
    internal int LambdaDepth { get; set; }

    /// <summary>
    /// Does a read of a dirty cell calculate the cell? Only an evaluation outside the calculation chain does it.
    /// </summary>
    internal bool IsRecursive { get; }

    /// <summary>
    /// A culture used for comparisons and conversions (e.g. text to number).
    /// </summary>
    public CultureInfo Culture { get; }

    /// <inheritdoc cref="XLCalcEngine.NumberTextCulture"/>
    internal CultureInfo NumberTextCulture => CalcEngine.NumberTextCulture;

    /// <summary>
    /// The clock of the calculation (e.g. for <c>TODAY</c> or a date text without a year).
    /// </summary>
    public TimeProvider TimeProvider { get; }

    /// <summary>
    /// Excel 2016 and earlier doesn't support dynamic array formulas (it used an array formulas instead). As a consequence,
    /// all arguments for scalar functions where passed through implicit intersection before calling the function.
    /// </summary>
    public bool UseImplicitIntersection => true;

    /// <summary>
    /// Should functions be calculated per item of multi-values argument in the scalar parameters.
    /// </summary>
    public bool IsArrayCalculation { get; set; }

    /// <summary>
    /// Is the formula an array formula, a dynamic array formula or the formula of a name? The value is <c>false</c> in all
    /// arguments of a normal formula, but <see cref="IsArrayCalculation"/> is <c>true</c> in an argument of SUMPRODUCT.
    /// </summary>
    public bool IsArrayFormula { get; init; }

    /// <summary>
    /// Is the calculation in a <c>LET</c> that is in an argument of a function such as <c>SUMPRODUCT</c>? There, an array of a group has
    /// the rule of a normal formula.
    /// </summary>
    internal bool IsLetInArgument { get; set; }

    /// <summary>
    /// Did an operator, or a function with one result for each item, get more than one value?
    /// </summary>
    internal bool HasArrayOperation { get; set; }

    /// <summary>
    /// Does implicit intersection change a <see cref="GroupResultArray"/> to its first value? The body of a <c>LAMBDA</c> uses the
    /// complete array, also in a normal formula.
    /// </summary>
    internal bool IntersectsArrayOfGroup => !IsArrayFormula && LambdaDepth == 0;

    /// <summary>
    /// Do <c>N</c> and <c>T</c> of a <see cref="GroupResultArray"/> have <see cref="GroupItemResults"/>? An array formula and an argument of a
    /// function such as <c>SUMPRODUCT</c> use all results.
    /// </summary>
    internal bool HasGroupItemResultsOfValues => IntersectsArrayOfGroup && !IsArrayCalculation;

    /// <summary>
    /// Do the functions of the former Analysis ToolPak have <see cref="GroupItemResults"/> for a <see cref="GroupResultArray"/>? A normal
    /// formula uses the first result.
    /// </summary>
    internal bool HasGroupItemResultsOfToolPak => IsArrayFormula && !HasArrayOperation && LambdaDepth == 0;

    /// <summary>
    /// Is the result of an operator or a function for <see cref="GroupItemResults"/> also a <see cref="GroupItemResults"/>?
    /// </summary>
    internal bool KeepsGroupItemResults => HasGroupItemResultsOfValues || HasGroupItemResultsOfToolPak;

    /// <summary>
    /// Do the operators and the functions with one result for each item use only the first value of a <see cref="GroupResultArray"/>?
    /// </summary>
    internal bool UsesFirstValueOfGroup => IntersectsArrayOfGroup && (!IsArrayCalculation || IsLetInArgument);

    /// <summary>
    /// Sheet that is being recalculated. If set, formula can read dirty
    /// values from other sheets, but not from this sheet.
    /// </summary>
    public string? RecalculateSheetName { get; set; }

    /// <summary>
    /// The input values of a data table that the formula uses. If <c>null</c>, all cells have the values of the workbook.
    /// </summary>
    internal WhatIf? WhatIf { get; init; }

    internal Point FormulaPoint => new(FormulaAddress.RowNumber, FormulaAddress.ColumnNumber);

    /// <summary>
    /// The cell that a relative reference in the formula of a defined name belongs to. A formula without a cell uses <c>A1</c>.
    /// </summary>
    internal Point ReferenceAnchor => _formulaAddress is null ? new Point(1, 1) : FormulaPoint;

    /// <summary>
    /// Are the serial dates of the calculation in the 1904 date system? If not, they are in the 1900 date system.
    /// </summary>
    internal bool Use1904DateSystem { get; }

    /// <summary>
    /// An upper limit (exclusive) of used calendar system.
    /// </summary>
    internal double DateSystemUpperLimit => Use1904DateSystem ? XLHelper.Calendar1904UpperLimit : XLHelper.Calendar1900UpperLimit;

    /// <summary>
    /// The serial date 0 of the calculation as a serial date of the 1900 date system.
    /// </summary>
    internal int DateSystemOffset => Use1904DateSystem ? XLHelper.Calendar1904Offset : 0;

    /// <summary>
    /// The number of days that <c>YEARFRAC</c> and most functions for securities add to each date before they count the days. In the
    /// 1904 date system, Excel counts from the next day of a date to the next day of the other date. The ends of the months and
    /// February 29 are then at a different place.
    /// </summary>
    internal int DayCountOffset => Use1904DateSystem ? 1 : 0;

    internal CancellationToken CancellationToken { get; }

    internal long MaxCalculationMemoryBytes { get; }

    /// <summary>
    /// A helper method to check is user cancelled the calculation in function loops.
    /// </summary>
    internal void ThrowIfCancelled()
    {
        CancellationToken.ThrowIfCancellationRequested();
    }

    internal T[] AllocateArray<T>(int length)
        where T : struct
    {
        if (length < 0)
            throw new ArgumentOutOfRangeException(nameof(length));
        if (length == 0)
            return [];
        if (length > Array.MaxItems)
            throw new ArrayTooLargeException();

        // 0 means unlimited
        if (MaxCalculationMemoryBytes == 0)
            return new T[length];

        var remainingBytesUntilLimit = MaxCalculationMemoryBytes - _memoryOwner._allocatedBytes;
        if (!TryGetByteCount<T>(length, out var bytes) || bytes > remainingBytesUntilLimit)
            throw new LimitExceededException($"Calculation exceeded the memory limit of {MaxCalculationMemoryBytes} bytes.");

        _memoryOwner._allocatedBytes += bytes;
        return new T[length];
    }

    internal T[,] AllocateArray<T>(int rows, int columns)
        where T : struct
    {
        if (rows <= 0)
            throw new ArgumentOutOfRangeException(nameof(rows));
        if (columns <= 0)
            throw new ArgumentOutOfRangeException(nameof(columns));
        if (!Array.CanCreate(rows, columns))
            throw new ArrayTooLargeException();

        // 0 means unlimited
        if (MaxCalculationMemoryBytes == 0)
            return new T[rows, columns];

        var remainingBytesUntilLimit = MaxCalculationMemoryBytes - _memoryOwner._allocatedBytes;
        if (!TryGetByteCount<T>(rows, columns, out var bytes) || bytes > remainingBytesUntilLimit)
            throw new LimitExceededException($"Calculation exceeded the memory limit of {MaxCalculationMemoryBytes} bytes.");

        _memoryOwner._allocatedBytes += bytes;
        return new T[rows, columns];
    }

    private static bool TryGetByteCount<T>(int length, out long bytes)
        where T : struct
    {
        var elementSize = (long)Unsafe.SizeOf<T>();
        var maxLength = long.MaxValue / elementSize;
        if (length > maxLength)
        {
            bytes = 0;
            return false;
        }

        bytes = length * elementSize;
        return true;
    }

    private static bool TryGetByteCount<T>(int rows, int columns, out long bytes)
        where T : struct
    {
        var elementSize = (long)Unsafe.SizeOf<T>();
        var maxWidth = long.MaxValue / elementSize;
        var maxHeight = long.MaxValue / (columns * elementSize);
        if (columns > maxWidth || rows > maxHeight)
        {
            bytes = 0;
            return false;
        }

        bytes = checked((long)rows * (long)columns * elementSize);
        return true;
    }

    internal ScalarValue GetCellValue(XLWorksheet? sheet, int rowNumber, int columnNumber)
    {
        sheet ??= Worksheet;
        var valueSlice = sheet.Internals.CellsCollection.ValueSlice;
        var point = new Point(rowNumber, columnNumber);
        if (WhatIf is not null && WhatIf.TryGetValue(sheet, point, out var value))
            return value;

        var formulaPoint = point;
        var formula = sheet.Internals.CellsCollection.FormulaSlice.Get(point);

        if (formula is null)
        {
            // A dynamic array formula or a data table can calculate the value of the cell.
            formula = sheet.Internals.CellsCollection.FormulaSlice.GetOwner(point);
            if (formula is null)
                return ScalarValue.From(valueSlice.GetCellValue(point), Use1904DateSystem);

            formulaPoint = formula.Range.FirstPoint;
        }

        if (!formula.IsDirty)
            return ScalarValue.From(valueSlice.GetCellValue(point), Use1904DateSystem);

        // Used when only one sheet should be recalculated, leaving other sheets with their data.
        if (RecalculateSheetName is not null && !XLHelper.SheetComparer.Equals(sheet.Name, RecalculateSheetName))
            return ScalarValue.From(valueSlice.GetCellValue(point), Use1904DateSystem);

        // A special branch for functions out of cells (e.g. worksheet.Evaluate("A1+2")).
        // These functions are not a part of calculation chain and thus reordering a chain
        // for them doesn't make sense.
        if (IsRecursive)
        {
            // The cell can be blank until its formula in a different cell has a result, so read the cell of the formula first.
            _ = sheet.GetCell(formulaPoint)?.Value;
            return ScalarValue.From(valueSlice.GetCellValue(point), Use1904DateSystem);
        }

        throw new GettingDataException(new SheetPoint(sheet.Name, formulaPoint));
    }

    /// <summary>
    /// Is the cell a result of the formula that the calculation chain calculates now?
    /// </summary>
    internal bool IsCalculatedNow(XLCell cell)
    {
        if (IsRecursive || _formulaAddress is null || cell.Worksheet != Worksheet)
            return false;

        return cell.Formula is { } formula && ReferenceEquals(formula, Worksheet.Internals.CellsCollection.FormulaSlice.Get(FormulaPoint));
    }

    /// <summary>
    /// Get a row of the sheet after which the area has no cell with a value or a formula, or 0.
    /// </summary>
    internal int GetLastUsedRow(XLWorksheet? sheet, Area area)
    {
        sheet ??= Worksheet;
        var cells = sheet.Internals.CellsCollection;
        var lastRow = Math.Max(cells.ValueSlice.MaxRow, Math.Max(cells.FormulaSlice.MaxRow, cells.FormulaSlice.Spills.MaxRow));
        lastRow = Math.Max(lastRow, cells.FormulaSlice.GetLastDataTableCell().Row);
        return WhatIf is null ? lastRow : Math.Max(lastRow, WhatIf.GetLastRow(sheet, area));
    }

    /// <summary>
    /// Get a column of the sheet after which the area has no cell with a value or a formula, or 0.
    /// </summary>
    internal int GetLastUsedColumn(XLWorksheet? sheet, Area area)
    {
        sheet ??= Worksheet;
        var cells = sheet.Internals.CellsCollection;
        var lastColumn = Math.Max(cells.ValueSlice.MaxColumn, Math.Max(cells.FormulaSlice.MaxColumn, cells.FormulaSlice.Spills.MaxColumn));
        lastColumn = Math.Max(lastColumn, cells.FormulaSlice.GetLastDataTableCell().Column);
        return WhatIf is null ? lastColumn : Math.Max(lastColumn, WhatIf.GetLastColumn(sheet, area));
    }

    /// <summary>
    /// Get an enumerator of the cells in the area that can have a value.
    /// </summary>
    internal XLCellsCollection.SlicesEnumerator GetUsedCells(XLWorksheet sheet, Area area)
    {
        var cells = sheet.Internals.CellsCollection;

        // Only the first cell of a data table has the formula. The other cells can be blank until the table has its results, so
        // the enumerator does not find them.
        if (cells.FormulaSlice.GetDataTables().Count > 0)
            CalculateDataTables(sheet, area);

        return WhatIf is null
            ? cells.ForValuesAndFormulas(area)
            : new XLCellsCollection.SlicesEnumerator(false, [
                cells.ValueSlice.GetEnumerator(area),
                cells.FormulaSlice.GetEnumerator(area),
                .. WhatIf.GetAreas(sheet, area).Select(static x => x.GetEnumerator())]);
    }

    private void CalculateDataTables(XLWorksheet sheet, Area area)
    {
        // The calculation of a table in a recursive context can change the collection.
        foreach (var dataTable in sheet.Internals.CellsCollection.FormulaSlice.GetDataTables().ToArray())
        {
            if (dataTable.Range.Intersect(area) is { } cells)
                GetCellValue(sheet, cells.TopRow, cells.LeftColumn);
        }
    }

    /// <summary>
    /// Get the spill range of a dynamic array formula, e.g. <c>D1#</c>. For a normal formula, it is only the cell of the formula. For an
    /// array formula, it is the range of the formula, but only from its first cell.
    /// </summary>
    /// <param name="value">A reference to the cell of the formula.</param>
    internal AnyValue GetSpillRange(AnyValue value)
    {
        if (value.TryPickError(out var error))
            return error;

        if (!value.TryPickReference(out var reference, out _) || !reference.IsSingleCell())
            return XLError.CellReference;

        var sheet = reference.Areas[0].Worksheet ?? Worksheet;
        var point = Area.FromRangeAddress(reference.Areas[0]).FirstPoint;
        var formula = sheet.Internals.CellsCollection.FormulaSlice.Get(point);

        // The range of a normal formula is its cell.
        if (formula is { Type: FormulaType.Normal, IsDynamic: false })
            return reference;

        if (formula is { Type: FormulaType.Array, IsDynamic: false } && formula.Range.FirstPoint == point)
            return new Reference(XLRangeAddress.FromSheetRange(sheet, formula.Range));

        if (formula is not { IsDynamic: true })
            return XLError.CellReference;

        // The calculation finds the size of the range, so calculate a dirty formula first.
        if (formula.IsDirty)
            GetCellValue(sheet, point.Row, point.Column);

        var range = WhatIf is null ? formula.GetSpillRange(point) : WhatIf.GetSpillRange(formula, point);
        return new Reference(XLRangeAddress.FromSheetRange(sheet, range));
    }

    /// <summary>
    /// This method goes over slices and returns a value for each non-blank cell. Because it is using
    /// slice iterators, it scales with number of cells, not a size of area in reference (i.e. it works
    /// fine even if reference is <c>A1:XFD1048576</c>). It also works for 3D references.  
    /// </summary>
    internal IEnumerable<ScalarValue> GetNonBlankValues(Reference reference)
    {
        foreach (var area in reference.Areas)
        {
            var sheet = area.Worksheet ?? Worksheet;
            var range = Area.FromRangeAddress(area);

            // A value can be either in a non-empty value slice or a empty cell with a formula.
            var enumerator = GetUsedCells(sheet, range);
            while (enumerator.MoveNext())
            {
                var point = enumerator.Current;
                var scalarValue = GetCellValue(sheet, point.Row, point.Column);
                if (!scalarValue.IsBlank)
                    yield return scalarValue;
            }
        }
    }

    /// <summary>
    /// Return all points in the <paramref name="areaReference" /> that satisfy the <paramref name="criteria" />.
    /// </summary>
    internal IEnumerable<Point> GetCriteriaPoints(XLRangeAddress areaReference, Criteria criteria)
    {
        var sheet = areaReference.Worksheet ?? Worksheet;
        var area = Area.FromRangeAddress(areaReference);

        // This is a performance optimization when user specifies a whole column
        // in the tally function (e.g. SUMIF(A:B, "5", C:D)).
        if (criteria.CanBlankValueMatch)
        {
            // Criteria can match blank cells, thus it's not possible to use optimized
            // used enumerators and we have to check value of each cell.
            foreach (var point in area)
            {
                var scalarValue = GetCellValue(sheet, point.Row, point.Column);
                if (criteria.Match(scalarValue))
                    yield return point;
            }
        }
        else
        {
            // The criteria can never match blank cells. That means we can skip all blank
            // cells entirely and use optimized used enumerators.
            var enumerator = GetUsedCells(sheet, area);
            while (enumerator.MoveNext())
            {
                var point = enumerator.Current;
                var scalarValue = GetCellValue(sheet, point.Row, point.Column);
                if (criteria.Match(scalarValue))
                    yield return point;
            }
        }
    }

    /// <summary>
    /// Get the values of a reference for <c>SUBTOTAL</c> and <c>AGGREGATE</c>.
    /// </summary>
    /// <param name="reference">The reference.</param>
    /// <param name="skipHiddenRows">Skip all hidden rows.</param>
    /// <param name="skipFilteredRows">Skip the rows that a filter of the sheet or of a table hides.</param>
    /// <param name="skipSubtotals">Skip the cells with a formula that calls <c>SUBTOTAL</c> or <c>AGGREGATE</c>.</param>
    internal IEnumerable<ScalarValue> GetFilteredNonBlankValues(Reference reference, bool skipHiddenRows = false, bool skipFilteredRows = true, bool skipSubtotals = true)
    {
        // Allocate one per call, because visitor holds info whether function was found in a formula.
        var visitor = new SubtotalVisitor();
        foreach (var area in reference.Areas)
        {
            var sheet = area.Worksheet ?? Worksheet;
            var range = Area.FromRangeAddress(area);
            var currentRow = 0;
            var skipRow = false;
            var filteredRows = skipHiddenRows || !skipFilteredRows ? null : GetFilteredRows(sheet);

            // A value can be either in a non-empty value slice or a empty cell with a formula.
            var enumerator = GetUsedCells(sheet, range);
            while (enumerator.MoveNext())
            {
                var point = enumerator.Current;

                if (skipHiddenRows || filteredRows is not null)
                {
                    // If row changed, update hidden info about current row
                    if (currentRow != point.Row)
                    {
                        currentRow = point.Row;
                        skipRow = sheet.Internals.RowsCollection.TryGetValue(currentRow, out var row) && row.IsHidden &&
                                  (skipHiddenRows || IsInRows(currentRow, filteredRows));
                    }

                    if (skipRow)
                        continue;
                }

                // The values of a dynamic array formula are in cells without a formula.
                var formulas = sheet.Internals.CellsCollection.FormulaSlice;
                if (skipSubtotals && CallsSubtotal(formulas.Get(point) ?? WhatIf?.GetSpillOwner(sheet, point) ?? formulas.Spills.GetOwner(point), visitor))
                    continue;

                var scalarValue = GetCellValue(sheet, point.Row, point.Column);
                if (!scalarValue.IsBlank)
                    yield return scalarValue;
            }
        }

        yield break;

        // The first and the last data row of each autofilter with a condition, or null. The sheet doesn't know who hid
        // a row, so each hidden row of such an autofilter is a row that the filter hides.
        static List<(int First, int Last)>? GetFilteredRows(XLWorksheet sheet)
        {
            List<(int First, int Last)>? rows = null;
            if (sheet.AutoFilter is { IsEnabled: true, HasCondition: true })
                AddRows(sheet.AutoFilter, ref rows);

            foreach (var table in sheet.Tables)
            {
                if (table.HasFilterCondition)
                    AddRows(table.AutoFilter, ref rows);
            }

            return rows;

            static void AddRows(XLAutoFilter autoFilter, ref List<(int First, int Last)>? rows)
            {
                // The first row of the range has the headers.
                var address = autoFilter.RequiredRange.RangeAddress;
                rows ??= new List<(int First, int Last)>();
                rows.Add((address.FirstAddress.RowNumber + 1, address.LastAddress.RowNumber));
            }
        }

        static bool IsInRows(int row, List<(int First, int Last)>? rows)
        {
            return rows is not null && rows.Exists(x => x.First <= row && row <= x.Last);
        }

        static bool CallsSubtotal(XLCellFormula? formula, SubtotalVisitor visitor)
        {
            if (formula is null)
                return false;

            if (!formula.A1.Contains("SUBTOTAL", StringComparison.OrdinalIgnoreCase) && !formula.A1.Contains("AGGREGATE", StringComparison.OrdinalIgnoreCase))
                return false;

            FormulaParser<object?, object?, SubtotalVisitor>.CellFormulaA1(formula.A1, visitor, visitor);
            if (!visitor.Found)
                return false;

            // In order to reuse same visitor without allocation, clear the found flag.
            visitor.Clear();
            return true;
        }
    }

    /// <summary>
    /// This method should be used mostly for range arguments. If a value is scalar,
    /// return a single value enumerable.
    /// </summary>
    internal IEnumerable<ScalarValue> GetNonBlankValues(AnyValue value)
    {
        if (value.TryPickScalar(out var scalar, out var collection))
        {
            if (scalar.IsBlank)
                return System.Array.Empty<ScalarValue>();

            return new ScalarArray(scalar, 1, 1);
        }

        if (collection.TryPickT0(out var array, out var reference))
            return GetNonBlankValues(array);

        return GetNonBlankValues(reference);
    }

    /// <summary>
    /// Get the values of the <paramref name="array"/> that are not blank, from top to bottom, from left to right. The array
    /// can be a view of a full sheet, so the method does not read the rows and columns after the last value.
    /// </summary>
    internal IEnumerable<ScalarValue> GetNonBlankValues(Array array)
    {
        // The calculation of a cell can increase the used size.
        for (var row = 0; row < array.UsedHeight; ++row)
        {
            // The caller can check the token only for a value.
            ThrowIfCancelled();
            for (var column = 0; column < array.UsedWidth; ++column)
            {
                var value = array[row, column];
                if (!value.IsBlank)
                    yield return value;
            }
        }
    }

    /// <summary>
    /// Get the number of items that <see cref="GetAllValues"/> returns for the <paramref name="value"/>.
    /// </summary>
    internal static long GetItemCount(AnyValue value)
    {
        if (value.TryPickScalar(out _, out var collection))
            return 1;

        return collection.TryPickT0(out var array, out var reference) ? (long)array.Height * array.Width : reference.NumberOfCells;
    }

    internal IEnumerable<ScalarValue> GetAllValues(AnyValue value)
    {
        if (value.TryPickScalar(out var scalar, out var collection))
            return new ScalarArray(scalar, 1, 1);

        if (collection.TryPickT0(out var array, out var reference))
            return array;

        return GetAllCellValues(reference);
    }

    /// <summary>
    /// Get the values that are not blank, with their positions in <see cref="GetAllValues(AnyValue)"/>. The method does not read the
    /// blank cells of a range, or the rows and columns after the last value of an array.
    /// </summary>
    internal IEnumerable<(long Position, ScalarValue Value)> GetNonBlankItems(AnyValue value)
    {
        if (value.TryPickScalar(out var scalar, out var collection))
        {
            if (!scalar.IsBlank)
                yield return (0, scalar);

            yield break;
        }

        if (collection.TryPickT0(out var array, out var reference))
        {
            // The calculation of a cell can increase the used size.
            for (var row = 0; row < array.UsedHeight; ++row)
            {
                // The caller can check the token only for a value.
                ThrowIfCancelled();
                for (var column = 0; column < array.UsedWidth; ++column)
                {
                    var item = array[row, column];
                    if (!item.IsBlank)
                        yield return ((long)row * array.Width + column, item);
                }
            }

            yield break;
        }

        var start = 0L;
        foreach (var address in reference.Areas)
        {
            var sheet = address.Worksheet ?? Worksheet;
            var area = Area.FromRangeAddress(address);
            var cells = GetUsedCells(sheet, area);
            while (cells.MoveNext())
            {
                var point = cells.Current;
                var cellValue = GetCellValue(sheet, point.Row, point.Column);
                if (!cellValue.IsBlank)
                    yield return (start + (long)(point.Row - area.TopRow) * area.Width + point.Column - area.LeftColumn, cellValue);
            }

            start += (long)area.Height * area.Width;
        }
    }

    internal IEnumerable<ScalarValue> GetAllCellValues(Reference reference)
    {
        foreach (var area in reference.Areas)
        {
            var sheet = area.Worksheet;
            foreach (var point in Area.FromRangeAddress(area))
            {
                yield return GetCellValue(sheet, point.Row, point.Column);
            }
        }
    }

    /// <summary>
    /// Finds a call of <c>SUBTOTAL</c> or <c>AGGREGATE</c>.
    /// </summary>
    private class SubtotalVisitor : CollectVisitor<SubtotalVisitor>
    {
        public bool Found { get; private set; }

        public void Clear() => Found = false;

        public override object? Function(SubtotalVisitor context, SymbolRange range, ReadOnlySpan<char> functionName, IReadOnlyList<object?> arguments)
        {
            Found = Found || functionName.Equals("SUBTOTAL", StringComparison.OrdinalIgnoreCase) ||
                    functionName.Equals("_xlfn.AGGREGATE", StringComparison.OrdinalIgnoreCase) || functionName.Equals("AGGREGATE", StringComparison.OrdinalIgnoreCase);
            return default;
        }
    }
}
