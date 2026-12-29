using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using static ClosedXML.Excel.CalcEngine.Functions.DynamicArrays;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that put the rows of an array in groups and calculate a function for each group.
/// </summary>
internal static class GroupedArrays
{
    /// <summary>
    /// The value of the argument <c>field_headers</c>.
    /// </summary>
    private enum Headers
    {
        /// <summary>The arrays have no headers.</summary>
        None = 0,

        /// <summary>The first row has the headers, but the result does not have them.</summary>
        Hidden = 1,

        /// <summary>The arrays have no headers, but the result has headers such as <c>Value 1</c>.</summary>
        Generated = 2,

        /// <summary>The first row has the headers, and the result has them too.</summary>
        Shown = 3
    }

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterLambdaFunction("GROUPBY", 3, 8, GroupBy, ArrayFlags, 2, AllowRange.Except, 3, 4, 7); // Calculates a function for each group of rows
        ce.RegisterLambdaFunction("PIVOTBY", 4, 11, PivotBy, ArrayFlags, 3, AllowRange.Except, 4, 5, 7, 10); // Calculates a function for each group of rows and columns
    }

    private static AnyValue GroupBy(CalcContext ctx, Span<AnyValue> args)
    {
        if (!CheckArguments(ctx, args, fieldCount: 1, [3, 4, 7], out var error) ||
            !TryGetFields(args[0], ctx, isKey: true, out var rowKeys, out error) ||
            !TryGetFields(args[1], ctx, isKey: false, out var values, out error) ||
            !TryGetColumns(ctx, args[2], values.Width, out var columns, out error) ||
            !TryGetHeaders(ctx, args, 3, values, out var headers, out error) ||
            !TryGetDepth(args, 4, ctx, rowKeys.Width, out var totalDepth, out error) ||
            !TryGetSortOrder(args, 5, ctx, rowKeys.Width, columns.LineWidth, out var sortOrder, out error) ||
            !TryGetRows(args, 6, ctx, headers, [rowKeys, values], out var source, out error) ||
            !TryGetNumber(args, 7, 0, ctx, out var relationship, out error))
            return error;

        var isTable = relationship == 1;
        if (relationship is not (0 or 1) || (isTable && Math.Abs(totalDepth) > 1) || IsCellWithError(args[0], rowKeys, source))
            return XLError.IncompatibleValue;

        var rowAxis = new Axis(ctx, rowKeys, source, totalDepth);
        var headerRows = (columns.HasLabelRow ? 1 : 0) + (source.ShowsHeaders ? 1 : 0);
        var firstColumn = rowKeys.Width + columns.GetNameWidth(source);
        var height = headerRows + (long)rowAxis.LineCount * columns.LineHeight;
        var width = firstColumn + (long)columns.LineWidth;
        if (!ArrayShape.IsValidSize(height, width))
            return XLError.NumberInvalid;

        columns.RecordLostResults(rowAxis.LineCount);
        var calculator = new Calculator(ctx, values, source, rowAxis, new Axis(ctx, null, source, totalDepth: 1), columns.Items, relativeTo: 0);
        rowAxis.Sort(ctx, sortOrder, isTable, sortsHiddenTotals: true, (level, column) => calculator.GetTotals(level, column, isRowAxis: true));

        AnyValue[,]? items = null;
        var result = ctx.AllocateArray<ScalarValue>((int)height, (int)width);
        var row = 0;
        if (columns.HasLabelRow)
            FillLabelRow(ctx, result, ref items, row++, firstColumn, columns);

        if (source.ShowsHeaders)
        {
            FillHeaders(result, row, firstColumn, values, columns, source);
            FillKeyHeaders(result, row++, rowKeys, source);
        }

        var valueNames = GetValueNames(values, columns, source);
        foreach (var line in rowAxis.Lines)
        {
            FillLineLabels(ctx, result, ref items, row, rowAxis, line, rowKeys.Width, columns, valueNames);
            for (var i = 0; i < columns.Items.Length; ++i)
            {
                var (y, x) = columns.GetPosition(i);
                Write(ctx, result, ref items, row + y, firstColumn + x, calculator.Calculate(line, default, i));
            }

            row += columns.LineHeight;
        }

        return CreateResult(result, items);
    }

    private static AnyValue PivotBy(CalcContext ctx, Span<AnyValue> args)
    {
        if (!CheckArguments(ctx, args, fieldCount: 2, [4, 5, 7, 10], out var error) ||
            !TryGetFields(args[0], ctx, isKey: true, out var rowKeys, out error) ||
            !TryGetFields(args[1], ctx, isKey: true, out var columnKeys, out error) ||
            !TryGetFields(args[2], ctx, isKey: false, out var values, out error) ||
            !TryGetColumns(ctx, args[3], values.Width, out var columns, out error) ||
            !TryGetHeaders(ctx, args, 4, values, out var headers, out error) ||
            !TryGetDepth(args, 5, ctx, rowKeys.Width, out var rowTotalDepth, out error) ||
            !TryGetSortOrder(args, 6, ctx, rowKeys.Width, columns.LineWidth, out var rowSortOrder, out error) ||
            !TryGetDepth(args, 7, ctx, columnKeys.Width, out var columnTotalDepth, out error) ||
            !TryGetSortOrder(args, 8, ctx, columnKeys.Width, Math.Min(columns.Items.Length, columns.LineHeight), out var columnSortOrder, out error) ||
            !TryGetRows(args, 9, ctx, headers, [rowKeys, columnKeys, values], out var source, out error) ||
            !TryGetNumber(args, 10, 0, ctx, out var relativeTo, out error))
            return error;

        if (relativeTo is not (0 or 1 or 2 or 3 or 4) || IsCellWithError(args[0], rowKeys, source) || IsCellWithError(args[1], columnKeys, source))
            return XLError.IncompatibleValue;

        // An omitted axis can't have a depth of the totals or a sort order.
        if ((rowKeys.Width == 0 && (HasArgument(args, 5) || HasArgument(args, 6))) ||
            (columnKeys.Width == 0 && (HasArgument(args, 7) || HasArgument(args, 8))))
            return XLError.IncompatibleValue;

        var rowAxis = new Axis(ctx, rowKeys, source, rowTotalDepth);
        var columnAxis = new Axis(ctx, columnKeys, source, columnTotalDepth);
        var showsColumnHeaders = source.ShowsHeaders && columnKeys.Width > 0;

        // The headers of the values can be next to the names of the functions. Then the last row with the keys of the columns has the
        // headers of the row fields.
        var hasHeaderRow = source.ShowsHeaders && (!columns.HasValueNames(source) || (columnKeys.Width == 0 && rowKeys.Width > 0));
        var headerRows = (hasHeaderRow ? 1 : 0) + (showsColumnHeaders ? 1 : 0) + columnKeys.Width + (columns.HasLabelRow ? 1 : 0);

        // Without values, each group of the columns has one empty column. If the row fields are also omitted, the result has only the labels.
        var lineWidth = columns.Items.Length == 0 && columnKeys.Width > 0 ? 1 : columns.LineWidth;
        var hasRows = rowKeys.Width > 0 || columns.Items.Length > 0;
        var firstColumn = rowKeys.Width + columns.GetNameWidth(source);
        var height = headerRows + (hasRows ? (long)rowAxis.LineCount * columns.LineHeight : 0);
        var width = firstColumn + (long)columnAxis.LineCount * lineWidth;

        if (!ArrayShape.IsValidSize(height, width))
            return XLError.NumberInvalid;

        columns.RecordLostResults(rowAxis.LineCount);
        var calculator = new Calculator(ctx, values, source, rowAxis, columnAxis, columns.Items, (int)relativeTo);

        // Excel sorts the rows by a total only if the result has the column with this total.
        if (columnTotalDepth == 0)
            rowSortOrder.RemoveAll(x => Math.Abs(x) > rowKeys.Width);

        rowAxis.Sort(ctx, rowSortOrder, isTable: false, sortsHiddenTotals: true, (level, column) => calculator.GetTotals(level, column, isRowAxis: true));
        columnAxis.Sort(ctx, columnSortOrder, isTable: false, sortsHiddenTotals: false, (level, column) => calculator.GetTotals(level, column, isRowAxis: false));

        AnyValue[,]? items = null;
        var result = ctx.AllocateArray<ScalarValue>((int)height, (int)width);
        var row = 0;
        if (showsColumnHeaders)
        {
            // The names of the column fields are above the first group in the order of the keys. A total can be before this group, and a
            // sort by the totals can move it.
            var firstLine = columnAxis.GetFirstLine(ctx, columnSortOrder);
            var header = System.Array.IndexOf(columnAxis.Lines, firstLine) * lineWidth;
            FillRow(result, row++, firstColumn, i => i == header ? JoinHeaders(ctx, columnKeys, source) : string.Empty);
        }

        for (var i = 0; i < columnKeys.Width; ++i)
            FillRow(result, row + i, firstColumn, _ => ScalarValue.Blank);

        for (var column = firstColumn; column < width; ++column)
        {
            var line = columnAxis.Lines[(column - firstColumn) / lineWidth];
            columnAxis.FillLabels(line, (i, label) => result[row + i, column] = label);
        }

        row += columnKeys.Width;
        if (columns.HasLabelRow)
            FillLabelRow(ctx, result, ref items, row++, firstColumn, columns);

        if (hasHeaderRow)
        {
            // Excel does not end the calculation of headers without values.
            if (columns.Items.Length < lineWidth)
                CalculationRecorder.Current?.EngineDifference();

            FillHeaders(result, row++, firstColumn, values, columns, source);
        }

        if (source.ShowsHeaders && rowKeys.Width > 0)
            FillKeyHeaders(result, row - 1, rowKeys, source);

        var valueNames = GetValueNames(values, columns, source);
        foreach (var line in hasRows ? rowAxis.Lines : [])
        {
            FillLineLabels(ctx, result, ref items, row, rowAxis, line, rowKeys.Width, columns, valueNames);
            var column = firstColumn;
            if (columns.Items.Length < lineWidth)
                FillEmpty(result, row, column);

            foreach (var columnLine in columnAxis.Lines)
            {
                // Excel does not calculate the totals and subtotals of the columns, if one function is for several columns with values.
                // It calculates them if the function has a text next to it.
                var isBlank = columnLine.Level < columnKeys.Width && values.Width > 1 && columns is { HasOneFunction: true, IsVertical: false };
                for (var i = 0; i < columns.Items.Length; ++i)
                {
                    var (y, x) = columns.GetPosition(i);
                    if (isBlank)
                        result[row + y, column + x] = string.Empty;
                    else
                        Write(ctx, result, ref items, row + y, column + x, calculator.Calculate(line, columnLine, i));
                }

                column += columns.LineWidth;
            }

            row += columns.LineHeight;
        }

        return CreateResult(result, items);
    }

    /// <summary>
    /// Write the result of the function for one group. The array of the items exists only if a result has more than one value.
    /// </summary>
    private static void Write(CalcContext ctx, ScalarValue[,] values, ref AnyValue[,]? items, int row, int column, AnyValue result)
    {
        values[row, column] = NestedArray.GetValue(result);
        if (result.IsScalarType)
            return;

        items ??= ctx.AllocateArray<AnyValue>(values.GetLength(0), values.GetLength(1));
        items[row, column] = result;
    }

    private static AnyValue CreateResult(ScalarValue[,] values, AnyValue[,]? items)
    {
        if (items is null)
            return new ConstArray(values);

        for (var row = 0; row < values.GetLength(0); ++row)
        {
            for (var column = 0; column < values.GetLength(1); ++column)
            {
                if (items[row, column].IsScalarType)
                    items[row, column] = values[row, column].ToAnyValue();
            }
        }

        return new NestedArray(items);
    }

    /// <summary>
    /// Fill a row above the results. The cells above the keys of the rows are empty texts.
    /// </summary>
    private static void FillRow(ScalarValue[,] result, int row, int firstColumn, Func<int, ScalarValue> getValue)
    {
        for (var column = 0; column < result.GetLength(1); ++column)
            result[row, column] = column < firstColumn ? string.Empty : getValue(column - firstColumn);
    }

    /// <summary>
    /// Fill the row with the names of the functions, or with the items that replace them.
    /// </summary>
    private static void FillLabelRow(CalcContext ctx, ScalarValue[,] result, ref AnyValue[,]? items, int row, int firstColumn, Columns columns)
    {
        FillRow(result, row, firstColumn, static _ => string.Empty);
        for (var column = firstColumn; column < result.GetLength(1); ++column)
            Write(ctx, result, ref items, row, column, columns.GetLabel((column - firstColumn) % columns.LineWidth));
    }

    private static void FillEmpty(ScalarValue[,] result, int row, int firstColumn)
    {
        for (var column = firstColumn; column < result.GetLength(1); ++column)
            result[row, column] = string.Empty;
    }

    /// <summary>
    /// Fill the headers of the values. The row has empty texts, if the headers are next to the names of the functions.
    /// </summary>
    private static void FillHeaders(ScalarValue[,] result, int row, int firstColumn, Array values, Columns columns, Source source)
    {
        var isEmpty = columns.Items.Length == 0 || columns.HasValueNames(source);
        FillRow(result, row, firstColumn, i => isEmpty ? string.Empty : source.GetHeader(values, columns.Items[i % columns.LineWidth].Value, "Value"));
    }

    private static void FillKeyHeaders(ScalarValue[,] result, int row, Array rowKeys, Source source)
    {
        for (var column = 0; column < rowKeys.Width; ++column)
            result[row, column] = source.GetHeader(rowKeys, column, "Row Field");
    }

    /// <summary>
    /// Get the names of the column fields as one text. Excel converts each header to a text, as the operator <c>&amp;</c> does.
    /// </summary>
    private static ScalarValue JoinHeaders(CalcContext ctx, Array columnKeys, Source source)
    {
        var text = new StringBuilder();
        for (var i = 0; i < columnKeys.Width; ++i)
        {
            ctx.ThrowIfCancelled();
            if (!source.GetHeader(columnKeys, i, "Column Field").ToText(ctx.Culture).TryPickT0(out var header, out var error))
                return error;

            // The next headers can still have an error.
            if (text.Length > XLHelper.CellTextLimit)
                continue;

            if (text.Length > 0 && header.Length > 0)
                text.Append(", ");

            text.Append(header);
        }

        return text.Length > XLHelper.CellTextLimit ? XLError.Calculation : text.ToString();
    }

    /// <summary>
    /// Get the headers of the values that are next to the names of the functions. The array is empty if they are in a header row.
    /// </summary>
    private static ScalarValue[] GetValueNames(Array values, Columns columns, Source source)
    {
        return columns.HasValueNames(source) ? System.Array.ConvertAll(columns.Items, x => source.GetHeader(values, x.Value, "Value")) : [];
    }

    /// <summary>
    /// Fill the cells before the results of a line. The result has a row for each function, if the functions are below each other.
    /// </summary>
    private static void FillLineLabels(CalcContext ctx, ScalarValue[,] result, ref AnyValue[,]? items, int row, Axis axis, Line line, int keyCount, Columns columns, ScalarValue[] valueNames)
    {
        for (var i = 0; i < columns.LineHeight; ++i)
        {
            axis.FillLabels(line, (column, label) => result[row + i, column] = label);
            if (columns.IsVertical)
                Write(ctx, result, ref items, row + i, keyCount, columns.GetLabel(i));

            if (valueNames.Length > 0)
                result[row + i, keyCount + 1] = valueNames[i];
        }
    }

    /// <summary>
    /// Check the arguments from left to right. Excel returns the first error of an argument, before it reads the items of the arguments.
    /// </summary>
    /// <param name="ctx">The context of the formula.</param>
    /// <param name="args">The arguments.</param>
    /// <param name="fieldCount">The number of arguments with fields. The next argument has the values.</param>
    /// <param name="numbers">The indexes of the arguments that are a number.</param>
    /// <param name="error">The first error.</param>
    private static bool CheckArguments(CalcContext ctx, Span<AnyValue> args, int fieldCount, ReadOnlySpan<int> numbers, out XLError error)
    {
        error = default;
        for (var i = 0; i < args.Length; ++i)
        {
            // A cell with an error can be a field.
            if (i < fieldCount ? args[i].TryPickError(out error) : args[i].TryPickSingleError(ctx, out error))
                return false;

            if (numbers.Contains(i) && !TryGetNumber(args, i, 0, ctx, out _, out error))
                return false;

            // A reference with more than one area is not an array.
            if (i == fieldCount && args[i].IsReference && !args[i].TryPickArea(out _, out _))
            {
                error = XLError.IncompatibleValue;
                return false;
            }
        }

        return true;
    }

    private static bool IsOmitted(in AnyValue argument) => argument.IsBlank || FunctionDefinition.IsBlankResult(argument);

    private static bool HasArgument(Span<AnyValue> args, int index) => index < args.Length && !args[index].IsBlank;

    /// <summary>
    /// Get the row fields, the column fields or the values. An omitted argument has no columns.
    /// </summary>
    private static bool TryGetFields(in AnyValue argument, CalcContext ctx, bool isKey, out Array fields, out XLError error)
    {
        error = default;
        if (IsOmitted(argument))
        {
            fields = OmittedFields.Instance;
            return true;
        }

        // A cell can't have a function. As a value, it is #VALUE!.
        if (isKey && argument.IsLambda)
        {
            fields = new ScalarArray(XLError.Calculation, 1, 1);
            return true;
        }

        return TryGetArray(argument, ctx, out fields, out error);
    }

    /// <summary>
    /// Is a reference to one cell with an error the only field? Excel accepts such a field only in an array or with more rows.
    /// </summary>
    private static bool IsCellWithError(in AnyValue argument, Array fields, Source source)
    {
        return argument.IsReference && fields.Width == 1 && fields.Height == source.FirstRow + 1 && fields[source.FirstRow, 0].IsError;
    }

    /// <summary>
    /// Get the columns of the result from the argument with the functions.
    /// </summary>
    private static bool TryGetColumns(CalcContext ctx, in AnyValue argument, int valueCount, out Columns columns, out XLError error)
    {
        // Without values, Excel does not read the argument with the functions.
        error = default;
        columns = new Columns([], [], HasLabels: false, IsVertical: false, valueCount);
        if (valueCount == 0)
            return true;

        error = XLError.IncompatibleValue;
        if (!argument.TryPickArray(out var array))
            return false;

        LambdaArray[] functions = array is LambdaArray lambda ? [lambda] : [];
        AnyValue[]? labels = null;
        var isVertical = false;
        (array as FunctionTable)?.Read(ctx, out functions, out labels, out isVertical);
        if (functions.Length == 0)
            return false;

        // A function gets the values of the group. A function that needs two arguments also gets the values of the total.
        foreach (var function in functions)
        {
            if (function.MinArguments > 2 || function.MaxArguments < 1)
                return false;
        }

        // One function is for all columns, and one column is for all functions. If not, each column has its function.
        if (functions.Length > 1 && valueCount > 1 && functions.Length != valueCount)
            return false;

        var items = new Column[Math.Max(functions.Length, valueCount)];
        for (var i = 0; i < items.Length; ++i)
            items[i] = new Column(valueCount == 1 ? 0 : i, functions[functions.Length == 1 ? 0 : i]);

        columns = new Columns(items, labels ?? GetNames(functions), labels is not null || functions.Length > 1, isVertical, valueCount);
        return true;
    }

    /// <summary>
    /// Get the names of the functions. Several lambdas have a number after the name.
    /// </summary>
    private static AnyValue[] GetNames(LambdaArray[] functions)
    {
        var hasSeveralLambdas = functions.Count(static x => x is FormulaLambda) > 1;
        var number = 0;
        return System.Array.ConvertAll<LambdaArray, AnyValue>(
            functions,
            x => hasSeveralLambdas && x is FormulaLambda ? FormattableString.Invariant($"{x.Label}{++number}") : x.Label);
    }

    private static bool TryGetHeaders(CalcContext ctx, Span<AnyValue> args, int index, Array values, out Headers headers, out XLError error)
    {
        if (!HasArgument(args, index))
        {
            error = XLError.IncompatibleValue;
            return TryFindHeaders(ctx, values, out headers);
        }

        headers = Headers.None;
        if (!TryGetNumber(args, index, 0, ctx, out var number, out error))
            return false;

        error = XLError.IncompatibleValue;
        if (number is not (0 or 1 or 2 or 3))
            return false;

        headers = (Headers)number;
        return true;
    }

    /// <summary>
    /// Find out if the first row has the headers. It has them if its first value is a text and the next value is not a text. A column with only
    /// texts has no headers.
    /// </summary>
    /// <returns><c>false</c> if two texts are above a value that is not a text.</returns>
    private static bool TryFindHeaders(CalcContext ctx, Array values, out Headers headers)
    {
        headers = Headers.None;
        if (values == OmittedFields.Instance || !values[0, 0].IsText)
            return true;

        if (values.Height == 1 || !values[1, 0].IsText)
        {
            headers = Headers.Hidden;
            return true;
        }

        for (var row = 2; row < values.UsedHeight; ++row)
        {
            ctx.ThrowIfCancelled();
            if (values[row, 0] is { IsText: false, IsBlank: false })
                return false;
        }

        return true;
    }

    /// <summary>
    /// Get the depth of the totals: 1 is the grand total, 2 also has the subtotals of the first key and so on. The totals
    /// of a negative depth are before their groups.
    /// </summary>
    private static bool TryGetDepth(Span<AnyValue> args, int index, CalcContext ctx, int keyCount, out int depth, out XLError error)
    {
        depth = 0;
        if (!TryGetNumber(args, index, 1, ctx, out var number, out error))
            return false;

        // Excel does not round the depth. An axis without fields has only the line of the total.
        error = XLError.IncompatibleValue;
        if (Math.Abs(number) > Math.Max(keyCount, 1) || number != Math.Truncate(number) || (keyCount == 0 && number == 0))
            return false;

        depth = (int)number;
        return true;
    }

    /// <summary>
    /// Get the numbers of the columns that sort the groups. The first columns are the keys, and the columns with the
    /// results are after them. A negative number is for the descending order.
    /// </summary>
    private static bool TryGetSortOrder(Span<AnyValue> args, int index, CalcContext ctx, int keyCount, int resultCount, out List<int> sortOrder, out XLError error)
    {
        sortOrder = [];
        error = default;
        if (!HasArgument(args, index))
            return true;

        if (!TryGetArray(args[index], ctx, out var array, out error))
            return false;

        error = XLError.IncompatibleValue;
        var columns = new HashSet<int>();
        foreach (var item in array)
        {
            ctx.ThrowIfCancelled();

            // Excel does not convert a text or a logical value to a number. Omitted values count as one column that sorts nothing.
            if (!item.TryPickNumber(out var number) || number == 0 || number != Math.Truncate(number) || Math.Abs(number) > keyCount + Math.Max(resultCount, 1))
                return false;

            var column = Math.Abs((int)number);
            if (!columns.Add(column))
                return false;

            if (column <= keyCount + resultCount)
                sortOrder.Add((int)number);
        }

        // A column with results can sort the groups only without other columns.
        return columns.Count == 1 || !columns.Any(x => x > keyCount);
    }

    /// <summary>
    /// Get the rows of the arrays that have a value and that the filter includes.
    /// </summary>
    private static bool TryGetRows(Span<AnyValue> args, int filterIndex, CalcContext ctx, Headers headers, Array[] arrays, out Source source, out XLError error)
    {
        source = default;
        error = XLError.IncompatibleValue;
        arrays = System.Array.FindAll(arrays, static x => x != OmittedFields.Instance);
        if (arrays.Length == 0)
            return false;

        var height = arrays[0].Height;
        if (System.Array.Exists(arrays, x => x.Height != height))
            return false;

        var first = headers is Headers.Hidden or Headers.Shown ? 1 : 0;
        if (!TryGetFilter(args, filterIndex, ctx, out var filter, out error))
            return false;

        // One item is for all rows. The filter can also have no item for the row with the headers.
        error = XLError.IncompatibleValue;
        if (filter is { Width: 1, Height: 1 } && height != 1)
        {
            if (!filter[0, 0].TryCoerceLogicalOrBlankOrNumberOrText(out var includesAll, out _) || !includesAll)
                return false;

            filter = null;
        }

        int[] rows;
        var lastRowCount = 1;
        if (filter is null)
        {
            // All rows after the last row with a value are equal. One row represents them, so a full column is fast.
            var used = Math.Clamp(arrays.Max(static x => x.UsedHeight), first, height);
            rows = ctx.AllocateArray<int>(Math.Min(used + 1, height) - first);
            for (var i = 0; i < rows.Length; ++i)
                rows[i] = first + i;

            lastRowCount = Math.Max(height - used, 1);
        }
        else
        {
            if (filter.Width != 1 || (filter.Height != height && filter.Height != height - first))
                return false;

            var included = new List<int>();
            var offset = height - filter.Height;
            for (var row = first; row < filter.UsedHeight + offset; ++row)
            {
                ctx.ThrowIfCancelled();
                if (!filter[row - offset, 0].TryCoerceLogicalOrBlankOrNumberOrText(out var isIncluded, out _))
                    return false;

                if (isIncluded)
                    included.Add(row);
            }

            rows = included.ToArray();
        }

        source = new Source(rows, lastRowCount, headers);
        return rows.Length > 0;
    }

    /// <summary>
    /// Get the argument <c>filter_array</c>. It is <c>null</c> if the formula omits it.
    /// </summary>
    private static bool TryGetFilter(Span<AnyValue> args, int index, CalcContext ctx, out Array? filter, out XLError error)
    {
        filter = null;
        error = default;
        return !HasArgument(args, index) || TryGetArray(args[index], ctx, out filter, out error);
    }

    /// <param name="Value">The index of the column with the values.</param>
    /// <param name="Function">The function that calculates the results.</param>
    private readonly record struct Column(int Value, LambdaArray Function);

    /// <summary>
    /// The results of a line and of a column of the groups. They are next to each other or below each other.
    /// </summary>
    /// <param name="Items">The functions and the columns with their values.</param>
    /// <param name="Labels">The names of the functions, or the items that replace them.</param>
    /// <param name="HasLabels">Does the result have the names of functions that are next to each other?</param>
    /// <param name="IsVertical">Are the functions below each other? Then the result always has their names.</param>
    /// <param name="ValueCount">The number of columns with values.</param>
    private readonly record struct Columns(Column[] Items, AnyValue[] Labels, bool HasLabels, bool IsVertical, int ValueCount)
    {
        internal bool HasOneFunction => Labels.Length == 1;

        /// <summary>
        /// Does the result have a row with the names of the functions?
        /// </summary>
        internal bool HasLabelRow => HasLabels && !IsVertical;

        /// <summary>
        /// The number of rows for each group of rows.
        /// </summary>
        internal int LineHeight => IsVertical ? Items.Length : 1;

        /// <summary>
        /// The number of columns for each group of columns.
        /// </summary>
        internal int LineWidth => IsVertical ? 1 : Items.Length;

        /// <summary>
        /// Does the result have a column with the headers of the values after the column with the names of the functions? With one
        /// function, the result has only the header of the first column with values.
        /// </summary>
        internal bool HasValueNames(Source source) => IsVertical && !HasOneFunction && ValueCount > 1 && source.ShowsHeaders;

        /// <summary>
        /// Get the number of columns between the keys and the results.
        /// </summary>
        internal int GetNameWidth(Source source) => (IsVertical ? 1 : 0) + (HasValueNames(source) ? 1 : 0);

        internal (int Row, int Column) GetPosition(int item) => IsVertical ? (item, 0) : (0, item);

        internal AnyValue GetLabel(int item) => Labels[HasOneFunction ? 0 : item];

        /// <summary>
        /// Record a different result in Excel, if one function has a text next to it and there are several columns with values. Excel
        /// then starts the results of each line only one row below the start of the previous line. So the results of two lines overlap, and
        /// some are missing. ClosedXML keeps all results in the order of the groups.
        /// </summary>
        /// <param name="lineCount">The number of lines with a group of rows or a total.</param>
        internal void RecordLostResults(int lineCount)
        {
            if (IsVertical && HasOneFunction && ValueCount > 1 && lineCount > 1)
                CalculationRecorder.Current?.EngineDifference();
        }
    }

    /// <param name="Rows">The rows of the arrays that belong to a group.</param>
    /// <param name="LastRowCount">The number of rows that the last item of the rows represents.</param>
    /// <param name="Headers">The kind of the headers.</param>
    private readonly record struct Source(int[] Rows, int LastRowCount, Headers Headers)
    {
        internal int FirstRow => Headers is Headers.Hidden or Headers.Shown ? 1 : 0;

        internal bool ShowsHeaders => Headers is Headers.Generated or Headers.Shown;

        internal ScalarValue GetHeader(Array array, int column, string name)
        {
            if (Headers == Headers.Shown)
                return array[0, column];

            // Excel translates the text to its language.
            CalculationRecorder.Current?.Locale();
            return FormattableString.Invariant($"{name} {column + 1}");
        }

        /// <summary>
        /// Copy a column of an array, because the function that finds the groups reads a value several times.
        /// </summary>
        internal ScalarValue[] ReadColumn(CalcContext ctx, Array array, int column)
        {
            var values = ctx.AllocateArray<ScalarValue>(Rows.Length);
            for (var i = 0; i < values.Length; ++i)
            {
                ctx.ThrowIfCancelled();
                values[i] = array[Rows[i], column];
            }

            return values;
        }

        /// <summary>
        /// Get a number for each item of a column that is an array. Equal arrays have the same number. All references to several cells have the
        /// number -1. Other items have the number 0.
        /// </summary>
        /// <returns>The numbers, or <c>null</c> if all items have the number 0.</returns>
        internal int[]? ReadArrays(CalcContext ctx, Array array, int column)
        {
            if (!array.HasReferences)
                return null;

            var numbers = ctx.AllocateArray<int>(Rows.Length);
            var arrays = new Dictionary<Array, int>(new ItemArrayComparer(ctx));
            var hasReferences = false;
            for (var i = 0; i < numbers.Length; ++i)
            {
                ctx.ThrowIfCancelled();
                var key = array.GetItem(Rows[i], column);
                if (!key.TryPickArray(out var item))
                {
                    if (key.TryPickReference(out var reference, out _) && !reference.IsSingleCell())
                    {
                        numbers[i] = -1;
                        hasReferences = true;
                    }

                    continue;
                }

                if (!arrays.TryGetValue(item, out numbers[i]))
                {
                    numbers[i] = arrays.Count + 1;
                    arrays.Add(item, numbers[i]);
                }
            }

            return hasReferences || arrays.Count > 0 ? numbers : null;
        }
    }

    /// <summary>
    /// Compares arrays that are keys. Two arrays are equal if they have the same size and equal values.
    /// </summary>
    private sealed class ItemArrayComparer(CalcContext ctx) : IEqualityComparer<Array>
    {
        private readonly XLTextComparer _textComparer = XLTextComparer.Get(ctx.Culture);

        public bool Equals(Array? x, Array? y)
        {
            if (x is null || y is null || x.Width != y.Width || x.Height != y.Height)
                return x == y;

            for (var row = 0; row < x.Height; ++row)
            {
                ctx.ThrowIfCancelled();
                for (var column = 0; column < x.Width; ++column)
                {
                    var (left, right) = (x[row, column], y[row, column]);
                    var isEqual = left.HaveSameType(right) &&
                                  (left.IsText ? _textComparer.Equals(left.GetText(), right.GetText()) :
                                      left.TryPickError(out var leftError) && right.TryPickError(out var rightError) ? leftError == rightError :
                                      ScalarValueComparer.SortIgnoreCase.Compare(left, right) == 0);
                    if (!isEqual)
                        return false;
                }
            }

            return true;
        }

        public int GetHashCode(Array array)
        {
            var hash = new HashCode();
            hash.Add(array.Height);
            hash.Add(array.Width);

            foreach (var value in array)
            {
                ctx.ThrowIfCancelled();
                if (value.IsText)
                {
                    CalculationRecorder.Current?.LocaleOfSetItem(value.GetText());
                    hash.Add(value.GetText(), _textComparer);
                }
                else if (value.IsNumber)
                    hash.Add(value.GetNumber());
            }

            return hash.ToHashCode();
        }
    }

    /// <summary>
    /// A line of the result.
    /// </summary>
    /// <param name="Level">The number of keys that the rows of the group have in common. The grand total has no key.</param>
    /// <param name="Group">The number of the group of the level.</param>
    private readonly record struct Line(int Level, int Group);

    /// <summary>
    /// The groups for the rows or for the columns of the result.
    /// </summary>
    private sealed class Axis
    {
        private readonly int _keyCount;
        private readonly int _totalDepth;

        /// <summary>
        /// The group of each row, for each level.
        /// </summary>
        private readonly int[][] _groups;

        /// <summary>
        /// The key of each group, for each level. The key of the level 1 is the first key.
        /// </summary>
        private readonly ScalarValue[][] _keys;

        /// <summary>
        /// The keys of the levels that have an array as a key.
        /// </summary>
        private readonly AnyValue[]?[] _arrayKeys;

        /// <summary>
        /// The group of the previous level that contains each group, for each level.
        /// </summary>
        private readonly int[][] _parents;

        /// <param name="ctx">The context of the formula.</param>
        /// <param name="keys">The keys, or <c>null</c> if all rows are in one group.</param>
        /// <param name="source">The rows.</param>
        /// <param name="totalDepth">The depth of the totals.</param>
        internal Axis(CalcContext ctx, Array? keys, Source source, int totalDepth)
        {
            _keyCount = keys?.Width ?? 0;
            _totalDepth = totalDepth;
            _groups = new int[_keyCount + 1][];
            _keys = new ScalarValue[_keyCount + 1][];
            _arrayKeys = new AnyValue[_keyCount + 1][];
            _parents = new int[_keyCount + 1][];
            _groups[0] = ctx.AllocateArray<int>(source.Rows.Length);
            _keys[0] = [ScalarValue.Blank];
            _parents[0] = [0];
            for (var level = 1; level <= _keyCount; ++level)
            {
                ctx.ThrowIfCancelled();
                if (level <= keys!.UsedWidth)
                    FindGroups(ctx, keys, source, level);
                else
                    CopyGroups(ctx, level, isCopy: level - 1 > keys.UsedWidth);
            }

            var lineCount = (long)GetGroupCount(_keyCount);
            for (var level = 0; level < Math.Abs(totalDepth) && level < _keyCount; ++level)
                lineCount += GetGroupCount(level);

            LineCount = (int)Math.Min(lineCount, int.MaxValue / 2);
        }

        internal int LineCount { get; }

        /// <summary>
        /// The lines of the result. The property has a value after the sort.
        /// </summary>
        internal Line[] Lines { get; private set; } = [];

        internal int GetGroupCount(int level) => _keys[level].Length;

        internal int[] GetGroups(int level) => _groups[level];

        internal Line GetParent(Line line) => line.Level == 0 ? line : new Line(line.Level - 1, _parents[line.Level][line.Group]);

        /// <summary>
        /// Set the texts and the keys that describe a line in the result. A total has an empty text for each other key.
        /// </summary>
        internal void FillLabels(Line line, Action<int, ScalarValue> setLabel)
        {
            for (var i = line.Level; i < _keyCount; ++i)
                setLabel(i, string.Empty);

            if (line.Level == 0 && _keyCount > 0)
            {
                // Excel translates the text to its language.
                CalculationRecorder.Current?.Locale();
                setLabel(0, Math.Abs(_totalDepth) > 1 ? "Grand Total" : "Total");
            }

            for (; line.Level > 0; line = GetParent(line))
                setLabel(line.Level - 1, _keys[line.Level][line.Group]);
        }

        private int GetGroup(Line line, int level)
        {
            while (line.Level > level)
                line = GetParent(line);

            return line.Group;
        }

        /// <summary>
        /// Get values that have the order of the keys of a level.
        /// </summary>
        private ScalarValue[] GetSortableKeys(CalcContext ctx, int level) => _arrayKeys[level] is { } keys ? GetSortValues(ctx, keys) : _keys[level];

        /// <summary>
        /// Divide each group of the previous level by the next key. The first row of a group gives its key.
        /// </summary>
        /// <param name="ctx">The context of the formula.</param>
        /// <param name="keys">The keys.</param>
        /// <param name="source">The rows.</param>
        /// <param name="level">The level of the new groups.</param>
        private void FindGroups(CalcContext ctx, Array keys, Source source, int level)
        {
            // A key that is an array has the value #VALUE!.
            var column = source.ReadColumn(ctx, keys, level - 1);
            var arrays = source.ReadArrays(ctx, keys, level - 1);
            var comparer = new LineComparer(new LiteralArray(column.Length, 1, column), ctx.Culture);
            var outerGroups = _groups[level - 1];
            var groups = ctx.AllocateArray<int>(column.Length);

            // The groups with the same hash are a linked list. A number is a group plus one.
            var size = (int)System.Numerics.BitOperations.RoundUpToPowerOf2((uint)column.Length);
            var firstGroups = ctx.AllocateArray<int>(size);
            var nextGroups = ctx.AllocateArray<int>(column.Length);
            var firstRows = new List<int>();
            for (var row = 0; row < column.Length; ++row)
            {
                ctx.ThrowIfCancelled();
                var array = arrays?[row] ?? 0;
                ref var firstGroup = ref firstGroups[HashCode.Combine(outerGroups[row], array, comparer.GetHashCode(row)) & (size - 1)];
                var group = firstGroup - 1;
                while (group >= 0 &&
                       (outerGroups[firstRows[group]] != outerGroups[row] ||
                        (arrays?[firstRows[group]] ?? 0) != array ||
                        !comparer.Equals(firstRows[group], row)))
                    group = nextGroups[group] - 1;

                if (group < 0)
                {
                    group = firstRows.Count;
                    firstRows.Add(row);
                    nextGroups[group] = firstGroup;
                    firstGroup = group + 1;
                }

                groups[row] = group;
            }

            _groups[level] = groups;
            _keys[level] = firstRows.ConvertAll(x => column[x]).ToArray();
            if (arrays is not null)
                _arrayKeys[level] = firstRows.ConvertAll(x => arrays[x] == 0 ? column[x].ToAnyValue() : keys.GetItem(source.Rows[x], level - 1)).ToArray();

            _parents[level] = firstRows.ConvertAll(x => outerGroups[x]).ToArray();
        }

        /// <summary>
        /// A blank column of keys does not divide the groups of the previous level.
        /// </summary>
        /// <param name="ctx">The context of the formula.</param>
        /// <param name="level">The level of the blank column.</param>
        /// <param name="isCopy">Is the previous column also blank? A full sheet has many of them.</param>
        private void CopyGroups(CalcContext ctx, int level, bool isCopy)
        {
            _groups[level] = _groups[level - 1];
            if (isCopy)
            {
                _keys[level] = _keys[level - 1];
                _parents[level] = _parents[level - 1];
                return;
            }

            _keys[level] = ctx.AllocateArray<ScalarValue>(GetGroupCount(level - 1));
            _parents[level] = ctx.AllocateArray<int>(GetGroupCount(level - 1));
            for (var group = 0; group < _parents[level].Length; ++group)
                _parents[level][group] = group;
        }

        /// <summary>
        /// Sort the groups and set the lines of the result.
        /// </summary>
        /// <param name="ctx">The context of the formula.</param>
        /// <param name="sortOrder">The columns that sort the groups.</param>
        /// <param name="isTable">
        /// If <c>true</c>, the sort does not keep the groups with the same first key together.
        /// </param>
        /// <param name="sortsHiddenTotals">
        /// If <c>false</c>, the totals sort only the groups with all keys and the groups that have a subtotal in the result. The keys sort
        /// the other groups. Excel has this rule for the columns.
        /// </param>
        /// <param name="getTotals">Gets the results of a column for all groups of a level.</param>
        internal void Sort(CalcContext ctx, List<int> sortOrder, bool isTable, bool sortsHiddenTotals, Func<int, int, AnyValue[]> getTotals)
        {
            var resultOrder = sortOrder.Find(x => Math.Abs(x) > _keyCount);
            if (isTable)
            {
                SortTable(ctx, sortOrder, resultOrder, getTotals);
                return;
            }

            Lines = GetLines(ctx, SortGroups(ctx, sortOrder, resultOrder, sortsHiddenTotals, getTotals));
        }

        /// <summary>
        /// Get the line that is the first one if only the keys sort the groups. The lines must have their order.
        /// </summary>
        internal Line GetFirstLine(CalcContext ctx, List<int> sortOrder)
        {
            return sortOrder.Exists(x => Math.Abs(x) > _keyCount)
                ? new Line(_keyCount, SortGroups(ctx, [], resultOrder: 0, sortsHiddenTotals: false, static (_, _) => [])[0])
                : System.Array.Find(Lines, x => x.Level == _keyCount);
        }

        private int[] SortGroups(CalcContext ctx, List<int> sortOrder, int resultOrder, bool sortsHiddenTotals, Func<int, int, AnyValue[]> getTotals)
        {
            // The order of the groups with the same outer group.
            var sorted = new[] { 0 };
            for (var level = 1; level <= _keyCount; ++level)
            {
                // Each group has one key, so the order is the same as before.
                if (GetGroupCount(level) == sorted.Length)
                    continue;

                var ranks = ctx.AllocateArray<ScalarValue>(sorted.Length);
                for (var i = 0; i < sorted.Length; ++i)
                    ranks[sorted[i]] = i;

                var outerRanks = System.Array.ConvertAll(_parents[level], x => ranks[x]);
                var sortKeys = new List<SortKey> { ToSortKey(outerRanks) };
                if (resultOrder != 0 && (sortsHiddenTotals || level == _keyCount || level < Math.Abs(_totalDepth)))
                    sortKeys.Add(ToSortKey(GetSortValues(ctx, getTotals(level, Math.Abs(resultOrder) - _keyCount - 1)), resultOrder < 0));

                sortKeys.Add(ToSortKey(GetSortableKeys(ctx, level), sortOrder.Contains(-level)));
                sorted = GetSortedLines(ctx, GetGroupCount(level), sortKeys.ToArray());
            }

            return sorted;
        }

        private void SortTable(CalcContext ctx, List<int> sortOrder, int resultOrder, Func<int, int, AnyValue[]> getTotals)
        {
            var sortKeys = new List<SortKey>();
            if (resultOrder != 0)
                sortKeys.Add(ToSortKey(GetSortValues(ctx, getTotals(_keyCount, Math.Abs(resultOrder) - _keyCount - 1)), resultOrder < 0));

            // The keys without an order are the last ones, and their order is ascending.
            var keyOrder = sortOrder.FindAll(x => Math.Abs(x) <= _keyCount);
            for (var key = 1; key <= _keyCount; ++key)
            {
                if (!keyOrder.Contains(key) && !keyOrder.Contains(-key))
                    keyOrder.Add(key);
            }

            foreach (var key in keyOrder)
            {
                var levelKeys = GetSortableKeys(ctx, Math.Abs(key));
                var keys = ctx.AllocateArray<ScalarValue>(GetGroupCount(_keyCount));
                for (var group = 0; group < keys.Length; ++group)
                    keys[group] = levelKeys[GetGroup(new Line(_keyCount, group), Math.Abs(key))];

                sortKeys.Add(ToSortKey(keys, key < 0));
            }

            Lines = GetLines(ctx, GetSortedLines(ctx, GetGroupCount(_keyCount), sortKeys.ToArray()));
        }

        /// <summary>
        /// Get values that have the order of the totals or of the keys. If one of them is an array or a reference, the values are the positions.
        /// </summary>
        private static ScalarValue[] GetSortValues(CalcContext ctx, AnyValue[] totals)
        {
            var values = ctx.AllocateArray<ScalarValue>(totals.Length);
            var hasOnlyScalars = true;
            for (var i = 0; i < totals.Length; ++i)
                hasOnlyScalars &= totals[i].TryPickScalar(out values[i], out _);

            if (hasOnlyScalars)
                return values;

            var comparer = new GroupTotalComparer(ctx);
            var sorted = ctx.AllocateArray<int>(totals.Length);
            for (var i = 0; i < sorted.Length; ++i)
                sorted[i] = i;

            sorted = MergeSort(ctx, sorted, (x, y) => comparer.Compare(totals[x], totals[y]) is var result && result != 0 ? result : x.CompareTo(y));
            var position = 0;
            for (var i = 0; i < sorted.Length; ++i)
            {
                if (i > 0 && comparer.Compare(totals[sorted[i - 1]], totals[sorted[i]]) != 0)
                    position = i;

                // A blank total is the last one in both directions.
                values[sorted[i]] = totals[sorted[i]].IsBlank ? ScalarValue.Blank : position;
            }

            return values;
        }

        private static SortKey ToSortKey(ScalarValue[] values, bool descending = false)
        {
            return new SortKey(new LiteralArray(values.Length, 1, values), 0, descending);
        }

        /// <summary>
        /// Add the totals to the sorted groups.
        /// </summary>
        private Line[] GetLines(CalcContext ctx, int[] sorted)
        {
            var lines = ctx.AllocateArray<Line>(LineCount);
            var count = 0;
            var isTotalFirst = _totalDepth < 0;
            var totalLevels = Math.Min(Math.Abs(_totalDepth), _keyCount);
            for (var i = 0; i < sorted.Length; ++i)
            {
                ctx.ThrowIfCancelled();
                var line = new Line(_keyCount, sorted[i]);
                if (isTotalFirst)
                    AddTotals(line, i > 0 ? new Line(_keyCount, sorted[i - 1]) : null);

                lines[count++] = line;
                if (!isTotalFirst)
                    AddTotals(line, i + 1 < sorted.Length ? new Line(_keyCount, sorted[i + 1]) : null);
            }

            return lines;

            // Add the totals of the groups that contain the line, but not the neighbor.
            void AddTotals(Line line, Line? neighbor)
            {
                var start = count;
                while (line.Level > 0)
                {
                    line = GetParent(line);
                    neighbor = neighbor is { } next ? GetParent(next) : null;
                    if (line == neighbor)
                        break;

                    if (line.Level < totalLevels)
                        lines[count++] = line;
                }

                if (isTotalFirst)
                    lines.AsSpan(start, count - start).Reverse();
            }
        }
    }

    /// <summary>
    /// Calculates the functions for the groups.
    /// </summary>
    private sealed class Calculator
    {
        /// <summary>
        /// The maximum number of lists of rows in the memory. A cell of the result needs one or two of them.
        /// </summary>
        private const int MaxBuckets = 8;

        private readonly CalcContext _ctx;
        private readonly Array _values;
        private readonly Source _source;
        private readonly Axis _rowAxis;
        private readonly Axis _columnAxis;
        private readonly Column[] _columns;
        private readonly int _relativeTo;
        private readonly Dictionary<(int RowLevel, int ColumnLevel), Buckets> _buckets = new();

        /// <summary>
        /// The results that the sort needed. The result of the function also has them.
        /// </summary>
        private readonly Dictionary<(Line Row, Line Column, int Index), AnyValue> _totals = new();

        /// <summary>
        /// The sums of the totals for <c>PERCENTOF</c>.
        /// </summary>
        private readonly Dictionary<(Line Row, Line Column, int Value), AnyValue> _sums = new();

        internal Calculator(CalcContext ctx, Array values, Source source, Axis rowAxis, Axis columnAxis, Column[] columns, int relativeTo)
        {
            _ctx = ctx;
            _values = values;
            _source = source;
            _rowAxis = rowAxis;
            _columnAxis = columnAxis;
            _columns = columns;
            _relativeTo = relativeTo;
        }

        internal AnyValue[] GetTotals(int level, int columnIndex, bool isRowAxis)
        {
            var totals = _ctx.AllocateArray<AnyValue>((isRowAxis ? _rowAxis : _columnAxis).GetGroupCount(level));
            for (var group = 0; group < totals.Length; ++group)
            {
                var line = new Line(level, group);
                var (row, column) = isRowAxis ? (line, default(Line)) : (default, line);
                var result = Calculate(row, column, columnIndex);
                _totals[(row, column, columnIndex)] = result;
                totals[group] = result;
            }

            return totals;
        }

        /// <summary>
        /// Calculate one cell of the result. A cell without a row is an empty text.
        /// </summary>
        internal AnyValue Calculate(Line row, Line column, int columnIndex)
        {
            _ctx.ThrowIfCancelled();
            if (_totals.Count > 0 && _totals.TryGetValue((row, column, columnIndex), out var total))
                return total;

            var (value, function) = _columns[columnIndex];
            if (GetGroup(value, row, column) is not { } group)
                return string.Empty;

            if (function.MinArguments <= 1)
                return Call(function, [group]);

            var (totalRow, totalColumn) = _relativeTo switch
            {
                0 => (default, column),
                1 => (row, default),
                2 => (default, default),
                3 => (row, _columnAxis.GetParent(column)),
                _ => (_rowAxis.GetParent(row), column)
            };

            // The total contains the group, so it has a row.
            if (function is not FunctionLambda { Label: "PERCENTOF" })
                return Call(function, [group, GetGroup(value, totalRow, totalColumn)!]);

            // Many cells have the same total, so calculate its sum only one time.
            if (!_sums.TryGetValue((totalRow, totalColumn, value), out var sum))
            {
                sum = MathTrig.Sum(_ctx, [GetGroup(value, totalRow, totalColumn)!]);
                _sums.Add((totalRow, totalColumn, value), sum);
            }

            return Call(function, [group, sum]);
        }

        private AnyValue Call(LambdaArray function, AnyValue[] args)
        {
            var result = function.CallForItem(_ctx, args);
            if (result.IsLambda)
                return XLError.Calculation;

            if (result.TryPickScalar(out var scalar, out var collection))
                return scalar.ToAnyValue();

            // A cell of the result has one value, so an array is #VALUE! there, also with one item. Another function can read the array.
            if (result.TryPickArray(out var array))
                return new GroupResultArray(array);

            // A cell of the result also shows #VALUE! for a reference. Excel does not give the items of a range to all formulas.
            if (!result.TryPickReference(out var reference, out _) || !reference.IsSingleCell())
                CalculationRecorder.Current?.EngineDifference();

            return result;
        }

        private GroupArray? GetGroup(int value, Line row, Line column)
        {
            if (!_buckets.TryGetValue((row.Level, column.Level), out var buckets))
            {
                if (_buckets.Count == MaxBuckets)
                    _buckets.Clear();

                buckets = CreateBuckets(row.Level, column.Level);
                _buckets.Add((row.Level, column.Level), buckets);
            }

            var bucket = row.Group * _columnAxis.GetGroupCount(column.Level) + column.Group;
            var start = buckets.Starts[bucket];
            var count = buckets.Starts[bucket + 1] - start;
            if (count == 0)
                return null;

            // The last row can represent many blank rows.
            var hasLastRow = buckets.Rows[start + count - 1] == _source.Rows[^1];
            return new GroupArray(_values, value, buckets.Rows, start, count, hasLastRow ? _source.LastRowCount - 1 : 0);
        }

        /// <summary>
        /// Sort the rows by their group with a counting sort. The rows of a group keep their order.
        /// </summary>
        private Buckets CreateBuckets(int rowLevel, int columnLevel)
        {
            var rowGroups = _rowAxis.GetGroups(rowLevel);
            var columnGroups = _columnAxis.GetGroups(columnLevel);
            var columnCount = _columnAxis.GetGroupCount(columnLevel);

            // The size of the result has a limit, so the number of groups is not too large.
            var starts = _ctx.AllocateArray<int>(_rowAxis.GetGroupCount(rowLevel) * columnCount + 2);
            for (var i = 0; i < rowGroups.Length; ++i)
                starts[rowGroups[i] * columnCount + columnGroups[i] + 2]++;

            for (var i = 2; i < starts.Length; ++i)
                starts[i] += starts[i - 1];

            _ctx.ThrowIfCancelled();
            var rows = _ctx.AllocateArray<int>(rowGroups.Length);
            for (var i = 0; i < rows.Length; ++i)
                rows[starts[rowGroups[i] * columnCount + columnGroups[i] + 1]++] = _source.Rows[i];

            return new Buckets(rows, starts);
        }

        /// <param name="Rows">The rows of the array, sorted by their bucket.</param>
        /// <param name="Starts">The index of the first row of each bucket. The next item is the end.</param>
        private readonly record struct Buckets(int[] Rows, int[] Starts);
    }

    /// <summary>
    /// The row fields, the column fields or the values that a formula omits. All rows are in one group.
    /// </summary>
    private sealed class OmittedFields : Array
    {
        internal static readonly OmittedFields Instance = new();

        public override int Width => 0;

        public override int Height => 0;

        public override ScalarValue this[int y, int x] => throw new ArgumentOutOfRangeException(nameof(x));
    }

    /// <summary>
    /// The values of a group in one column.
    /// </summary>
    private sealed class GroupArray : Array
    {
        private readonly Array _values;
        private readonly int _column;
        private readonly int[] _rows;
        private readonly int _start;
        private readonly int _count;
        private readonly int _blankCount;

        internal GroupArray(Array values, int column, int[] rows, int start, int count, int blankCount)
        {
            _values = values;
            _column = column;
            _rows = rows;
            _start = start;
            _count = count;
            _blankCount = blankCount;
        }

        public override int Width => 1;

        public override int Height => _count + _blankCount;

        public override int UsedHeight => _count;

        public override int ViewDepth => _values.ViewDepth + 1;

        public override ScalarValue this[int y, int x] => y < _count ? _values[_rows[_start + y], _column] : ScalarValue.Blank;
    }
}
