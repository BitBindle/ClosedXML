using System;
using static ClosedXML.Excel.CalcEngine.Functions.DynamicArrays;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that call a lambda for each item, row or column of an array.
/// </summary>
internal static class LambdaFunctions
{
    /// <summary>
    /// A blank item of an array. A lambda sees a blank value as an omitted argument.
    /// </summary>
    private static readonly ScalarArray BlankItem = new(ScalarValue.Blank, 1, 1);

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterLambdaFunction("BYCOL", 2, 2, ByCol, ArrayFlags, FunctionDefinition.LastParameter, AllowRange.All); // Calls a lambda for each column of an array
        ce.RegisterLambdaFunction("BYROW", 2, 2, ByRow, ArrayFlags, FunctionDefinition.LastParameter, AllowRange.All); // Calls a lambda for each row of an array
        ce.RegisterFunction("ISOMITTED", 1, 1, static (_, args) => args[0].IsBlank, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All); // Checks if a call of a lambda omits an argument
        ce.RegisterLambdaFunction("MAKEARRAY", 3, 3, MakeArray, FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.KeepsSingleValue | FunctionFlags.Future, FunctionDefinition.LastParameter, AllowRange.Only, 2); // Returns an array whose items are the results of a lambda for a row and a column
        ce.RegisterLambdaFunction("MAP", 2, 255, Map, ArrayFlags, FunctionDefinition.LastParameter, AllowRange.All); // Calls a lambda for the items at the same position of one or more arrays
        ce.RegisterLambdaFunction("REDUCE", 3, 3, Reduce, ArrayFlags, FunctionDefinition.LastParameter, AllowRange.All); // Returns the last result of a lambda that gets its previous result and the next item of an array
        ce.RegisterLambdaFunction("SCAN", 3, 3, Scan, ArrayFlags, FunctionDefinition.LastParameter, AllowRange.All); // Returns each result of a lambda that gets its previous result and the next item of an array
    }

    /// <summary>
    /// Does the function call the lambda in its last argument?
    /// </summary>
    /// <param name="name">The name of the function without a prefix.</param>
    internal static bool CallsLastArgument(ReadOnlySpan<char> name)
    {
        return Is(name, "MAP") || Is(name, "REDUCE") || Is(name, "SCAN") || Is(name, "BYROW") || Is(name, "BYCOL") || Is(name, "MAKEARRAY");

        static bool Is(ReadOnlySpan<char> name, string function) => name.Equals(function, StringComparison.OrdinalIgnoreCase);
    }

    private static AnyValue ByCol(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetLambda(args, 1, out var lambda) || !Items.TryCreate(args[0], ctx, out var items))
            return XLError.IncompatibleValue;

        var array = items.Values;
        return Calculate(ctx, lambda, 1, array.Width, () => (1, array.UsedWidth), (_, column) => [items.GetColumn(column)]);
    }

    private static AnyValue ByRow(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetLambda(args, 1, out var lambda) || !Items.TryCreate(args[0], ctx, out var items))
            return XLError.IncompatibleValue;

        var array = items.Values;
        return Calculate(ctx, lambda, array.Height, 1, () => (array.UsedHeight, 1), (row, _) => [items.GetRow(row)]);
    }

    private static AnyValue MakeArray(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetNumber(args, 0, 1, ctx, out var rows, out var error) || !TryGetNumber(args, 1, 1, ctx, out var columns, out error))
            return error;

        rows = XLMath.ToWholeNumber(rows);
        columns = XLMath.ToWholeNumber(columns);
        if (rows < 1 || columns < 1 || !TryGetLambda(args, 2, out var lambda))
            return XLError.IncompatibleValue;

        if (!ArrayShape.IsValidSize(rows, columns))
            return XLError.NumberInvalid;

        return Calculate(ctx, lambda, (int)rows, (int)columns, () => ((int)rows, (int)columns), static (row, column) => [row + 1, column + 1]);
    }

    private static AnyValue Map(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetLambda(args, args.Length - 1, out var lambda))
            return XLError.IncompatibleValue;

        var arrays = new Items[args.Length - 1];
        var (height, width) = (0, 0);
        for (var i = 0; i < arrays.Length; ++i)
        {
            if (!Items.TryCreate(args[i], ctx, out arrays[i]))
                return XLError.IncompatibleValue;

            height = Math.Max(height, arrays[i].Values.Height);
            width = Math.Max(width, arrays[i].Values.Width);
        }

        return Calculate(ctx, lambda, height, width, GetUsedSize, (row, column) => System.Array.ConvertAll(arrays, items => items.GetItem(row, column)));

        (int Height, int Width) GetUsedSize()
        {
            var (usedHeight, usedWidth) = (0, 0);
            foreach (var items in arrays)
            {
                // A smaller array has #N/A after its last row and column, so not all items after the used size are equal.
                var array = items.Values;
                if (array.Height < height || array.Width < width)
                    return (height, width);

                usedHeight = Math.Max(usedHeight, array.UsedHeight);
                usedWidth = Math.Max(usedWidth, array.UsedWidth);
            }

            return (usedHeight, usedWidth);
        }
    }

    private static AnyValue Reduce(CalcContext ctx, Span<AnyValue> args)
    {
        return Accumulate(ctx, args, keepsResults: false);
    }

    private static AnyValue Scan(CalcContext ctx, Span<AnyValue> args)
    {
        return Accumulate(ctx, args, keepsResults: true);
    }

    private static AnyValue Accumulate(CalcContext ctx, Span<AnyValue> args, bool keepsResults)
    {
        if (!TryGetLambda(args, 2, out var lambda) || !Items.TryCreate(args[1], ctx, out var items))
            return XLError.IncompatibleValue;

        var array = items.Values;
        var (height, width) = (array.Height, array.Width);
        if (keepsResults && !ArrayShape.IsValidSize(height, width))
            return XLError.NumberInvalid;

        // Without an initial value, the first item is the first result.
        var usesFirstItem = args[0].IsBlank;
        var accumulator = usesFirstItem ? items.GetItem(0, 0) : args[0];
        var results = keepsResults ? new ResultRows(ctx, height, width) : null;
        var callCount = 0;
        for (var row = 0; row < height; ++row)
        {
            // The calculation of a cell can increase the used size.
            var (usedHeight, usedWidth) = (array.UsedHeight, array.UsedWidth);
            for (var column = 0; column < width; ++column)
            {
                var isUnchanged = false;
                if (!usesFirstItem || row > 0 || column > 0)
                {
                    if (++callCount > SpillTracker.MaxCells)
                        return XLError.NumberInvalid;

                    var result = lambda.CallForItem(ctx, [accumulator, items.GetItem(row, column)]);
                    isUnchanged = (row >= usedHeight || column >= usedWidth) && IsSame(accumulator, result);
                    accumulator = result;
                }

                var value = ScalarValue.Blank;
                if (results is not null)
                {
                    if (!TryGetItem(accumulator, ctx, out value))
                        return XLError.Calculation;

                    results.Set(row, column, value);
                }

                // The other blank cells have the same result. They can be all other cells, or the end of the row.
                if (!isUnchanged || !lambda.HasSameResultForBlankCells)
                    continue;

                if (row >= usedHeight)
                {
                    results?.SetRow(row, column + 1, value);
                    return results is null ? accumulator : results.ToArray(row + 1, value);
                }

                results?.SetRow(row, column + 1, value);
                break;
            }
        }

        return results is null ? accumulator : results.ToArray(height, ScalarValue.Blank);
    }

    /// <summary>
    /// Create an array from the results of a lambda.
    /// </summary>
    /// <param name="ctx">The context of the formula.</param>
    /// <param name="lambda">The lambda.</param>
    /// <param name="height">The number of rows of the result.</param>
    /// <param name="width">The number of columns of the result.</param>
    /// <param name="getUsedSize">
    /// Get the number of rows and columns up to the last one that can have a value. The arguments of the lambda for all other
    /// items are blank cells.
    /// </param>
    /// <param name="getArguments">Get the arguments of the lambda for an item of the result.</param>
    private static AnyValue Calculate(CalcContext ctx, LambdaArray lambda, int height, int width, Func<(int Height, int Width)> getUsedSize, Func<int, int, AnyValue[]> getArguments)
    {
        if (!ArrayShape.IsValidSize(height, width))
            return XLError.NumberInvalid;

        while (true)
        {
            var usedSize = getUsedSize();
            var (rows, columns) = (Math.Max(usedSize.Height, 1), Math.Max(usedSize.Width, 1));

            // The last item is blank, if a row or a column is after the used size.
            var padding = ScalarValue.Blank;
            var hasPadding = (rows < height || columns < width) && lambda.HasSameResultForBlankCells;
            if (!hasPadding)
                (rows, columns) = (height, width);
            else if (!TryGetItem(lambda.CallForItem(ctx, getArguments(height - 1, width - 1)), ctx, out padding))
                return XLError.Calculation;

            var results = ctx.AllocateArray<ScalarValue>(rows, columns);
            for (var row = 0; row < rows; ++row)
            {
                for (var column = 0; column < columns; ++column)
                {
                    if (!TryGetItem(lambda.CallForItem(ctx, getArguments(row, column)), ctx, out results[row, column]))
                        return XLError.Calculation;
                }
            }

            if (!hasPadding)
                return new ConstArray(results);

            // The calculation of a cell can increase the used size. Then calculate the items again.
            if (getUsedSize() == usedSize)
                return new ResizedArray(new ConstArray(results), height, width, padding);
        }
    }

    /// <summary>
    /// Get the lambda from an argument. The lambda must accept one value for each other argument. The parameters of
    /// <c>MAKEARRAY</c>, <c>REDUCE</c> and <c>SCAN</c> have the same count.
    /// </summary>
    private static bool TryGetLambda(Span<AnyValue> args, int parameterCount, out LambdaArray lambda)
    {
        lambda = null!;
        if (!args[^1].TryPickArray(out var array) || array is not LambdaArray function || !function.AcceptsArgumentCount(parameterCount))
            return false;

        lambda = function;
        return true;
    }

    /// <summary>
    /// Get an item of an array from the result of a lambda. The result can be an array with one item.
    /// </summary>
    private static bool TryGetItem(AnyValue result, CalcContext ctx, out ScalarValue item)
    {
        if (result.TryPickScalar(out item, out var collection))
            return true;

        if (!collection.TryPickT0(out var array, out var reference))
            return reference.TryGetSingleCellValue(out item, ctx);

        if (array.Width != 1 || array.Height != 1 || array is LambdaArray)
            return false;

        item = array[0, 0];
        return true;
    }

    private static bool IsSame(AnyValue left, AnyValue right)
    {
        if (left.TryPickReference(out var leftReference, out _))
            return right.TryPickReference(out var rightReference, out _) && ReferenceEquals(leftReference, rightReference);

        if (!left.TryPickScalar(out var leftValue, out _) || !right.TryPickScalar(out var rightValue, out _))
            return false;

        if (leftValue.TryPickNumber(out var leftNumber))
            return rightValue.TryPickNumber(out var rightNumber) && leftNumber.Equals(rightNumber);

        if (leftValue.TryPickText(out var leftText, out _))
            return rightValue.TryPickText(out var rightText, out _) && leftText == rightText;

        if (leftValue.TryPickLogical(out var leftLogical))
            return rightValue.TryPickLogical(out var rightLogical) && leftLogical == rightLogical;

        if (leftValue.TryPickError(out var leftError))
            return rightValue.TryPickError(out var rightError) && leftError == rightError;

        return rightValue.IsBlank;
    }

    /// <summary>
    /// The items of an argument. An item of a reference is a reference to one cell, so the lambda can use its position.
    /// </summary>
    private sealed class Items
    {
        private readonly XLRangeAddress? _area;

        private Items(Array values, XLRangeAddress? area)
        {
            Values = values;
            _area = area;
        }

        internal Array Values { get; }

        /// <summary>
        /// Create the items. An error is an array with one item. A reference with more than one area is not an array.
        /// </summary>
        internal static bool TryCreate(AnyValue value, CalcContext ctx, out Items items)
        {
            items = null!;
            XLRangeAddress? area = null;
            if (value.IsReference)
            {
                if (!value.TryPickArea(out var address, out _))
                    return false;

                area = address;
            }

            // An array of values can't have a lambda.
            if (value.IsLambda)
                return false;

            if (area is not null)
                items = new Items(new ReferenceArray(area.Value, ctx), area);
            else if (value.TryPickScalar(out var scalar, out var collection))
                items = new Items(new ScalarArray(scalar, 1, 1), null);
            else if (collection.TryPickT0(out var array, out _))
                items = new Items(array, null);

            return true;
        }

        /// <summary>
        /// Get the item, or <c>#N/A</c> after the last row or column.
        /// </summary>
        internal AnyValue GetItem(int row, int column)
        {
            if (row >= Values.Height || column >= Values.Width)
                return XLError.NoValueAvailable;

            if (_area is not null)
                return GetArea(row, column, row, column);

            if (Values is ReferencesArray references)
                return references.GetItem(row, column);

            var item = Values[row, column];
            return item.IsBlank ? BlankItem : item.ToAnyValue();
        }

        internal AnyValue GetRow(int row)
        {
            return _area is not null
                ? GetArea(row, 0, row, Values.Width - 1)
                : new SlicedArray(Values, row, 1, 0, Values.Width);
        }

        internal AnyValue GetColumn(int column)
        {
            return _area is not null
                ? GetArea(0, column, Values.Height - 1, column)
                : new SlicedArray(Values, 0, Values.Height, column, 1);
        }

        private AnyValue GetArea(int firstRow, int firstColumn, int lastRow, int lastColumn)
        {
            var first = _area!.Value.FirstAddress;
            var area = new Area(first.RowNumber + firstRow, first.ColumnNumber + firstColumn, first.RowNumber + lastRow, first.ColumnNumber + lastColumn);
            return new Reference(XLRangeAddress.FromSheetRange(_area.Value.Worksheet, area));
        }
    }

    /// <summary>
    /// The results of <c>SCAN</c>. The rows get memory only when they have a result, because the last rows are often the same.
    /// </summary>
    private sealed class ResultRows
    {
        private readonly CalcContext _ctx;
        private readonly int _height;
        private readonly int _width;
        private ScalarValue[,] _rows;

        internal ResultRows(CalcContext ctx, int height, int width)
        {
            _ctx = ctx;
            _height = height;
            _width = width;
            _rows = ctx.AllocateArray<ScalarValue>(Math.Min(height, 16), width);
        }

        internal void Set(int row, int column, ScalarValue value)
        {
            var count = _rows.GetLength(0);
            if (row >= count)
            {
                var rows = _ctx.AllocateArray<ScalarValue>((int)Math.Min(_height, 2L * count), _width);
                System.Array.Copy(_rows, rows, _rows.Length);
                _rows = rows;
            }

            _rows[row, column] = value;
        }

        /// <summary>
        /// Set the value of all columns from the <paramref name="firstColumn"/>.
        /// </summary>
        internal void SetRow(int row, int firstColumn, ScalarValue value)
        {
            for (var column = firstColumn; column < _width; ++column)
                _rows[row, column] = value;
        }

        /// <summary>
        /// Get the result with a <paramref name="padding"/> for the rows after <paramref name="rowCount"/>.
        /// </summary>
        internal Array ToArray(int rowCount, ScalarValue padding)
        {
            // The array can have rows without a result. They get the padding.
            var array = new ConstArray(_rows);
            var rows = rowCount < _rows.GetLength(0) ? new SlicedArray(array, 0, rowCount, 0, _width) : (Array)array;
            return rowCount < _height ? new ResizedArray(rows, _height, _width, padding) : rows;
        }
    }
}
