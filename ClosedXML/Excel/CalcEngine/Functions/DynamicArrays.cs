using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.ExceptionServices;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that Excel added with the dynamic arrays. The result of most of them is an array.
/// </summary>
internal static class DynamicArrays
{
    internal const FunctionFlags ArrayFlags = FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.ArrayParameters | FunctionFlags.KeepsSingleValue | FunctionFlags.Future;

    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("FILTER", 2, 3, Filter, ArrayFlags, AllowRange.All); // Filters an array with an array of logical values
        ce.RegisterFunction("SEQUENCE", 1, 4, Sequence, FunctionFlags.Scalar | FunctionFlags.ReturnsArray | FunctionFlags.KeepsSingleValue | FunctionFlags.Future); // Returns an array of sequential numbers
        ce.RegisterFunction("SORT", 1, 4, Sort, ArrayFlags, AllowRange.Except, 3); // Sorts the rows or columns of an array by its own rows or columns
        ce.RegisterFunction("SORTBY", 2, 255, SortBy, ArrayFlags, AllowRange.All); // Sorts the rows or columns of an array by other arrays
        ce.RegisterFunction("UNIQUE", 1, 3, Unique, ArrayFlags, AllowRange.Only, 0); // Returns the different rows or columns of an array
        ce.RegisterSingleResultFunction("XLOOKUP", 3, 6, XLookup, ArrayFlags, (3, 3), AllowRange.Only, 1, 2, 3); // Searches an array and returns the item of a different array
        ce.RegisterFunction("XMATCH", 2, 4, XMatch, FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.KeepsSingleValue | FunctionFlags.Future, AllowRange.Only, 1); // Returns the position of an item in an array

        ce.RefuseSheetRanges(XLError.CellReference, "SORT", "SORTBY", "UNIQUE");
        ce.UseValueErrorForSheetRangeResult("SORT");
        ce.UseFirstLookupValue("XLOOKUP");
        ce.UseOneResultForOperator("XLOOKUP");
        ce.UseAllCellsForOperator("XLOOKUP");
    }

    private static AnyValue Filter(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetArray(args[0], ctx, out var array, out var error) || !TryGetArray(args[1], ctx, out var include, out error))
            return error;

        var filterRows = include.Width == 1 && include.Height == array.Height;
        if (!filterRows && !(include.Height == 1 && include.Width == array.Width))
            return XLError.IncompatibleValue;

        var count = filterRows ? include.Height : include.Width;
        var included = ctx.AllocateArray<int>(count);
        var includedCount = 0;
        for (var i = 0; i < count; ++i)
        {
            ctx.ThrowIfCancelled();
            var item = filterRows ? include[i, 0] : include[0, i];
            if (!item.TryCoerceLogicalOrBlankOrNumberOrText(out var isIncluded, out error))
                return error;

            if (isIncluded)
                included[includedCount++] = i;
        }

        if (includedCount > 0)
            return Select(array, new ArraySegment<int>(included, 0, includedCount), filterRows);

        if (args.Length < 3 || args[2].IsBlank)
            return XLError.Calculation;

        // In a normal formula, the parameter uses only the first value of an array of GROUPBY, also in an argument of SUMPRODUCT.
        var emptyResult = ctx.IntersectsArrayOfGroup ? GroupResultArray.ToFirstValue(args[2]) : args[2];

        // The result is always an array, also for a reference.
        return TryGetArray(emptyResult, ctx, out var ifEmpty, out error) ? ifEmpty : error;
    }

    private static AnyValue Sequence(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetNumber(args, 0, 1, ctx, out var rows, out var error) ||
            !TryGetNumber(args, 1, 1, ctx, out var columns, out error) ||
            !TryGetNumber(args, 2, 1, ctx, out var start, out error) ||
            !TryGetNumber(args, 3, 1, ctx, out var step, out error))
            return error;

        rows = XLMath.ToWholeNumber(rows);
        columns = XLMath.ToWholeNumber(columns);
        if (rows < 0 || columns < 0)
            return XLError.IncompatibleValue;

        // Excel has no empty array.
        if (rows == 0 || columns == 0)
            return XLError.Calculation;

        // An operator on the array allocates memory for each element. So the array has the limit of a spill range.
        if (rows > XLHelper.MaxRowNumber || columns > XLHelper.MaxColumnNumber || rows * columns > SpillTracker.MaxCells)
            return XLError.IncompatibleValue;

        return new SequenceArray((int)rows, (int)columns, start, step);
    }

    private static AnyValue Sort(CalcContext ctx, Span<AnyValue> args)
    {
        // Excel returns the first error of the arguments, and then it checks their values.
        if (!TryGetArrayWithoutError(args[0], ctx, out var array, out var error))
            return error;

        foreach (var arg in args[1..])
        {
            if (arg.TryPickSingleError(ctx, out error))
                return error;
        }

        if (!TryGetLogical(args, 3, ctx, out var byColumn, out error))
            return error;

        var indexes = GetOptionalArray(args, 1, ctx);
        var orders = GetOptionalArray(args, 2, ctx);
        var keyCount = indexes.Width * indexes.Height;
        var orderCount = orders.Width * orders.Height;
        if ((indexes.Width > 1 && indexes.Height > 1) || (orders.Width > 1 && orders.Height > 1))
            return XLError.IncompatibleValue;

        // One order applies to all rows or columns of the sort.
        if (orderCount != 1 && orderCount != keyCount)
            return XLError.IncompatibleValue;

        // The array has the sorted lines in rows, so the code is the same for both directions.
        var lines = byColumn ? new TransposedArray(array) : array;

        // A repeated index also counts. The error of an item in a list is not the result.
        if (keyCount > lines.Width || HasError(ctx, indexes) || HasError(ctx, orders))
            return XLError.IncompatibleValue;

        var hasKey = ctx.AllocateArray<bool>(lines.Width);
        var keys = new List<SortKey>();
        for (var i = 0; i < keyCount; ++i)
        {
            ctx.ThrowIfCancelled();
            if (!GetItem(indexes, i).ToNumber(ctx).TryPickT0(out var index, out error))
                return error;

            index = XLMath.ToLowerWholeNumber(index);
            if (index < 1 || index > lines.Width)
                return XLError.IncompatibleValue;

            if (!TryGetOrder(GetItem(orders, orderCount == 1 ? 0 : i), ctx, out var descending, out error))
                return error;

            // A repeated index doesn't change the order, but it needs memory for its values.
            ref var isRepeated = ref hasKey[(int)index - 1];
            if (!isRepeated)
                keys.Add(new SortKey(lines, (int)index - 1, descending));

            isRepeated = true;
        }

        return Select(array, GetSortedLines(ctx, lines.Height, keys.ToArray()), !byColumn);

        static Array GetOptionalArray(Span<AnyValue> args, int index, CalcContext ctx)
        {
            if (index >= args.Length || args[index].IsBlank)
                return new ScalarArray(1, 1, 1);

            return args[index].TryPickSingleOrMultiValue(out var scalar, out var multi, ctx)
                ? new ScalarArray(scalar, 1, 1)
                : multi;
        }

        static ScalarValue GetItem(Array vector, int index) => vector.Width == 1 ? vector[index, 0] : vector[0, index];

        static bool HasError(CalcContext ctx, Array vector)
        {
            foreach (var item in vector)
            {
                ctx.ThrowIfCancelled();
                if (item.IsError)
                    return true;
            }

            return false;
        }
    }

    private static AnyValue SortBy(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetArrayWithoutError(args[0], ctx, out var array, out var error))
            return error;

        var keys = new SortKey[args.Length / 2];
        var sortRows = false;
        for (var i = 0; i < keys.Length; ++i)
        {
            if (!TryGetArrayWithoutError(args[2 * i + 1], ctx, out var by, out error))
                return error;

            var isColumn = by.Width == 1 && by.Height == array.Height;
            var isRow = by.Height == 1 && by.Width == array.Width;
            if (i == 0)
                sortRows = isColumn;

            if (sortRows ? !isColumn : !isRow)
                return XLError.IncompatibleValue;

            var descending = false;
            var orderIndex = 2 * i + 2;
            if (orderIndex < args.Length && !args[orderIndex].IsBlank)
            {
                if (!TryGetArray(args[orderIndex], ctx, out var order, out error))
                    return error;

                if (order.Width > 1 || order.Height > 1)
                    return XLError.IncompatibleValue;

                if (!TryGetOrder(order[0, 0], ctx, out descending, out error))
                    return error;
            }

            keys[i] = new SortKey(sortRows ? by : new TransposedArray(by), 0, descending);
        }

        return Select(array, GetSortedLines(ctx, sortRows ? array.Height : array.Width, keys), sortRows);
    }

    private static AnyValue Unique(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetArrayWithoutError(args[0], ctx, out var array, out var error) ||
            !TryGetLogical(args, 1, ctx, out var byColumn, out error) ||
            !TryGetLogical(args, 2, ctx, out var exactlyOnce, out error))
            return error;

        var lines = byColumn ? new TransposedArray(array) : array;
        var comparer = new LineComparer(lines, ctx.Culture, comparesReferences: true);

        // A hash table of the first line of each group of equal lines. The arrays use the memory limit of the
        // calculation, but a dictionary does not. The table has the line number + 1, so 0 is the end of a chain.
        var chains = ctx.AllocateArray<int>(lines.Height);
        var next = ctx.AllocateArray<int>(lines.Height);
        var hashCodes = ctx.AllocateArray<int>(lines.Height);
        var counts = ctx.AllocateArray<int>(lines.Height);
        for (var i = 0; i < lines.Height; ++i)
        {
            ctx.ThrowIfCancelled();
            hashCodes[i] = comparer.GetHashCode(i);
            ref var chain = ref chains[(int)((uint)hashCodes[i] % (uint)chains.Length)];
            var first = chain;
            while (first != 0 && (hashCodes[first - 1] != hashCodes[i] || !comparer.Equals(first - 1, i)))
                first = next[first - 1];

            if (first != 0)
            {
                ++counts[first - 1];
                continue;
            }

            counts[i] = 1;
            next[i] = chain;
            chain = i + 1;
        }

        var selected = ctx.AllocateArray<int>(lines.Height);
        var selectedCount = 0;
        for (var i = 0; i < counts.Length; ++i)
        {
            if (exactlyOnce ? counts[i] == 1 : counts[i] > 0)
                selected[selectedCount++] = i;
        }

        return selectedCount > 0 ? Select(array, new ArraySegment<int>(selected, 0, selectedCount), !byColumn) : XLError.Calculation;
    }

    private static AnyValue XMatch(CalcContext ctx, Span<AnyValue> args)
    {
        var error = FindItem(ctx, args, 2, out _, out var index);
        if (error is not null)
            return error.Value;

        return index < 0 ? XLError.NoValueAvailable : index + 1;
    }

    private static AnyValue XLookup(CalcContext ctx, Span<AnyValue> args)
    {
        var error = FindItem(ctx, args, 4, out var lookupArray, out var index);
        if (error is not null)
            return error.Value;

        // If the return array is a reference, the result is also a reference. So a formula can use it as one, e.g. in ROW.
        var hasArea = args[2].TryPickArea(out var area, out _);
        Array? returnArray = null;
        if (!hasArea && !TryGetArray(args[2], ctx, out returnArray, out var returnError))
            return returnError;

        var width = hasArea ? area.ColumnSpan : returnArray!.Width;
        var height = hasArea ? area.RowSpan : returnArray!.Height;
        var returnsRow = lookupArray!.Width == 1 && lookupArray.Height == height;
        if (!returnsRow && !(lookupArray.Height == 1 && lookupArray.Width == width))
            return XLError.IncompatibleValue;

        if (index < 0)
        {
            if (args.Length < 4 || args[3].IsBlank)
                return XLError.NoValueAvailable;

            // The argument can be a 1x1 array for a blank value. The result is the value, so other functions can use it.
            return args[3].TryPickArray(out var fallback) && fallback is { Width: 1, Height: 1 } and not LambdaArray
                ? fallback.GetItem(0, 0)
                : args[3];
        }

        if (!hasArea)
        {
            if (returnArray is LambdaArray)
                return returnArray;

            var found = returnsRow
                ? new SlicedArray(returnArray!, index, 1, 0, width)
                : new SlicedArray(returnArray!, 0, height, index, 1);

            // The result is the reference or the lambda, not an array with one of them.
            return found is { HasReferences: true, Width: 1, Height: 1 } && found.GetItem(0, 0) is var foundItem && (foundItem.IsReference || foundItem.IsLambda)
                ? foundItem
                : found;
        }

        var first = Area.FromRangeAddress(area).FirstPoint;
        var item = returnsRow
            ? new Area(first.Row + index, first.Column, first.Row + index, first.Column + width - 1)
            : new Area(first.Row, first.Column + index, first.Row + height - 1, first.Column + index);
        return new Reference(XLRangeAddress.FromSheetRange(area.Worksheet, item));
    }

    /// <summary>
    /// Find the first argument in the second one, for XLOOKUP and XMATCH.
    /// </summary>
    /// <param name="ctx">The calculation context.</param>
    /// <param name="args">The arguments of the function.</param>
    /// <param name="modeIndex">The index of the match mode. The search mode is after it.</param>
    /// <param name="lookupArray">The array of the search. It has one row or one column.</param>
    /// <param name="index">The 0-based index of the found item, or -1.</param>
    private static XLError? FindItem(CalcContext ctx, Span<AnyValue> args, int modeIndex, out Array? lookupArray, out int index)
    {
        index = -1;
        lookupArray = null;
        if (!ToScalarValue(args[0], ctx).TryPickT0(out var target, out var error) || target.TryPickError(out error))
            return error;

        // Excel reads the arguments in their order. An empty argument is not a blank cell.
        for (var i = 1; i < modeIndex && i < 3; ++i)
        {
            if (args[i].TryPickError(out error))
                return error;

            if (args[i].IsBlank)
                return XLError.IncompatibleValue;
        }

        var isUnion = args[1].IsUnion;
        if ((!isUnion && !TryGetArray(args[1], ctx, out lookupArray, out error)) ||
            !TryGetNumber(args, modeIndex, 0, ctx, out var matchNumber, out error) ||
            !TryGetNumber(args, modeIndex + 1, 1, ctx, out var searchNumber, out error))
            return error;

        var matchMode = XLMath.ToLowerWholeNumber(matchNumber);
        var searchMode = XLMath.ToLowerWholeNumber(searchNumber);
        if (matchMode is not (-1 or 0 or 1 or 2 or 3) || searchMode is not (-2 or -1 or 1 or 2))
            return XLError.IncompatibleValue;

        // The texts that match a pattern are not next to each other in a sorted array.
        var isWildcardMode = matchMode == 2;
        var isBinarySearch = searchMode is -2 or 2;
        if (matchMode >= 2 && isBinarySearch)
            return XLError.IncompatibleValue;

        // Excel does not search in more than one area.
        if (isUnion)
            return XLError.NoValueAvailable;

        if (lookupArray!.Width > 1 && lookupArray.Height > 1)
            return XLError.IncompatibleValue;

        if (modeIndex == 4 && args[2].IsUnion)
            return XLError.NoValueAvailable;

        var items = lookupArray.Width == 1 ? lookupArray : new TransposedArray(lookupArray);
        if (matchMode == 3)
            return RegularExpressions.FindItem(ctx, target, items, searchMode < 0, out index);

        if (isBinarySearch)
            index = FindSortedItem(ctx, target, items, (int)matchMode, searchMode < 0);
        else if (isWildcardMode && target.TryPickText(out var pattern, out _))
        {
            // A longer pattern never matches, but the result of Excel can be different.
            if (pattern.Length > 255)
                CalculationRecorder.Current?.EngineDifference();
            else
                index = FindPattern(ctx, new Wildcard(pattern), items, searchMode < 0);
        }
        else
            index = FindFirstItem(ctx, target, items, isWildcardMode ? 0 : (int)matchMode, searchMode < 0);

        return null;
    }

    private static int FindPattern(CalcContext ctx, Wildcard pattern, Array items, bool fromLast)
    {
        for (var index = fromLast ? items.UsedHeight - 1 : 0; fromLast ? index >= 0 : index < items.UsedHeight; index += fromLast ? -1 : 1)
        {
            ctx.ThrowIfCancelled();
            if (items[index, 0].TryPickText(out var text, out _) && pattern.Matches(text.AsSpan()))
                return index;
        }

        return -1;
    }

    /// <summary>
    /// Go through all items. An exact match has the type of the target. The nearest item can have a different type, because
    /// all values have one order: numbers, texts, logical values, errors and blank values.
    /// </summary>
    private static int FindFirstItem(CalcContext ctx, ScalarValue target, Array items, int matchMode, bool fromLast)
    {
        var comparer = ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture);
        var nearestIndex = -1;
        var nearest = target;
        var usedHeight = items.UsedHeight;

        // The items after the used height are blank.
        if (fromLast && target.IsBlank && usedHeight < items.Height)
            return items.Height - 1;

        for (var index = fromLast ? usedHeight - 1 : 0; fromLast ? index >= 0 : index < usedHeight; index += fromLast ? -1 : 1)
        {
            ctx.ThrowIfCancelled();
            var item = items[index, 0];
            if (matchMode == 0)
            {
                if (!item.HaveSameType(target))
                    continue;

                if (item.TryPickText(out var text, out _) && target.TryPickText(out var targetText, out _))
                {
                    // The equality of two texts depends on the language less often than their order.
                    CalculationRecorder.Current?.LocaleOfEquality(text, targetText);
                    if (XLTextComparer.Equals(text, targetText, ctx.Culture))
                        return index;

                    continue;
                }
            }

            var comparison = comparer.Compare(item, target);
            if (comparison == 0)
                return index;

            // The mode -1 needs a smaller item and the mode 1 a larger one.
            if (Math.Sign(comparison) != matchMode)
                continue;

            if (nearestIndex < 0 || Math.Sign(CompareNearestItems(comparer, item, nearest)) == -matchMode)
            {
                nearestIndex = index;
                nearest = item;
            }
        }

        if (usedHeight == items.Height)
            return nearestIndex;

        // A blank value is the largest one, so another larger item is nearer.
        var isBlankFound = target.IsBlank || (matchMode == 1 && (nearestIndex < 0 || (fromLast && nearest.IsBlank)));
        if (!isBlankFound)
            return nearestIndex;

        return fromLast ? items.Height - 1 : usedHeight;
    }

    /// <summary>
    /// Compare two items that are both smaller or both larger than the target. The errors have the order of <c>ERROR.TYPE</c>.
    /// </summary>
    private static int CompareNearestItems(ScalarValueComparer comparer, ScalarValue x, ScalarValue y)
    {
        return x.TryPickError(out var xError) && y.TryPickError(out var yError)
            ? xError.CompareTo(yError)
            : comparer.Compare(x, y);
    }

    /// <summary>
    /// Find an item with a binary search. The caller promises that the items are sorted. If they are not, the result
    /// depends on the items that the search compares, so the search compares the same items as Excel. A blank item is the
    /// largest value also in the descending order.
    /// </summary>
    private static int FindSortedItem(CalcContext ctx, ScalarValue target, Array items, int matchMode, bool descending)
    {
        var comparer = ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture);
        var found = -1;
        var nearest = -1;
        var low = 0;
        var high = items.Height - 1;
        while (low <= high)
        {
            ctx.ThrowIfCancelled();
            var middle = low + (high - low) / 2;
            var comparison = Math.Sign(comparer.Compare(items[middle, 0], target));
            if (comparison == 0)
                found = middle;
            else if (comparison == matchMode)
                nearest = middle;

            // The ascending search finds the first one of equal items, and the descending search finds the last one.
            if (comparison < 0 == descending)
                high = middle - 1;
            else
                low = middle + 1;
        }

        return found >= 0 ? found : nearest;
    }

    /// <summary>
    /// Compare two values in the order of a sort. A blank value is always the last one.
    /// </summary>
    private static int CompareItems(ScalarValueComparer comparer, ScalarValue x, ScalarValue y, bool descending)
    {
        var comparison = comparer.Compare(x, y);
        return descending && !x.IsBlank && !y.IsBlank ? -comparison : comparison;
    }

    internal static int[] GetSortedLines(CalcContext ctx, int count, SortKey[] keys)
    {
        // Read each value once. The sort compares a value many times.
        var values = ctx.AllocateArray<ScalarValue>(count, keys.Length);
        var lines = ctx.AllocateArray<int>(count);
        var referenceRows = keys.Any(static key => key.Lines.HasReferences) ? ctx.AllocateArray<int>(count, keys.Length) : null;
        for (var line = 0; line < count; ++line)
        {
            ctx.ThrowIfCancelled();
            lines[line] = line;
            for (var i = 0; i < keys.Length; ++i)
            {
                values[line, i] = keys[i].Lines[line, keys[i].Column];
                if (referenceRows is not null && keys[i].Lines.GetItem(line, keys[i].Column).TryPickReference(out var reference, out _))
                    referenceRows[line, i] = reference.Areas[0].FirstAddress.RowNumber;
            }
        }

        var comparer = ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture);
        if (referenceRows is not null)
            return MergeSort(ctx, lines, CompareLines);

        try
        {
            lines.AsSpan().Sort(CompareLines);
        }
        catch (InvalidOperationException ex) when (ex.InnerException is OperationCanceledException cancellation)
        {
            // The sort wraps each exception of the comparison.
            ExceptionDispatchInfo.Throw(cancellation);
        }

        return lines;

        int CompareLines(int x, int y)
        {
            ctx.ThrowIfCancelled();
            for (var i = 0; i < keys.Length; ++i)
            {
                var comparison = CompareKeys(x, y, i);
                if (comparison != 0)
                    return comparison;
            }

            // Lines with equal keys keep their order.
            return x.CompareTo(y);
        }

        int CompareKeys(int x, int y, int key)
        {
            var left = values[x, key];
            var right = values[y, key];
            var leftRow = referenceRows?[x, key] ?? 0;
            var rightRow = referenceRows?[y, key] ?? 0;
            if ((leftRow == 0 && rightRow == 0) || !left.TryPickError(out var leftError) || !right.TryPickError(out var rightError))
                return CompareItems(comparer, left, right, keys[key].Descending);

            var comparison = GetErrorPosition(leftError, leftRow).CompareTo(GetErrorPosition(rightError, rightRow));
            return keys[key].Descending ? -comparison : comparison;
        }

        // The position of a reference is its first row, and the position of an error is its number in the XLL SDK. An error without
        // such a number is before all references. The positions are recorded results of Excel in the repository DnaCalc/DnaCalc, but
        // not the one of GettingData.
        static int GetErrorPosition(XLError error, int referenceRow) => referenceRow > 0
            ? referenceRow - 1
            : error switch
            {
                XLError.NullValue => 0,
                XLError.DivisionByZero => 7,
                XLError.IncompatibleValue => 15,
                XLError.CellReference => 23,
                XLError.NameNotRecognized => 29,
                XLError.NumberInvalid => 36,
                XLError.NoValueAvailable => 42,
                XLError.GettingData => 43,
                _ => -1,
            };
    }

    /// <summary>
    /// Find the runs of sorted lines, then merge adjacent runs from left to right. The steps have an effect, because the order of
    /// errors and references can have a cycle: <c>#N/A</c>, <c>#CALC!</c>, a reference to row 1, <c>#N/A</c>. These steps give the
    /// recorded result of Excel for this cycle. No result with a different cycle is recorded.
    /// </summary>
    /// <param name="ctx">The calculation context.</param>
    /// <param name="lines">The indexes of the lines. The method also uses this array for the merged lines.</param>
    /// <param name="compare">Compares two lines. It never gives <c>0</c>, because lines with equal keys keep their order.</param>
    internal static int[] MergeSort(CalcContext ctx, int[] lines, Comparison<int> compare)
    {
        var runEnds = new List<int>();
        for (var i = 1; i < lines.Length; ++i)
        {
            if (compare(lines[i], lines[i - 1]) < 0)
                runEnds.Add(i);
        }

        runEnds.Add(lines.Length);
        var merged = ctx.AllocateArray<int>(lines.Length);
        while (runEnds.Count > 1)
        {
            var start = 0;
            var runCount = (runEnds.Count + 1) / 2;
            for (var run = 0; run < runCount; ++run)
            {
                var middle = runEnds[2 * run];
                var end = 2 * run + 1 < runEnds.Count ? runEnds[2 * run + 1] : middle;
                var left = start;
                var right = middle;
                for (var i = start; i < end; ++i)
                    merged[i] = left < middle && (right == end || compare(lines[right], lines[left]) > 0) ? lines[left++] : lines[right++];

                runEnds[run] = end;
                start = end;
            }

            runEnds.RemoveRange(runCount, runEnds.Count - runCount);
            (lines, merged) = (merged, lines);
        }

        return lines;
    }

    /// <summary>
    /// Get an array with some rows or some columns of an array.
    /// </summary>
    internal static AnyValue Select(Array array, IReadOnlyList<int> lines, bool selectRows)
    {
        // The only item of a lambda is the lambda.
        if (array is LambdaArray)
            return array;

        return selectRows
            ? new SelectedRowsArray(array, lines)
            : new TransposedArray(new SelectedRowsArray(new TransposedArray(array), lines));
    }

    /// <summary>
    /// Get an argument as an array. A single value is an array with one item. An argument that is an error is not an
    /// array, but an array can contain errors.
    /// </summary>
    internal static bool TryGetArray(in AnyValue value, CalcContext ctx, out Array array, out XLError error)
    {
        if (value.TryPickError(out error))
        {
            array = new ScalarArray(error, 1, 1);
            return false;
        }

        // A reference with more than one area is not an array.
        if (value.IsReference && !value.TryPickArea(out _, out _))
        {
            error = XLError.IncompatibleValue;
            array = new ScalarArray(error, 1, 1);
            return false;
        }

        if (value.TryPickSingleOrMultiValue(out var scalar, out var multi, ctx))
            multi = new ScalarArray(scalar, 1, 1);

        array = multi;
        return true;
    }

    /// <summary>
    /// Get an argument as an array. Unlike for <see cref="TryGetArray"/>, a cell with an error is an error and not an array
    /// with one item.
    /// </summary>
    internal static bool TryGetArrayWithoutError(in AnyValue value, CalcContext ctx, out Array array, out XLError error)
    {
        return TryGetArray(value, ctx, out array, out error) && !value.TryPickSingleError(ctx, out error);
    }

    /// <summary>
    /// Get a number from an optional argument. An argument without a value has the default value.
    /// </summary>
    internal static bool TryGetNumber(Span<AnyValue> args, int index, double defaultValue, CalcContext ctx, out double number, out XLError error)
    {
        error = default;
        number = defaultValue;
        return index >= args.Length || args[index].IsBlank || ToNumber(args[index], ctx).TryPickT0(out number, out error);
    }

    internal static bool TryGetLogical(Span<AnyValue> args, int index, CalcContext ctx, out bool logical, out XLError error)
    {
        error = default;
        logical = false;
        return index >= args.Length || CoerceToLogical(args[index], ctx).TryPickT0(out logical, out error);
    }

    /// <summary>
    /// Get the direction of a sort: 1 is ascending and -1 is descending.
    /// </summary>
    private static bool TryGetOrder(ScalarValue value, CalcContext ctx, out bool descending, out XLError error)
    {
        descending = false;
        if (!value.ToNumber(ctx).TryPickT0(out var order, out error))
            return false;

        order = XLMath.ToLowerWholeNumber(order);
        descending = order == -1;
        error = XLError.IncompatibleValue;
        return order is 1 or -1;
    }

    /// <param name="Lines">The array with the values.</param>
    /// <param name="Column">The column of the array with the values. The row is the sorted line.</param>
    /// <param name="Descending">Is the largest value the first one?</param>
    internal readonly record struct SortKey(Array Lines, int Column, bool Descending);

    /// <summary>
    /// Compares two rows of an array. The case of a text does not matter.
    /// </summary>
    internal sealed class LineComparer
    {
        private const int ReferenceWithSheet = -1;

        private readonly Array _lines;
        private readonly XLTextComparer _textComparer;
        private readonly bool _comparesReferences;

        /// <param name="lines">The array with the rows.</param>
        /// <param name="culture">The culture of the comparison of texts.</param>
        /// <param name="comparesReferences">Compare the references of the array. Two references without a sheet are equal if they have the same
        ///   first row. A reference with a sheet is not equal to any other one, also if it is the sheet of the formula.</param>
        internal LineComparer(Array lines, CultureInfo culture, bool comparesReferences = false)
        {
            _lines = lines;
            _textComparer = XLTextComparer.Get(culture);
            _comparesReferences = lines.HasReferences && comparesReferences;
        }

        public bool Equals(int x, int y)
        {
            for (var column = 0; column < _lines.Width; ++column)
            {
                var row = GetReferenceRow(x, column);
                if (row != GetReferenceRow(y, column) || row == ReferenceWithSheet)
                    return false;

                var left = _lines[x, column];
                var right = _lines[y, column];
                if (!left.HaveSameType(right))
                    return false;

                if (left.TryPickError(out var leftError) && right.TryPickError(out var rightError))
                {
                    if (leftError != rightError)
                        return false;
                }
                else if (left.TryPickText(out var leftText, out _) && right.TryPickText(out var rightText, out _))
                {
                    if (!_textComparer.Equals(leftText, rightText))
                        return false;
                }
                else if (ScalarValueComparer.SortIgnoreCase.Compare(left, right) != 0)
                {
                    return false;
                }
            }

            return true;
        }

        public int GetHashCode(int line)
        {
            var hash = new HashCode();
            for (var column = 0; column < _lines.Width; ++column)
            {
                if (_comparesReferences)
                {
                    var row = GetReferenceRow(line, column);
                    hash.Add(row);

                    // This reference is equal to no other one. The same hash code for many of them makes the search slow.
                    if (row == ReferenceWithSheet)
                        hash.Add(line);
                }

                var value = _lines[line, column];
                if (value.TryPickText(out var text, out _))
                {
                    // The equality of texts with some letters depends on the language.
                    CalculationRecorder.Current?.LocaleOfSetItem(text);
                    hash.Add(text, _textComparer);
                }
                else if (value.IsNumber)
                    hash.Add(value.GetNumber());
                else if (value.IsLogical)
                    hash.Add(value.GetLogical());
                else
                    hash.Add(value.IsBlank);
            }

            return hash.ToHashCode();
        }

        /// <summary>
        /// Get the first row of a reference, or <c>0</c> for an item that is not a reference.
        /// </summary>
        private int GetReferenceRow(int line, int column)
        {
            if (!_comparesReferences || !_lines.GetItem(line, column).TryPickReference(out var reference, out _))
                return 0;

            var area = reference.Areas[0];
            return reference.IsThreeDimensional || area.Worksheet is not null ? ReferenceWithSheet : area.FirstAddress.RowNumber;
        }
    }
}
