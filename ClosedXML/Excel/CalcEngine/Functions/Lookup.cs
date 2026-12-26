// Keep this file CodeMaid organised and cleaned
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using ClosedXML.Extensions;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    internal static class Lookup
    {
        /// <summary>The longest text of INDIRECT.</summary>
        private const int MaxReferenceTextLength = 255;

        /// <summary>The largest count of the characters <c>( { + - @</c> outside quotes in a text of INDIRECT.</summary>
        private const int MaxReferenceTextLevels = 64;

        public static void Register(FunctionRegistry ce)
        {
            ce.RegisterFunction("ADDRESS", 2, 5, WithoutLastOmitted(WithDefaults(AdaptAddress(Address), 2, 1, true), 4), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns a reference as text to a single cell in a worksheet
            ce.RegisterFunction("ANCHORARRAY", 1, 1, AnchorArray, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All); // A function form of the spill range operator #
            ce.RegisterFunction("AREAS", 1, 1, Areas, FunctionFlags.Range, AllowRange.All); // Returns the number of areas in a reference
            ce.RegisterResultFunction("CHOOSE", 2, 255, Adapt(Choose), FunctionFlags.Range | FunctionFlags.ReturnsArray, (1, 254), AllowRange.Except, 0); // Chooses a value from a list of values
            ce.RegisterFunction("COLUMN", 0, 1, Column, FunctionFlags.Range, AllowRange.All); // Returns the column number of a reference
            ce.RegisterFunction("COLUMNS", 1, 1, Adapt(Columns), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the number of columns in a reference
            ce.RegisterFunction("FORMULATEXT", 1, 1, Information.FormulaText, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All); // Returns the formula at the given reference as text
            //ce.RegisterFunction("GETPIVOTDATA", , Getpivotdata); // Returns data stored in a PivotTable report
            ce.RegisterFunction("HLOOKUP", 3, 4, AdaptLookupInTable(Hlookup), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 1); // Looks in the top row of an array and returns the value of the indicated cell
            ce.RegisterFunction("HYPERLINK", 1, 2, Adapt(Hyperlink), FunctionFlags.Scalar | FunctionFlags.SideEffect); // Creates a shortcut or jump that opens a document stored on a network server, an intranet, or the Internet
            ce.RegisterFunction("INDEX", 2, 4, AdaptIndex(Index), FunctionFlags.Range | FunctionFlags.ReturnsReference | FunctionFlags.ReturnsArray | FunctionFlags.ArrayParameters | FunctionFlags.KeepsSingleValue, AllowRange.Only, 0); // Uses an index to choose a value from a reference or array
            ce.RegisterFunction("INDIRECT", 1, 2, AdaptLastOptional(Indirect, true), FunctionFlags.ReturnsReference | FunctionFlags.Volatile); // Returns a reference indicated by a text value
            ce.RegisterFunction("LOOKUP", 2, 3, AdaptLastOptional(LookupFunction), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Except, 0); // Looks up values in a vector or array
            ce.RegisterFunction("MATCH", 2, 3, AdaptMatch(Match), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 1); // Looks up values in a reference or array
            ce.RegisterFunction("OFFSET", 3, 5, AdaptOffset(Offset), FunctionFlags.Range | FunctionFlags.ReturnsReference | FunctionFlags.ReturnsArray | FunctionFlags.Volatile | FunctionFlags.KeepsSingleValue, AllowRange.Only, 0); // Returns a reference offset from a given reference
            ce.RegisterFunction("ROW", 0, 1, Row, FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All); // Returns the row number of a reference
            ce.RegisterFunction("ROWS", 1, 1, Adapt(Rows), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the number of rows in a reference
            //ce.RegisterFunction("RTD", , Rtd); // Retrieves real-time data from a program that supports COM automation
            ce.RegisterFunction("SINGLE", 1, 1, Single, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All); // A function form of the implicit intersection operator @
            ce.RegisterFunction("TRANSPOSE", 1, 1, Adapt(Transpose), FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the transpose of an array
            ce.RegisterFunction("VLOOKUP", 3, 4, AdaptLookupInTable(Vlookup), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 1); // Looks in the first column of an array and moves across the row to return the value of a cell

            ce.RefuseSheetRanges(XLError.IncompatibleValue, "HLOOKUP", "LOOKUP", "MATCH", "VLOOKUP");
            ce.RefuseExternalReferences("OFFSET");
        }

        private static AnyValue AnchorArray(CalcContext ctx, Span<AnyValue> p)
        {
            return ctx.GetSpillRange(p[0]);
        }

        private static AnyValue Areas(CalcContext ctx, Span<AnyValue> p)
        {
            if (!p[0].TryPickReference(out var reference, out var error))
                return error;

            // Excel does not accept a reference to more than one sheet.
            return reference.IsThreeDimensional ? XLError.IncompatibleValue : reference.Areas.Count;
        }

        private static AnyValue Single(CalcContext ctx, Span<AnyValue> p)
        {
            return p[0].ImplicitIntersectionOperator(ctx);
        }

        private static ScalarValue Address(CalcContext ctx, double rowNumber, double columnNumber, double absNumber, bool a1, string? sheetText)
        {
            var row = (int)XLMath.ToWholeNumber(rowNumber);
            var column = (int)XLMath.ToWholeNumber(columnNumber);
            var absKind = (int)Math.Truncate(absNumber);
            if (row < 1 || row > XLHelper.MaxRowNumber || column < 1 || column > XLHelper.MaxColumnNumber || absKind is < 1 or > 4)
                return XLError.IncompatibleValue;

            var absRow = absKind is 1 or 2;
            var absColumn = absKind is 1 or 3;
            var address = a1
                ? (absColumn ? "$" : "") + XLHelper.GetColumnLetterFromNumber(column) + (absRow ? "$" : "") + row.ToString(CultureInfo.InvariantCulture)
                : "R" + (absRow ? row.ToString(CultureInfo.InvariantCulture) : $"[{row.ToString(CultureInfo.InvariantCulture)}]") +
                  "C" + (absColumn ? column.ToString(CultureInfo.InvariantCulture) : $"[{column.ToString(CultureInfo.InvariantCulture)}]");

            if (sheetText is null)
                return address;

            // Without apostrophes, these names are logical values.
            var isLogical = bool.TryParse(sheetText, out _);
            return (isLogical ? sheetText.AlwaysEscapeSheetName() : sheetText.EscapeSheetName()) + "!" + address;
        }

        private static AnyValue Choose(CalcContext ctx, double indexNumber, AnyValue[] values)
        {
            var index = Math.Truncate(indexNumber);
            if (index < 1 || index > values.Length)
                return XLError.IncompatibleValue;

            // An empty argument is a zero, but a reference is returned as a reference.
            var value = values[(int)index - 1];
            return value.IsBlank ? 0 : value;
        }

        private static AnyValue Column(CalcContext ctx, Span<AnyValue> p)
        {
            if (p.Length == 0 || p[0].IsBlank)
                return ctx.FormulaAddress.ColumnNumber;

            if (p[0].TryPickArray(out var items))
                return GetItemsWithoutPosition(ctx, items);

            if (!p[0].TryPickArea(out var area, out var error))
                return error;

            var firstColumn = area.FirstAddress.ColumnNumber;
            var lastColumn = area.LastAddress.ColumnNumber;
            if (firstColumn == lastColumn)
                return firstColumn;

            var span = lastColumn - firstColumn + 1;
            var array = ctx.AllocateArray<ScalarValue>(1, span);
            for (var col = firstColumn; col <= lastColumn; col++)
            {
                ctx.ThrowIfCancelled();
                array[0, col - firstColumn] = col;
            }

            return new ConstArray(array);
        }

        private static AnyValue Columns(CalcContext _, AnyValue value)
        {
            return RowsOrColumns(value, false);
        }

        private static AnyValue Hlookup(CalcContext ctx, ScalarValue lookupValue, AnyValue rangeValue, double? rowNumber, bool approximateSearchFlag)
        {
            if (lookupValue.IsError)
                return lookupValue.ToAnyValue();

            // Only the lookup value is converted to 0, not values in the range
            if (lookupValue.IsBlank)
                lookupValue = 0;

            if (lookupValue.TryPickText(out var lookupText, out _) && lookupText.Length > 255)
                return XLError.IncompatibleValue;

            if (rangeValue.TryPickSingleError(ctx, out _) || rangeValue.TryPickScalar(out _, out var range))
                return XLError.NoValueAvailable;

            if (!range.TryPickT0(out var array, out var reference))
            {
                if (reference.Areas.Count > 1)
                    return XLError.NoValueAvailable;

                array = new ReferenceArray(reference.Areas[0], ctx);
            }

            // The search goes before an error in the row number.
            var rowIndex = rowNumber is not null ? (int)XLMath.ToWholeNumber(rowNumber.Value) - 1 : 0;
            if (rowIndex < 0)
                return XLError.IncompatibleValue;
            if (rowIndex >= array.Height)
                return XLError.CellReference;

            var transposedArray = new TransposedArray(array);
            var foundColumn = approximateSearchFlag
                ? MatchAscending(ctx, lookupValue, transposedArray, ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture))
                : ExactSearch(ctx, lookupValue, transposedArray);
            if (foundColumn == -1)
                return XLError.NoValueAvailable;

            return rowNumber is not null ? array[rowIndex, foundColumn].ToAnyValue() : XLError.CellReference;
        }

        private static AnyValue Hyperlink(CalcContext ctx, string linkLocation, ScalarValue? friendlyName)
        {
            return friendlyName?.ToAnyValue() ?? linkLocation;
        }

        public static AnyValue Index(CalcContext ctx, AnyValue value, List<int> p)
        {
            var areaNumber = p.Count > 2 ? p[2] : 1;
            if (areaNumber < 1)
                return XLError.IncompatibleValue;

            if (!value.IsReference && !value.IsError && areaNumber > 1)
                return XLError.CellReference;

            // There must be two paths, one for array and one for reference. Reference path
            // must return reference, so it behaves correctly with implicit intersection.
            OneOf<XLRangeAddress, Array> data;
            if (value.IsBlank || FunctionDefinition.IsBlankResult(value))
                return XLError.IncompatibleValue;

            if (value.TryPickScalar(out var scalar, out var collection))
            {
                // An error value has no position. An error in a cell or in an array has one.
                if (scalar.IsError)
                    return scalar.ToAnyValue();

                data = new ScalarArray(scalar, 1, 1);
            }
            else if (collection.TryPickT0(out var valueArray, out var reference))
            {
                data = valueArray;
            }
            else
            {
                if (reference.IsThreeDimensional)
                    return XLError.IncompatibleValue;

                if (areaNumber > reference.Areas.Count)
                    return XLError.CellReference;

                data = reference.Areas[areaNumber - 1];
            }

            var width = data.Match(static area => area.ColumnSpan, static array => array.Width);
            var height = data.Match(static area => area.RowSpan, static array => array.Height);

            var rowNumber = 0;
            var colNumber = 0;
            if (p.Count == 1)
            {
                // For an array with rows and columns, the only index is the number of a row.
                if (width == 1 || height > 1)
                    rowNumber = p[0];

                if (height == 1)
                    colNumber = p[0];
            }

            if (p.Count >= 2)
            {
                rowNumber = p[0];
                colNumber = p[1];
            }

            // Check the bounded values
            if (rowNumber < 0 || colNumber < 0)
                return XLError.IncompatibleValue;

            if (rowNumber > height || colNumber > width)
                return XLError.CellReference;

            // The only item of a lambda is the lambda.
            if (value.IsLambda)
                return value;

            return data.TryPickT0(out var area, out var array)
                ? IndexArea(area, rowNumber, colNumber)
                : IndexArray(array, rowNumber, colNumber);

            static Reference IndexArea(XLRangeAddress area, int rowNumber, int colNumber)
            {
                // Return whole area
                if (rowNumber == 0 && colNumber == 0)
                    return new Reference(area);

                // Return one column at colNumber
                if (rowNumber == 0)
                {
                    var topCell = new XLAddress(area.Worksheet, area.FirstAddress.RowNumber, area.FirstAddress.ColumnNumber + colNumber - 1, true, true);
                    var bottomCell = new XLAddress(area.Worksheet, area.LastAddress.RowNumber, area.FirstAddress.ColumnNumber + colNumber - 1, true, true);
                    return new Reference(new XLRangeAddress(topCell, bottomCell));
                }

                // Return one row at rowNumber
                if (colNumber == 0)
                {
                    var leftCell = new XLAddress(area.Worksheet, area.FirstAddress.RowNumber + rowNumber - 1, area.FirstAddress.ColumnNumber, true, true);
                    var rightCell = new XLAddress(area.Worksheet, area.FirstAddress.RowNumber + rowNumber - 1, area.LastAddress.ColumnNumber, true, true);
                    return new Reference(new XLRangeAddress(leftCell, rightCell));
                }

                // Return single cell reference.
                var areaCorner = area.FirstAddress;
                var cellAddress = new XLAddress(area.Worksheet, areaCorner.RowNumber + rowNumber - 1, areaCorner.ColumnNumber + colNumber - 1, true, true);
                return new Reference(new XLRangeAddress(cellAddress, cellAddress));
            }

            static AnyValue IndexArray(Array array, int rowNumber, int colNumber)
            {
                // Return whole array
                if (rowNumber == 0 && colNumber == 0)
                    return array;

                // Return one column at colNumber
                if (rowNumber == 0)
                    return new SlicedArray(array, 0, array.Height, colNumber - 1, 1);

                // Return one row at rowNumber
                if (colNumber == 0)
                    return new SlicedArray(array, rowNumber - 1, 1, 0, array.Width);

                // Return single value
                return array[rowNumber - 1, colNumber - 1].ToAnyValue();
            }
        }

        private static AnyValue Indirect(CalcContext ctx, string refText, bool a1)
        {
            // Excel refuses a text longer than 255 characters. The limit also keeps
            // the parsing, which runs in the stack of the formula, small.
            if (refText.Length > MaxReferenceTextLength)
                return XLError.CellReference;

            // Excel allows 64 nested levels of functions. Each of the characters ( + - @ outside
            // quotes can start a nested level of the parser. The count is a simple estimate of the
            // depth: it also counts { and characters in brackets, for example in R[-1]C or
            // Table1[@Col], which do not start a level.
            // Without the limit, the parser stops with an error for a deep text on a small stack, and the
            // same text gives a value on a large stack.
            var levels = 0;
            char? quote = null;
            foreach (var c in refText)
            {
                if (quote is not null)
                {
                    // A doubled quote inside a quoted part closes and opens it again.
                    if (c == quote)
                        quote = null;
                }
                else if (c is '\'' or '"')
                {
                    quote = c;
                }
                else if (c is '(' or '{' or '+' or '-' or '@' && ++levels > MaxReferenceTextLevels)
                {
                    return XLError.CellReference;
                }
            }

            return ctx.CalcEngine.EvaluateReferenceText(refText, a1, ctx);
        }

        private static AnyValue LookupFunction(CalcContext ctx, ScalarValue lookupValue, AnyValue lookupValues, AnyValue? resultValues)
        {
            if (lookupValue.IsError)
                return lookupValue.ToAnyValue();

            // An error value is the result also for an item that the search does not find. An error in a cell is not.
            if (lookupValues.IsError)
                return lookupValues;

            if (resultValues is { IsError: true })
                return resultValues.Value;

            // Only the lookup value is converted to 0, not the values in the array.
            if (lookupValue.IsBlank)
                lookupValue = 0;

            var lookupArray = lookupValues.TryPickSingleOrMultiValue(out var lookupScalar, out var lookupMulti, ctx)
                ? new ScalarArray(lookupScalar, 1, 1)
                : lookupMulti;

            if (resultValues is null)
            {
                // Array form: a wide array is searched in the first row, otherwise in the first column.
                // The result is from the last row or column.
                var searched = lookupArray.Width > lookupArray.Height ? new TransposedArray(lookupArray) : lookupArray;
                var foundRow = MatchAscending(ctx, lookupValue, searched, ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture));
                if (foundRow == -1)
                    return XLError.NoValueAvailable;

                return searched[foundRow, searched.Width - 1].ToAnyValue();
            }

            // Vector form
            if (lookupArray.Width > 1 && lookupArray.Height > 1)
                return XLError.NoValueAvailable;

            var lookupVector = lookupArray.Width > 1 ? new TransposedArray(lookupArray) : lookupArray;
            var index = MatchAscending(ctx, lookupValue, lookupVector, ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture));
            if (index == -1)
                return XLError.NoValueAvailable;

            if (resultValues.Value.TryPickArea(out var resultArea, out _))
            {
                // Excel reads a result vector that is shorter than the lookup vector further in its direction.
                var down = resultArea.RowSpan > 1 || resultArea.ColumnSpan == 1;
                var row = resultArea.FirstAddress.RowNumber + (down ? index : 0);
                var column = resultArea.FirstAddress.ColumnNumber + (down ? 0 : index);
                if (row > XLHelper.MaxRowNumber || column > XLHelper.MaxColumnNumber)
                    return XLError.CellReference;

                return ctx.GetCellValue(resultArea.Worksheet, row, column).ToAnyValue();
            }

            var resultArray = resultValues.Value.TryPickSingleOrMultiValue(out var resultScalar, out var resultMulti, ctx)
                ? new ScalarArray(resultScalar, 1, 1)
                : resultMulti;
            var resultVector = resultArray.Height == 1 ? new TransposedArray(resultArray) : resultArray;
            if (index >= resultVector.Height)
                return XLError.NoValueAvailable;

            return resultVector[index, 0].ToAnyValue();
        }

        private static ScalarValue Match(CalcContext ctx, ScalarValue target, AnyValue lookupArray, int matchType)
        {
            // Only the lookup value is converted to 0, not values in the array
            if (target.IsBlank)
                target = 0;

            if (target.TryPickError(out var error))
                return error;

            // Excel doesn't accept a lookup text longer than 255 characters.
            if (target.TryPickText(out var targetText, out _) && targetText.Length > 255)
                CalculationRecorder.Current?.EngineDifference();

            // A single value is not an array, so there is no search. Excel gives a different error for a text.
            if (!lookupArray.TryPickCollectionArray(out var array, ctx))
                return lookupArray.TryPickScalar(out var single, out _) && single.IsText ? XLError.IncompatibleValue : XLError.NoValueAvailable;

            // Match only supports arrays with one row or one column.
            // Normalize to an array with one column in both cases.
            if (array.Height == 1 && array.Width > 1)
                array = new TransposedArray(array);

            if (array.Width != 1)
                return XLError.NoValueAvailable;

            var index = matchType switch
            {
                < 0 => MatchDescending(ctx, target, array, ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture)),
                0 => ExactSearch(ctx, target, array),
                > 0 => MatchAscending(ctx, target, array, ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture)),
            };

            if (index < 0)
                return XLError.NoValueAvailable;

            return index + 1;

            static int MatchDescending(CalcContext ctx, ScalarValue target, Array data, IComparer<ScalarValue> comparer)
            {
                // Data should be in ascending order, but Excel doesn't use bisection.
                var found = -1;
                for (var i = 0; i < data.UsedHeight; ++i)
                {
                    ctx.ThrowIfCancelled();

                    // Skip elements with different type
                    var value = data[i, 0];
                    if (!value.HaveSameType(target))
                        continue;

                    var compare = comparer.Compare(target, value);
                    if (compare == 0)
                        return i;

                    if (compare > 0) // target > value
                        return found;

                    // value > target, so there might an exact match later
                    found = i;
                }

                return found;
            }
        }

        private static int MatchAscending(CalcContext ctx, ScalarValue target, Array data, IComparer<ScalarValue> comparer)
        {
            var index = Bisection(ctx, target, data, comparer);
            if (index == -1)
                return index;

            // When there are multiple same elements, return position of the last one
            while (index < data.Height - 1 && comparer.Compare(data[index + 1, 0], data[index, 0]) == 0)
                index++;

            return index;
        }

        /// <summary>
        /// Find index of the greatest element smaller or equal to the <paramref name="target"/>.
        /// </summary>
        /// <param name="ctx">Context to cancel bisection.</param>
        /// <param name="target">Value to look for. It is not blank.</param>
        /// <param name="data">Data in ascending order.</param>
        /// <param name="comparer">A comparator for comparing two values.</param>
        /// <returns>Index of found element. If the <paramref name="data"/> contains
        ///   a sequence of <paramref name="target"/> values, it can be index of any of them.
        /// </returns>
        private static int Bisection(CalcContext ctx, ScalarValue target, Array data, IComparer<ScalarValue> comparer)
        {
            // This should match Excel logic perfectly. Make sure to do some fuzzy testing when changing the code.
            // The middle positions depend on the full height. Only the reads of the blank rows at the end are skipped.
            var low = 0;
            var high = data.Height - 1;
            while (low < high)
            {
                ctx.ThrowIfCancelled();
                var (middle, compare) = FindMiddleAbove(low, high, target, data, comparer);

                if (compare == 0)
                    return middle;

                // target < value
                if (compare < 0)
                    high = Math.Max(low, middle - 1);

                // target > value
                if (compare > 0)
                    low = Math.Min(high, middle + 1);
            }

            // Final index might point to an element greater than the lookup
            // (e.g. { 1, 2 } with lookup 1.5). The data should be ascending,
            // so just go in the expected order.
            for (var i = Math.Min(low, data.UsedHeight - 1); i >= 0; --i)
            {
                var compare = comparer.Compare(data[i, 0], target);
                if (data[i, 0].HaveSameType(target) && compare <= 0) // data[i] <= target
                    return i;
            }

            return -1;

            static (int Middle, int Comparison) FindMiddleAbove(int low, int high, ScalarValue target, Array data, IComparer<ScalarValue> comparer)
            {
                var initial = (low + high) / 2;
                var middle = initial;
                while (middle <= high && middle < data.UsedHeight)
                {
                    if (data[middle, 0].HaveSameType(target))
                        return (middle, comparer.Compare(target, data[middle, 0]));

                    middle++;
                }

                // There is nothing left in the higher half. Target must be in the lower half.
                return (initial, -1);
            }
        }

        /// <summary>
        /// Find index of a value equal to the <paramref name="target"/> in the first column of <paramref name="data"/>.
        /// A text target is a wildcard pattern and matches only text values. The target is not blank.
        /// </summary>
        /// <returns>Index of the first matching element or -1, if there is none.</returns>
        private static int ExactSearch(CalcContext ctx, ScalarValue target, Array data)
        {
            var wildcard = target.TryPickText(out var targetText, out _) ? new Wildcard(targetText) : (Wildcard?)null;
            for (var i = 0; i < data.UsedHeight; ++i)
            {
                ctx.ThrowIfCancelled();
                var value = data[i, 0];
                var isMatch = wildcard is { } pattern
                    ? value.TryPickText(out var text, out _) && pattern.Matches(text.AsSpan())
                    : ScalarValueComparer.SortIgnoreCase.Compare(value, target) == 0;
                if (isMatch)
                    return i;
            }

            return -1;
        }

        private static AnyValue Offset(CalcContext ctx, AnyValue reference, double rows, double columns, double? height, double? width)
        {
            if (!reference.TryPickArea(out var area, out var error))
                return reference.IsReference ? XLError.IncompatibleValue : error;

            var heightCells = GetSize(height ?? area.RowSpan);
            var widthCells = GetSize(width ?? area.ColumnSpan);
            if (heightCells == 0 || widthCells == 0)
                return XLError.CellReference;

            // Negative height or width extends the reference up or left.
            var firstRow = area.FirstAddress.RowNumber + (int)Math.Truncate(rows);
            var firstColumn = area.FirstAddress.ColumnNumber + (int)Math.Truncate(columns);
            var lastRow = firstRow + heightCells - Math.Sign(heightCells);
            var lastColumn = firstColumn + widthCells - Math.Sign(widthCells);
            var top = Math.Min(firstRow, lastRow);
            var bottom = Math.Max(firstRow, lastRow);
            var left = Math.Min(firstColumn, lastColumn);
            var right = Math.Max(firstColumn, lastColumn);
            if (top < XLHelper.MinRowNumber || left < XLHelper.MinColumnNumber || bottom > XLHelper.MaxRowNumber || right > XLHelper.MaxColumnNumber)
                return XLError.CellReference;

            return new Reference(XLRangeAddress.FromSheetRange(area.Worksheet, new Area(top, left, bottom, right)));

            // Only the size zero has no cells. A part of a row or of a column is one row or one column.
            static int GetSize(double size) => size is > 0 and < 1 ? 1 : (int)Math.Truncate(size);
        }

        private static AnyValue Row(CalcContext ctx, Span<AnyValue> p)
        {
            if (p.Length == 0 || p[0].IsBlank)
                return ctx.FormulaAddress.RowNumber;

            if (p[0].TryPickArray(out var items))
                return GetItemsWithoutPosition(ctx, items);

            if (!p[0].TryPickArea(out var area, out var error))
                return error;

            var firstRow = area.FirstAddress.RowNumber;
            var lastRow = area.LastAddress.RowNumber;
            if (firstRow == lastRow)
                return firstRow;

            var span = lastRow - firstRow + 1;
            var array = ctx.AllocateArray<ScalarValue>(span, 1);
            for (var row = firstRow; row <= lastRow; row++)
            {
                ctx.ThrowIfCancelled();
                array[row - firstRow, 0] = row;
            }

            return new ConstArray(array);
        }

        /// <summary>
        /// Get the result of <c>ROW</c> and <c>COLUMN</c> for an array, e.g. from <c>IF</c> of a range. An item of an array has
        /// no position, so it is <c>#VALUE!</c>. An error stays the same error.
        /// </summary>
        private static AnyValue GetItemsWithoutPosition(CalcContext ctx, Array items)
        {
            return items.Apply(item =>
            {
                ctx.ThrowIfCancelled();
                return item.IsError ? item : XLError.IncompatibleValue;
            }, ctx);
        }

        private static AnyValue Rows(CalcContext _, AnyValue value)
        {
            return RowsOrColumns(value, true);
        }

        private static AnyValue Transpose(CalcContext ctx, AnyValue value)
        {
            if (value.IsLambda)
                return value;

            if (value.TryPickSingleOrMultiValue(out var single, out var multi, ctx))
                return single.ToAnyValue();

            return new TransposedArray(multi);
        }

        private static AnyValue Vlookup(CalcContext ctx, ScalarValue lookupValue, AnyValue rangeValue, double? columnNumber, bool approximateSearchFlag)
        {
            if (lookupValue.IsError)
                return lookupValue.ToAnyValue();

            // Only the lookup value is converted to 0, not values in the range
            if (lookupValue.IsBlank)
                lookupValue = 0;

            if (lookupValue.TryPickText(out var lookupText, out _) && lookupText.Length > 255)
                return XLError.IncompatibleValue;

            if (rangeValue.TryPickSingleError(ctx, out _) || rangeValue.TryPickScalar(out _, out var range))
                return XLError.NoValueAvailable;

            if (!range.TryPickT0(out var array, out var reference))
            {
                if (reference.Areas.Count > 1)
                    return XLError.NoValueAvailable;

                array = new ReferenceArray(reference.Areas[0], ctx);
            }

            // The search goes before an error in the column number.
            var columnIdx = columnNumber is not null ? (int)XLMath.ToWholeNumber(columnNumber.Value) - 1 : 0;
            if (columnIdx < 0)
                return XLError.IncompatibleValue;
            if (columnIdx >= array.Width)
                return XLError.CellReference;

            var foundRow = approximateSearchFlag
                ? MatchAscending(ctx, lookupValue, array, ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture))
                : ExactSearch(ctx, lookupValue, array);
            if (foundRow == -1)
                return XLError.NoValueAvailable;

            return columnNumber is not null ? array[foundRow, columnIdx].ToAnyValue() : XLError.CellReference;
        }

        private static AnyValue RowsOrColumns(AnyValue value, bool rows)
        {
            if (value.TryPickArea(out var area, out _))
                return rows ? area.RowSpan : area.ColumnSpan;

            if (value.TryPickArray(out var array))
                return rows ? array.Height : array.Width;

            if (value.TryPickError(out var error))
                return error;

            if (value.IsLogical || value.IsNumber || value.IsText)
                return 1;

            if (value.IsBlank)
                return XLError.IncompatibleValue;

            // Only thing left, if reference has multiple areas
            return value.IsUnion ? XLError.CellReference : XLError.IncompatibleValue;
        }
    }
}
