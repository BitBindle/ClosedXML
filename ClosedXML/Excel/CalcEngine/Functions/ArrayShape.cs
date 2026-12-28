using System;
using System.Collections.Generic;
using System.Linq;
using static ClosedXML.Excel.CalcEngine.Functions.DynamicArrays;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that give the items of an array in an array with a different shape. The result reads the items of
/// the original array, so it does not need memory for them.
/// </summary>
internal static class ArrayShape
{
    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("CHOOSECOLS", 2, 254, ChooseCols, ArrayFlags, AllowRange.All); // Returns some columns of an array
        ce.RegisterFunction("CHOOSEROWS", 2, 254, ChooseRows, ArrayFlags, AllowRange.All); // Returns some rows of an array
        ce.RegisterFunction("DROP", 2, 3, Drop, ArrayFlags, AllowRange.Only, 0); // Removes rows or columns from the start or the end of an array
        ce.RegisterFunction("EXPAND", 2, 4, Expand, ArrayFlags, AllowRange.Only, 0); // Adds rows and columns to an array
        ce.RegisterFunction("HSTACK", 1, 254, HStack, ArrayFlags, AllowRange.All); // Puts arrays side by side in one array
        ce.RegisterFunction("TAKE", 2, 3, Take, ArrayFlags, AllowRange.Only, 0); // Returns rows or columns from the start or the end of an array
        ce.RegisterFunction("TOCOL", 1, 3, ToCol, ArrayFlags, AllowRange.Only, 0); // Returns the items of an array in one column
        ce.RegisterFunction("TOROW", 1, 3, ToRow, ArrayFlags, AllowRange.Only, 0); // Returns the items of an array in one row
        ce.RegisterFunction("TRIMRANGE", 1, 3, TrimRange, ArrayFlags, AllowRange.Only, 0); // Removes the blank rows and columns at the edges of an array
        ce.RegisterFunction("_TRO_ALL", 1, 1, static (ctx, args) => TrimReference(ctx, args[0], trimsFirst: true, trimsLast: true), ArrayFlags, AllowRange.All); // A function form of the operator `.:.`
        ce.RegisterFunction("_TRO_LEADING", 1, 1, static (ctx, args) => TrimReference(ctx, args[0], trimsFirst: true, trimsLast: false), ArrayFlags, AllowRange.All); // A function form of the operator `.:`
        ce.RegisterFunction("_TRO_TRAILING", 1, 1, static (ctx, args) => TrimReference(ctx, args[0], trimsFirst: false, trimsLast: true), ArrayFlags, AllowRange.All); // A function form of the operator `:.`
        ce.RegisterFunction("VSTACK", 1, 254, VStack, ArrayFlags, AllowRange.All); // Puts arrays one below the other in one array
        ce.RegisterFunction("WRAPCOLS", 2, 3, WrapCols, ArrayFlags, AllowRange.Only, 0); // Returns the items of a row or a column in columns of a given size
        ce.RegisterFunction("WRAPROWS", 2, 3, WrapRows, ArrayFlags, AllowRange.Only, 0); // Returns the items of a row or a column in rows of a given size

        ce.RefuseSheetRanges(XLError.CellReference, "EXPAND", "WRAPCOLS", "WRAPROWS");
        ce.UseAllCellsForOperator("DROP", "TAKE");
    }

    private static AnyValue ChooseCols(CalcContext ctx, Span<AnyValue> args)
    {
        return ChooseLines(ctx, args, chooseRows: false);
    }

    private static AnyValue ChooseRows(CalcContext ctx, Span<AnyValue> args)
    {
        return ChooseLines(ctx, args, chooseRows: true);
    }

    private static AnyValue ChooseLines(CalcContext ctx, Span<AnyValue> args, bool chooseRows)
    {
        if (!TryGetArray(args[0], ctx, out var array, out var error))
            return error;

        var numbers = new Array[args.Length - 1];
        var count = 0L;
        for (var i = 0; i < numbers.Length; ++i)
        {
            // Excel uses implicit intersection for a reference to more than one sheet, and this reference has no intersection.
            // The result of a function has a different error in a normal formula.
            if (args[i + 1].TryPickReference(out var reference, out _) && reference.IsThreeDimensional)
                return ctx.IsArrayFormula ? reference.AreasError : XLError.CellReference;

            // Excel converts each single value to a number, and then it compares the numbers with the size.
            if (!TryGetArray(args[i + 1], ctx, out numbers[i], out error) ||
                (args[i + 1].TryPickSingleOrMultiValue(out var single, out _, ctx) && !single.ToNumber(ctx).TryPickT0(out _, out error)))
                return error;

            // The numbers of one argument are a row or a column.
            if (numbers[i].Width > 1 && numbers[i].Height > 1)
                return XLError.IncompatibleValue;

            count += numbers[i].Width * numbers[i].Height;
        }

        if (!IsValidSize(chooseRows ? count : array.Height, chooseRows ? array.Width : count))
            return XLError.NumberInvalid;

        var lineCount = chooseRows ? array.Height : array.Width;
        var lines = ctx.AllocateArray<int>((int)count);
        var line = 0;
        foreach (var number in numbers.SelectMany(static x => x))
        {
            ctx.ThrowIfCancelled();
            if (!number.ToNumber(ctx).TryPickT0(out var index, out error))
                return error;

            index = Math.Truncate(index);
            if (index == 0 || Math.Abs(index) > lineCount)
                return XLError.IncompatibleValue;

            // A negative number is a position from the end.
            lines[line++] = (int)(index > 0 ? index - 1 : lineCount + index);
        }

        return Select(array, lines, chooseRows);
    }

    private static AnyValue Drop(CalcContext ctx, Span<AnyValue> args)
    {
        return GetPart(ctx, args, isDrop: true);
    }

    private static AnyValue Take(CalcContext ctx, Span<AnyValue> args)
    {
        return GetPart(ctx, args, isDrop: false);
    }

    private static AnyValue GetPart(CalcContext ctx, Span<AnyValue> args, bool isDrop)
    {
        // If the array is a reference, the result is also a reference, e.g. in SUM(DROP(A1:A9,1):A4).
        Array? array = null;
        XLError error;
        var hasArea = args[0].TryPickArea(out var area, out _);
        if (!hasArea && !TryGetArray(args[0], ctx, out array, out error))
            return error;

        var height = hasArea ? area.RowSpan : array!.Height;
        var width = hasArea ? area.ColumnSpan : array!.Width;
        if (!TryGetLines(ctx, args, 1, height, isDrop, out var firstRow, out var rows, out error) ||
            !TryGetLines(ctx, args, 2, width, isDrop, out var firstColumn, out var columns, out error))
            return error;

        // Excel has no empty array.
        if (rows == 0 || columns == 0)
            return XLError.Calculation;

        if (rows == height && columns == width)
            return args[0];

        if (!hasArea)
            return new SlicedArray(array!, firstRow, rows, firstColumn, columns);

        var top = area.FirstAddress.RowNumber + firstRow;
        var left = area.FirstAddress.ColumnNumber + firstColumn;
        return new Reference(XLRangeAddress.FromSheetRange(area.Worksheet, new Area(top, left, top + rows - 1, left + columns - 1)));
    }

    /// <summary>
    /// Get the rows or the columns that stay in the result of TAKE or DROP.
    /// </summary>
    private static bool TryGetLines(CalcContext ctx, Span<AnyValue> args, int index, int size, bool isDrop, out int first, out int count, out XLError error)
    {
        first = 0;
        count = size;

        // Without the argument, all rows or columns stay.
        if (!TryGetNumber(args, index, isDrop ? 0 : size, ctx, out var number, out error))
            return false;

        // A negative number counts from the end.
        number = Math.Truncate(number);
        var selected = (int)Math.Min(Math.Abs(number), size);
        count = isDrop ? size - selected : selected;
        if (isDrop == number > 0)
            first = size - count;

        return true;
    }

    private static AnyValue TrimRange(CalcContext ctx, Span<AnyValue> args)
    {
        Array? array = null;
        XLError error;
        var hasArea = args[0].TryPickArea(out var area, out _);
        if ((!hasArea && !TryGetArray(args[0], ctx, out array, out error)) ||
            !TryGetEdges(args, 1, ctx, out var trimsTop, out var trimsBottom, out error) ||
            !TryGetEdges(args, 2, ctx, out var trimsLeft, out var trimsRight, out error))
            return error;

        return Trim(ctx, args[0], area, array, trimsTop, trimsBottom, trimsLeft, trimsRight);

        // 0 is no edge, 1 is the first edge, 2 is the last edge and 3 is both edges.
        static bool TryGetEdges(Span<AnyValue> args, int index, CalcContext ctx, out bool trimsFirst, out bool trimsLast, out XLError error)
        {
            trimsFirst = trimsLast = false;
            if (!TryGetNumber(args, index, 3, ctx, out var edges, out error))
                return false;

            edges = Math.Truncate(edges);
            trimsFirst = edges is 1 or 3;
            trimsLast = edges is 2 or 3;
            error = XLError.IncompatibleValue;
            return edges is >= 0 and <= 3;
        }
    }

    /// <summary>
    /// The function of an operator of trimmed ranges. The operator uses the same edges for the rows and the columns.
    /// </summary>
    private static AnyValue TrimReference(CalcContext ctx, AnyValue value, bool trimsFirst, bool trimsLast)
    {
        Array? array = null;
        if (!value.TryPickArea(out var area, out _) && !TryGetArray(value, ctx, out array, out var error))
            return error;

        return Trim(ctx, value, area, array, trimsFirst, trimsLast, trimsFirst, trimsLast);
    }

    /// <summary>
    /// Remove the blank edges of the <paramref name="value"/>. If it is a reference, the result is also a reference, as for TAKE.
    /// </summary>
    /// <param name="ctx">The context of the calculation.</param>
    /// <param name="value">A reference or an array.</param>
    /// <param name="area">The area of the reference. The method does not use it for an array.</param>
    /// <param name="array">The array, or <c>null</c> for a reference.</param>
    /// <param name="trimsTop">Remove the blank rows at the top?</param>
    /// <param name="trimsBottom">Remove the blank rows at the bottom?</param>
    /// <param name="trimsLeft">Remove the blank columns at the left?</param>
    /// <param name="trimsRight">Remove the blank columns at the right?</param>
    private static AnyValue Trim(CalcContext ctx, AnyValue value, XLRangeAddress area, Array? array, bool trimsTop, bool trimsBottom, bool trimsLeft, bool trimsRight)
    {
        // Excel has no reference to zero cells.
        if ((array is null ? GetUsedPart(ctx, area) : GetUsedPart(ctx, array)) is not { } used)
            return XLError.CellReference;

        // An array can be larger than a sheet, e.g. TRANSPOSE(A:A). So the parts are not areas.
        var full = array is null ? ArrayPart.From(Area.FromRangeAddress(area)) : new ArrayPart(1, 1, array.Height, array.Width);
        var part = new ArrayPart(
            trimsTop ? used.Top : full.Top,
            trimsLeft ? used.Left : full.Left,
            trimsBottom ? used.Bottom : full.Bottom,
            trimsRight ? used.Right : full.Right);
        if (part == full)
            return value;

        return array is null
            ? new Reference(XLRangeAddress.FromSheetRange(area.Worksheet, new Area(part.Top, part.Left, part.Bottom, part.Right)))
            : new SlicedArray(array, part.Top - 1, part.Bottom - part.Top + 1, part.Left - 1, part.Right - part.Left + 1);
    }

    /// <summary>
    /// Get the smallest area with all cells that are not blank. It reads only the used cells, so a reference can be a full sheet.
    /// </summary>
    private static ArrayPart? GetUsedPart(CalcContext ctx, XLRangeAddress area)
    {
        var sheet = area.Worksheet ?? ctx.Worksheet;
        ArrayPart? used = null;
        var cells = ctx.GetUsedCells(sheet, Area.FromRangeAddress(area));
        while (cells.MoveNext())
        {
            ctx.ThrowIfCancelled();
            var point = cells.Current;
            if (!ctx.GetCellValue(sheet, point.Row, point.Column).IsBlank)
                used = Extend(used, point.Row, point.Column);
        }

        return used;
    }

    private static ArrayPart? GetUsedPart(CalcContext ctx, Array array)
    {
        // The calculation of a cell can increase the used size.
        ArrayPart? used = null;
        for (var row = 0; row < array.UsedHeight; ++row)
        {
            ctx.ThrowIfCancelled();
            for (var column = 0; column < array.UsedWidth; ++column)
            {
                if (!array[row, column].IsBlank)
                    used = Extend(used, row + 1, column + 1);
            }
        }

        return used;
    }

    private static ArrayPart Extend(ArrayPart? part, int row, int column)
    {
        return part is { } used
            ? new ArrayPart(
                Math.Min(used.Top, row),
                Math.Min(used.Left, column),
                Math.Max(used.Bottom, row),
                Math.Max(used.Right, column))
            : new ArrayPart(row, column, row, column);
    }

    /// <summary>
    /// The positions of a part of an array or of a sheet. The first position is 1.
    /// </summary>
    private readonly record struct ArrayPart(int Top, int Left, int Bottom, int Right)
    {
        internal static ArrayPart From(Area area) => new(area.TopRow, area.LeftColumn, area.BottomRow, area.RightColumn);
    }

    private static AnyValue Expand(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetArrayWithoutError(args[0], ctx, out var array, out var error) ||
            !TryGetSize(ctx, args, 1, array.Height, out var rows, out error) ||
            !TryGetSize(ctx, args, 2, array.Width, out var columns, out error))
            return error;

        if (rows < array.Height || columns < array.Width)
            return XLError.IncompatibleValue;

        if (!IsValidSize(rows, columns))
            return XLError.NumberInvalid;

        // Excel fills the new items with a blank value if the formula has the last comma without a value.
        var padding = ScalarValue.Blank;
        var isPaddingOmitted = args.Length > 3 && args[3].IsBlank;
        if (!isPaddingOmitted && !GetPadding(ctx, args, 3).TryPickT0(out padding, out error))
            return error;

        if (rows == array.Height && columns == array.Width)
            return array;

        return new ResizedArray(ReplaceLambda(array), (int)rows, (int)columns, padding);

        static bool TryGetSize(CalcContext ctx, Span<AnyValue> args, int index, int defaultSize, out double size, out XLError error)
        {
            // Unlike in the other functions, a blank cell is the same as an omitted argument.
            size = defaultSize;
            error = default;
            if (index >= args.Length || (ToScalarValue(args[index], ctx).TryPickT0(out var value, out _) && value.IsBlank))
                return true;

            if (!TryGetNumber(args, index, defaultSize, ctx, out size, out error))
                return false;

            size = Math.Truncate(size);
            return true;
        }
    }

    private static AnyValue HStack(CalcContext ctx, Span<AnyValue> args)
    {
        return Stack(ctx, args, isVertical: false);
    }

    private static AnyValue VStack(CalcContext ctx, Span<AnyValue> args)
    {
        return Stack(ctx, args, isVertical: true);
    }

    /// <summary>
    /// Put arrays below each other or next to each other in one array. An array without an item in a row or column has <c>#N/A</c> there.
    /// </summary>
    internal static AnyValue Stack(CalcContext ctx, Span<AnyValue> args, bool isVertical)
    {
        if (args.Length == 1 && args[0].IsLambda)
            return args[0];

        // The arrays of HSTACK are transposed, so the code is the same for both directions.
        var parts = new List<Array>(args.Length);
        foreach (var arg in args)
        {
            // An error in a cell or in an array is an item, but an error value is not.
            if (arg.TryPickError(out var error))
                return error;

            AddParts(ctx, arg, !isVertical, parts);
        }

        if (!IsValidSize(parts.Sum(static x => (long)x.Height), parts.Max(static x => x.Width), isTransposed: !isVertical))
            return XLError.NumberInvalid;

        var stack = parts.Count == 1 ? parts[0] : new StackedArray(parts);
        return isVertical ? stack : new TransposedArray(stack);
    }

    private static AnyValue ToCol(CalcContext ctx, Span<AnyValue> args)
    {
        return ToLine(ctx, args, isRow: false);
    }

    private static AnyValue ToRow(CalcContext ctx, Span<AnyValue> args)
    {
        return ToLine(ctx, args, isRow: true);
    }

    private static AnyValue ToLine(CalcContext ctx, Span<AnyValue> args, bool isRow)
    {
        if (!TryGetNumber(args, 1, 0, ctx, out var ignore, out var error) ||
            !TryGetLogical(args, 2, ctx, out var scanByColumn, out error))
            return error;

        ignore = Math.Truncate(ignore);
        if (ignore is < 0 or > 3)
            return XLError.IncompatibleValue;

        if (args[0].IsLambda)
            return args[0];

        // The items of each part go through a row first, so a scan by column needs transposed parts.
        var parts = new List<Array>(1);
        AddParts(ctx, args[0], scanByColumn, parts);
        var maxCount = isRow ? XLHelper.MaxColumnNumber : XLHelper.MaxRowNumber;
        if (ignore == 0)
        {
            var count = parts.Sum(static x => (long)x.Width * x.Height);
            return count <= maxCount
                ? CreateLine(parts.Count == 1 ? parts[0] : new StackedArray(parts), (int)count)
                : XLError.NumberInvalid;
        }

        var ignoresBlanks = ignore is 1 or 3;
        var ignoresErrors = ignore is 2 or 3;
        if (parts[0].HasReferences)
            return CreateLineWithReferences(parts[0]);

        var values = ctx.AllocateArray<ScalarValue>(16);
        var valueCount = 0;
        foreach (var part in parts)
        {
            // The calculation of a cell can increase the used size.
            for (var row = 0; row < (ignoresBlanks ? part.UsedHeight : part.Height); ++row)
            {
                ctx.ThrowIfCancelled();
                for (var column = 0; column < (ignoresBlanks ? part.UsedWidth : part.Width); ++column)
                {
                    var value = part[row, column];
                    if ((ignoresBlanks && value.IsBlank) || (ignoresErrors && value.IsError))
                        continue;

                    if (valueCount == maxCount)
                        return XLError.NumberInvalid;

                    if (valueCount == values.Length)
                    {
                        var largerValues = ctx.AllocateArray<ScalarValue>(2 * valueCount);
                        values.CopyTo(largerValues, 0);
                        values = largerValues;
                    }

                    values[valueCount++] = value;
                }
            }
        }

        // Excel has no empty array.
        if (valueCount == 0)
            return XLError.Calculation;

        return CreateLine(new LiteralArray(1, valueCount, new ArraySegment<ScalarValue>(values, 0, valueCount)), valueCount);

        // A reference is not a blank value and not an error. An array with references is not larger than the limit of IsValidSize.
        AnyValue CreateLineWithReferences(Array part)
        {
            var positions = new List<int>();
            for (var row = 0; row < part.Height; ++row)
            {
                ctx.ThrowIfCancelled();
                for (var column = 0; column < part.Width; ++column)
                {
                    var item = part.GetItem(row, column);
                    if (!(ignoresBlanks && item.IsBlank) && !(ignoresErrors && item.IsError))
                        positions.Add(row * part.Width + column);
                }
            }

            if (positions.Count == 0)
                return XLError.Calculation;

            if (positions.Count > maxCount)
                return XLError.NumberInvalid;

            var items = new WrappedArray(part, part.Width * part.Height, 1, XLError.NoValueAvailable);
            return CreateLine(new SelectedRowsArray(items, positions), positions.Count);
        }

        AnyValue CreateLine(Array array, int count)
        {
            return new WrappedArray(array, isRow ? 1 : count, isRow ? count : 1, XLError.NoValueAvailable);
        }
    }

    private static AnyValue WrapCols(CalcContext ctx, Span<AnyValue> args)
    {
        return Wrap(ctx, args, toRows: false);
    }

    private static AnyValue WrapRows(CalcContext ctx, Span<AnyValue> args)
    {
        return Wrap(ctx, args, toRows: true);
    }

    private static AnyValue Wrap(CalcContext ctx, Span<AnyValue> args, bool toRows)
    {
        if (!TryGetArrayWithoutError(args[0], ctx, out var vector, out var error))
            return error;

        if (vector.Width > 1 && vector.Height > 1)
            return XLError.IncompatibleValue;

        if (!TryGetNumber(args, 1, 0, ctx, out var wrapCount, out error))
            return error;

        wrapCount = Math.Truncate(wrapCount);
        if (wrapCount < 1)
            return XLError.NumberInvalid;

        if (!GetPadding(ctx, args, 2).TryPickT0(out var padding, out error))
            return error;

        if (vector is LambdaArray)
            return vector;

        // A row or a column that is longer than the vector has no more items than the vector.
        var count = vector.Width * vector.Height;
        var size = (int)Math.Min(wrapCount, count);
        var lines = (count - 1) / size + 1;
        if (!IsValidSize(lines, size, isTransposed: !toRows))
            return XLError.NumberInvalid;

        var rows = new WrappedArray(vector, lines, size, padding);
        return toRows ? rows : new TransposedArray(rows);
    }

    /// <summary>
    /// Get the value for the items that the original array does not have. An error is also a padding.
    /// </summary>
    private static OneOf<ScalarValue, XLError> GetPadding(CalcContext ctx, Span<AnyValue> args, int index)
    {
        return index < args.Length && !args[index].IsBlank ? ToScalarValue(args[index], ctx) : (ScalarValue)XLError.NoValueAvailable;
    }

    /// <summary>
    /// Add the arrays of an argument. An error is an array with one item, so the other items of the result stay. A
    /// reference to the cells of more than one sheet has one array for each sheet.
    /// </summary>
    private static void AddParts(CalcContext ctx, AnyValue arg, bool isTransposed, List<Array> parts)
    {
        if (arg.TryPickReference(out var reference, out _) && reference.IsThreeDimensional)
        {
            foreach (var area in reference.Areas)
                AddPart(new ReferenceArray(area, ctx));

            return;
        }

        AddPart(arg.TryPickSingleOrMultiValue(out var scalar, out var array, ctx) ? new ScalarArray(scalar, 1, 1) : ReplaceLambda(array));

        void AddPart(Array part) => parts.Add(isTransposed ? new TransposedArray(part) : part);
    }

    /// <summary>
    /// An array with more than one item can't have a lambda.
    /// </summary>
    private static Array ReplaceLambda(Array array)
    {
        return array is LambdaArray ? new ScalarArray(XLError.Calculation, 1, 1) : array;
    }

    /// <summary>
    /// Does an array of this size fit in a sheet and in the limit of a spill range? An operator on the array allocates
    /// memory for each item.
    /// </summary>
    internal static bool IsValidSize(double rows, double columns, bool isTransposed = false)
    {
        if (isTransposed)
            (rows, columns) = (columns, rows);

        return rows <= XLHelper.MaxRowNumber && columns <= XLHelper.MaxColumnNumber && rows * columns <= SpillTracker.MaxCells;
    }
}
