using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Exceptions;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// A base class for an 2D array. Every array is at least 1x1.
/// </summary>
internal abstract class Array : IEnumerable<ScalarValue>
{
    /// <summary>
    /// The largest number of items in a new array. It is the number of cells in 64 columns, and the array then needs
    /// approximately 1.5 GB. .NET can't create an array for all cells of a sheet.
    /// </summary>
    internal const int MaxItems = 64 * XLHelper.MaxRowNumber;

    /// <summary>
    /// Width of the array, at least 1.
    /// </summary>
    public abstract int Width { get; }

    /// <summary>
    /// Height of the array, at least 1.
    /// </summary>
    public abstract int Height { get; }

    /// <summary>
    /// The number of columns up to the last one that can have a value. All elements of the other columns are blank, so
    /// a search for a value that is not blank does not have to read them. The calculation of a cell can increase it.
    /// </summary>
    public virtual int UsedWidth => Width;

    /// <summary>
    /// The number of rows up to the last one that can have a value. All elements of the other rows are blank, so
    /// a search for a value that is not blank does not have to read them. The calculation of a cell can increase it.
    /// </summary>
    public virtual int UsedHeight => Height;

    /// <summary>
    /// The number of rows before the repeated row. All rows from the repeated row to the last row have the same elements, so a
    /// calculation needs only one of them. It is <see cref="Height"/> for an array without a repeated row. The calculation of a cell can
    /// increase it.
    /// </summary>
    public virtual int DistinctHeight => Height;

    /// <summary>
    /// The number of arrays that a read of an element goes through before the array with the values. It is <c>0</c> for an
    /// array that is not a view of another array.
    /// </summary>
    public virtual int ViewDepth => 0;

    /// <summary>
    /// Get a value at specified coordinate.
    /// </summary>
    /// <param name="y">Uses 0-based notation.</param>
    /// <param name="x">Uses 0-based notation.</param>
    public abstract ScalarValue this[int y, int x] { get; }

    /// <summary>
    /// Can an item be a reference, an array or a lambda? The value of a reference or an array is <c>#VALUE!</c>, and the value of a lambda is
    /// <c>#CALC!</c>. See <see cref="ReferencesArray"/>, <see cref="NestedArray"/> and <see cref="FunctionItem"/>.
    /// </summary>
    public virtual bool HasReferences => false;

    /// <summary>
    /// Get the item at specified coordinate. Unlike the value, it can be a reference, an array or a lambda.
    /// </summary>
    /// <param name="y">Uses 0-based notation.</param>
    /// <param name="x">Uses 0-based notation.</param>
    public virtual AnyValue GetItem(int y, int x) => this[y, x].ToAnyValue();

    /// <summary>
    /// Is an item a reference or an array? A lambda is not such an item. A part of an array with <see cref="HasReferences"/> can have only
    /// other items.
    /// </summary>
    public bool ContainsReference(CalcContext ctx)
    {
        if (!HasReferences)
            return false;

        for (var row = 0; row < Height; ++row)
        {
            ctx.ThrowIfCancelled();
            for (var column = 0; column < Width; ++column)
            {
                var item = GetItem(row, column);
                if (!item.TryPickScalar(out _, out _) && !item.IsLambda)
                    return true;
            }
        }

        return false;
    }

    /// <summary>
    /// An iterator over all elements of an array, from top to bottom, from left to right.
    /// </summary>
    public virtual IEnumerator<ScalarValue> GetEnumerator() => FlattenArray().GetEnumerator();

    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

    protected IEnumerable<ScalarValue> FlattenArray()
    {
        for (int row = 0; row < Height; row++)
        {
            for (int col = 0; col < Width; col++)
            {
                yield return this[row, col];
            }
        }
    }

    /// <summary>
    /// Return a new array that was created by applying a function to each element of the array.
    /// </summary>
    /// <returns>The new array, or an error if the array has too many items.</returns>
    public AnyValue Apply(Func<ScalarValue, ScalarValue> op, CalcContext ctx)
    {
        if (!CanCreate(Height, Width))
            return XLError.NumberInvalid;

        return CreateRows(Height, Width, DistinctHeight, (data, y) =>
        {
            for (var x = 0; x < Width; ++x)
                data[y, x] = op(this[y, x]);
        }, ctx);
    }

    /// <summary>
    /// Return a new array that was created by applying a function to each element of the left and right array.
    /// Arrays can have different size and missing values are replaced by <c>#N/A</c>.
    /// </summary>
    /// <returns>The new array, or an error if the array has too many items.</returns>
    public AnyValue Apply(Array rightArray, BinaryFunc func, CalcContext ctx)
    {
        var leftArray = this;
        var width = Math.Max(leftArray.Width, rightArray.Width);
        var height = Math.Max(leftArray.Height, rightArray.Height);
        if (!CanCreate(height, width))
            return XLError.NumberInvalid;

        return CreateRows(height, width, Math.Max(leftArray.GetDistinctHeight(height), rightArray.GetDistinctHeight(height)), (data, y) =>
        {
            for (var x = 0; x < width; ++x)
            {
                var leftItem = x < leftArray.Width && y < leftArray.Height ? leftArray[y, x] : XLError.NoValueAvailable;
                var rightItem = x < rightArray.Width && y < rightArray.Height ? rightArray[y, x] : XLError.NoValueAvailable;
                data[y, x] = func(leftItem, rightItem, ctx);
            }
        }, ctx);
    }

    /// <summary>
    /// Return a new array with the same elements that is not a view of another array.
    /// </summary>
    public Array Copy(CalcContext ctx)
    {
        if (HasReferences)
        {
            var items = ctx.AllocateArray<AnyValue>(Height, Width);
            var hasArray = false;
            for (var y = 0; y < Height; ++y)
            {
                ctx.ThrowIfCancelled();
                for (var x = 0; x < Width; ++x)
                {
                    items[y, x] = GetItem(y, x);
                    hasArray |= items[y, x].TryPickArray(out _);
                }
            }

            // In a normal formula, a function reads only the first item of an array of references.
            return hasArray ? new NestedArray(items) : new ReferencesArray(items);
        }

        var data = ctx.AllocateArray<ScalarValue>(Height, Width);
        for (var y = 0; y < Height; ++y)
        {
            ctx.ThrowIfCancelled();
            for (var x = 0; x < Width; ++x)
                data[y, x] = this[y, x];
        }

        return new ConstArray(data);
    }

    /// <summary>
    /// Create an array from the results of a calculation. The calculation reads only one of the rows that have the same elements.
    /// </summary>
    /// <param name="height">The number of rows of the array.</param>
    /// <param name="width">The number of columns of the array.</param>
    /// <param name="distinctHeight">The largest <see cref="DistinctHeight"/> of the arrays that the calculation reads.</param>
    /// <param name="setRow">Calculate the results of a row.</param>
    /// <param name="ctx">The context of the formula.</param>
    internal static Array CreateRows(int height, int width, int distinctHeight, Action<ScalarValue[,], int> setRow, CalcContext ctx)
    {
        // Most functions read all elements of the array.
        if (!CanCreate(height, width))
            throw new ArrayTooLargeException();

        // The height does not change here. In the calculation chain, a cell that adds a row starts the formula again. The methods
        // of IXLWorksheet that evaluate a formula calculate all spill ranges before the formula.
        var data = ctx.AllocateArray<ScalarValue>(Math.Min(distinctHeight + 1, height), width);
        for (var y = 0; y < data.GetLength(0); ++y)
        {
            ctx.ThrowIfCancelled();
            setRow(data, y);
        }

        return data.GetLength(0) == height ? new ConstArray(data) : new RepeatedLastRowArray(data, height);
    }

    /// <summary>
    /// Get the <see cref="DistinctHeight"/> of the array, if the array has more rows with the same value in all elements after its
    /// last row.
    /// </summary>
    protected internal int GetDistinctHeight(int height) => height > Height ? Height : Math.Min(DistinctHeight, height);

    /// <summary>
    /// Can the calculation create an array of values with this size?
    /// </summary>
    internal static bool CanCreate(int height, int width) => (long)height * width <= MaxItems;

    /// <summary>
    /// Broadcast array for calculation of array formulas.
    /// </summary>
    public Array Broadcast(int rows, int columns)
    {
        if (Width == columns && Height == rows)
            return this;

        if (Width == 1 && Height == 1)
            return new ScalarArray(this[0, 0], columns, rows);

        if (Width == 1)
            return new RepeatedColumnArray(this, rows, columns);

        if (Height == 1)
            return new RepeatedRowArray(this, rows, columns);

        return new ResizedArray(this, rows, columns);
    }
}

/// <summary>
/// An array of scalar values.
/// </summary>
internal class ConstArray : Array
{
    private readonly ScalarValue[,] _data;

    public ConstArray(ScalarValue[,] data)
    {
        if (data.GetLength(0) < 1 || data.GetLength(1) < 1)
            throw new ArgumentException("Array must be at least 1x1.", nameof(data));
        _data = data;
    }

    public override ScalarValue this[int y, int x] => _data[y, x];

    public override int Width => _data.GetLength(1);

    public override int Height => _data.GetLength(0);
}

/// <summary>
/// An array of scalar values that has the last row of the values in all other rows. The result for a full column needs only the
/// memory for the used rows.
/// </summary>
internal sealed class RepeatedLastRowArray : Array
{
    private readonly ScalarValue[,] _data;
    private readonly int _lastRow;
    private readonly bool _isLastRowBlank = true;

    public RepeatedLastRowArray(ScalarValue[,] data, int height)
    {
        _data = data;
        _lastRow = data.GetLength(0) - 1;
        Height = height;
        for (var column = 0; column < Width; ++column)
            _isLastRowBlank &= data[_lastRow, column].IsBlank;
    }

    public override ScalarValue this[int y, int x]
    {
        get
        {
            if (y >= Height)
                throw new IndexOutOfRangeException();

            return _data[Math.Min(y, _lastRow), x];
        }
    }

    public override int Width => _data.GetLength(1);

    public override int Height { get; }

    public override int UsedHeight => _isLastRowBlank ? _lastRow : Height;

    public override int DistinctHeight => _lastRow;
}

/// <summary>
/// Array for array literal from a parser. It uses a 1D array of values as a storage.
/// </summary>
internal class LiteralArray : Array
{
    private readonly int _rows;
    private readonly int _columns;
    private readonly IReadOnlyList<ScalarValue> _elements;

    /// <summary>
    /// Create a new instance of a <see cref="LiteralArray"/>.
    /// </summary>
    /// <param name="rows">Number of rows of an array/</param>
    /// <param name="columns">Number of columns of an array.</param>
    /// <param name="elements">Row by row data of the array. Has the expected size of an array.</param>
    public LiteralArray(int rows, int columns, IReadOnlyList<ScalarValue> elements)
    {
        if (rows * columns != elements.Count)
            throw new ArgumentException("Number of elements in not the same as size of an array.", nameof(elements));

        _rows = rows;
        _columns = columns;
        _elements = elements;
    }

    public override ScalarValue this[int y, int x]
    {
        get
        {
            if (x < 0 || x >= _columns)
                throw new ArgumentOutOfRangeException(nameof(x));

            return _elements[y * _columns + x];
        }
    }

    public override int Width => _columns;

    public override int Height => _rows;
}

/// <summary>
/// A special case of an array that is actually only numbers.
/// </summary>
internal class NumberArray : Array
{
    private readonly double[,] _data;

    public NumberArray(double[,] data)
    {
        _data = data;
    }

    public override ScalarValue this[int y, int x] => _data[y, x];

    public override int Width => _data.GetLength(1);

    public override int Height => _data.GetLength(0);
}

/// <summary>
/// An array that retrieves its value directly from the worksheet without allocating extra memory.
/// </summary>
internal class ReferenceArray : Array
{
    private readonly XLRangeAddress _area;
    private readonly CalcContext _context;
    private readonly int _offsetColumn;
    private readonly int _offsetRow;

    public ReferenceArray(XLRangeAddress area, CalcContext context)
    {
        _area = area;
        _context = context;
        _offsetColumn = _area.FirstAddress.ColumnNumber;
        _offsetRow = area.FirstAddress.RowNumber;
    }

    public override ScalarValue this[int y, int x] => _context.GetCellValue(_area.Worksheet, y + _offsetRow, x + _offsetColumn);

    public override int Width => _area.ColumnSpan;

    public override int Height => _area.RowSpan;

    public override int UsedWidth => Math.Clamp(_context.GetLastUsedColumn(_area.Worksheet, Area.FromRangeAddress(_area)) - _offsetColumn + 1, 0, Width);

    public override int UsedHeight => Math.Clamp(_context.GetLastUsedRow(_area.Worksheet, Area.FromRangeAddress(_area)) - _offsetRow + 1, 0, Height);

    public override int DistinctHeight => UsedHeight;
}

internal class RepeatedColumnArray : Array
{
    private readonly Array _columnArray;

    public RepeatedColumnArray(Array oneColumnArray, int rows, int columns)
    {
        Debug.Assert(oneColumnArray.Width == 1);
        _columnArray = oneColumnArray;
        Width = columns;
        Height = rows;
        ViewDepth = oneColumnArray.ViewDepth + 1;
    }

    public override int ViewDepth { get; }

    public override int Width { get; }

    public override int Height { get; }

    public override ScalarValue this[int row, int column]
    {
        get
        {
            if (row >= Height || column >= Width)
                throw new IndexOutOfRangeException();

            if (row >= _columnArray.Height)
                return XLError.NoValueAvailable;

            return _columnArray[row, 0];
        }
    }

    public override bool HasReferences => _columnArray.HasReferences;

    public override AnyValue GetItem(int y, int x) => y < _columnArray.Height ? _columnArray.GetItem(y, 0) : XLError.NoValueAvailable;

    public override int DistinctHeight => _columnArray.GetDistinctHeight(Height);
}

internal class RepeatedRowArray : Array
{
    private readonly Array _rowArray;

    internal RepeatedRowArray(Array oneRowArray, int rows, int columns)
    {
        Debug.Assert(oneRowArray.Height == 1);
        _rowArray = oneRowArray;
        Width = columns;
        Height = rows;
        ViewDepth = oneRowArray.ViewDepth + 1;
    }

    public override int ViewDepth { get; }

    public override int Width { get; }

    public override int Height { get; }

    public override ScalarValue this[int row, int column]
    {
        get
        {
            if (row >= Height || column >= Width)
                throw new IndexOutOfRangeException();

            if (column >= _rowArray.Width)
                return XLError.NoValueAvailable;

            return _rowArray[0, column];
        }
    }

    public override bool HasReferences => _rowArray.HasReferences;

    public override AnyValue GetItem(int y, int x) => x < _rowArray.Width ? _rowArray.GetItem(0, x) : XLError.NoValueAvailable;

    public override int DistinctHeight => 0;
}

/// <summary>
/// An array from rows with a different number of items. The items after the end of a row have the value of the padding.
/// </summary>
internal sealed class RowsArray : Array
{
    private readonly IReadOnlyList<ScalarValue[]> _rows;
    private readonly ScalarValue _padding;

    public RowsArray(IReadOnlyList<ScalarValue[]> rows, int width, ScalarValue padding)
    {
        _rows = rows;
        _padding = padding;
        Width = width;
    }

    public override int Width { get; }

    public override int Height => _rows.Count;

    public override ScalarValue this[int y, int x]
    {
        get
        {
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(x, Width);
            var row = _rows[y];
            return x < row.Length ? row[x] : _padding;
        }
    }
}

/// <summary>
/// A resize array from another array. Extra items have the value of the padding.
/// </summary>
internal class ResizedArray : Array
{
    private readonly Array _original;
    private readonly ScalarValue _padding;

    public ResizedArray(Array original, int rows, int columns)
        : this(original, rows, columns, XLError.NoValueAvailable)
    {
    }

    public ResizedArray(Array original, int rows, int columns, ScalarValue padding)
    {
        _original = original;
        _padding = padding;
        Height = rows;
        Width = columns;
        ViewDepth = original.ViewDepth + 1;
    }

    public override int Width { get; }

    public override int Height { get; }

    public override int ViewDepth { get; }

    public override ScalarValue this[int y, int x]
    {
        get
        {
            if (y >= Height || x >= Width)
                throw new IndexOutOfRangeException();

            return y < _original.Height && x < _original.Width
                ? _original[y, x]
                : _padding;
        }
    }

    public override bool HasReferences => _original.HasReferences;

    public override AnyValue GetItem(int y, int x) => y < _original.Height && x < _original.Width ? _original.GetItem(y, x) : _padding.ToAnyValue();

    public override int DistinctHeight => _original.GetDistinctHeight(Height);
}

/// <summary>
/// The unit matrix. The items on the diagonal are <c>1</c> and the other items are <c>0</c>, so it needs no memory.
/// </summary>
internal class UnitMatrix : Array
{
    private readonly int _size;

    public UnitMatrix(int size)
    {
        _size = size;
    }

    public override int Width => _size;

    public override int Height => _size;

    public override ScalarValue this[int y, int x] => y == x ? 1 : 0;
}

/// <summary>
/// An array of numbers with the same difference between two adjacent elements. The numbers go through a row first, then
/// through the next row. The array calculates the elements, so a large array needs no memory.
/// </summary>
internal class SequenceArray : Array
{
    private readonly double _start;
    private readonly double _step;

    public SequenceArray(int rows, int columns, double start, double step)
    {
        Height = rows;
        Width = columns;
        _start = start;
        _step = step;
    }

    public override int Width { get; }

    public override int Height { get; }

    public override ScalarValue this[int y, int x]
    {
        get
        {
            var number = _start + ((double)y * Width + x) * _step;
            return double.IsFinite(number) ? number : XLError.NumberInvalid;
        }
    }
}

/// <summary>
/// An array with some rows of another array.
/// </summary>
internal class SelectedRowsArray : Array
{
    private readonly Array _original;
    private readonly IReadOnlyList<int> _rows;

    public SelectedRowsArray(Array original, IReadOnlyList<int> rows)
    {
        _original = original;
        _rows = rows;
        ViewDepth = original.ViewDepth + 1;
    }

    public override int Width => _original.Width;

    public override int Height => _rows.Count;

    public override int UsedWidth => _original.UsedWidth;

    public override int ViewDepth { get; }

    public override ScalarValue this[int y, int x] => _original[_rows[y], x];

    public override bool HasReferences => _original.HasReferences;

    public override AnyValue GetItem(int y, int x) => _original.GetItem(_rows[y], x);
}

/// <summary>
/// An array with the rows of other arrays, one array below the other. An item to the right of a narrow array is <c>#N/A</c>.
/// </summary>
internal class StackedArray : Array
{
    private readonly IReadOnlyList<Array> _parts;

    /// <summary>
    /// The row after the last row of each part.
    /// </summary>
    private readonly int[] _ends;

    public StackedArray(IReadOnlyList<Array> parts)
    {
        _parts = parts;
        _ends = new int[parts.Count];
        for (var i = 0; i < _ends.Length; ++i)
        {
            Width = Math.Max(Width, parts[i].Width);
            Height += parts[i].Height;
            _ends[i] = Height;
            ViewDepth = Math.Max(ViewDepth, parts[i].ViewDepth + 1);
            HasReferences |= parts[i].HasReferences;
        }
    }

    public override int Width { get; }

    public override int Height { get; }

    public override int ViewDepth { get; }

    public override ScalarValue this[int y, int x]
    {
        get
        {
            var (part, row) = GetPart(y);
            return x < part.Width ? part[row, x] : XLError.NoValueAvailable;
        }
    }

    public override bool HasReferences { get; }

    public override AnyValue GetItem(int y, int x)
    {
        var (part, row) = GetPart(y);
        return x < part.Width ? part.GetItem(row, x) : XLError.NoValueAvailable;
    }

    private (Array Part, int Row) GetPart(int y)
    {
        // The search gives the complement of the index of the next larger end, if the row is not an end.
        var index = System.Array.BinarySearch(_ends, y);
        index = index < 0 ? ~index : index + 1;
        var part = _parts[index];
        return (part, y - _ends[index] + part.Height);
    }
}

/// <summary>
/// An array with the items of another array in different rows. The items go through a row first, then through the next
/// row, in both arrays. The items after the last one have the value of the padding.
/// </summary>
internal class WrappedArray : Array
{
    private readonly Array _original;
    private readonly ScalarValue _padding;

    public WrappedArray(Array original, int rows, int columns, ScalarValue padding)
    {
        _original = original;
        _padding = padding;
        Height = rows;
        Width = columns;
        ViewDepth = original.ViewDepth + 1;
    }

    public override int Width { get; }

    public override int Height { get; }

    public override int ViewDepth { get; }

    public override ScalarValue this[int y, int x]
    {
        get
        {
            var (row, column) = Math.DivRem((long)y * Width + x, _original.Width);
            return row < _original.Height ? _original[(int)row, (int)column] : _padding;
        }
    }

    public override bool HasReferences => _original.HasReferences;

    public override AnyValue GetItem(int y, int x)
    {
        var (row, column) = Math.DivRem((long)y * Width + x, _original.Width);
        return row < _original.Height ? _original.GetItem((int)row, (int)column) : _padding.ToAnyValue();
    }
}

/// <summary>
/// An array where all elements have same value.
/// </summary>
internal class ScalarArray : Array
{
    private readonly ScalarValue _value;
    private readonly int _columns;
    private readonly int _rows;

    public ScalarArray(ScalarValue value, int columns, int rows)
    {
        if (columns < 1) throw new ArgumentOutOfRangeException(nameof(columns));
        if (rows < 1) throw new ArgumentOutOfRangeException(nameof(rows));
        _value = value;
        _columns = columns;
        _rows = rows;
    }

    public override int Width => _columns;

    public override int Height => _rows;

    public override ScalarValue this[int y, int x]
    {
        get
        {
            if (x < 0 || x >= _columns || y < 0 || y >= _rows)
                throw new IndexOutOfRangeException();

            return _value;
        }
    }

    public override int DistinctHeight => 0;

    public override IEnumerator<ScalarValue> GetEnumerator()
    {
        return Enumerable.Range(0, _columns * _rows).Select(_ => _value).GetEnumerator();
    }
}

/// <summary>
/// The array of <see cref="FunctionDefinition.WholeArrayParameter"/> in a calculation for each item of a different argument. All
/// calls get the same array, so the first call checks its items for all calls.
/// </summary>
internal sealed class CheckedArray : Array
{
    private readonly Array _original;
    private int? _checkedCount;
    private XLError? _error;

    public CheckedArray(Array original)
    {
        _original = original;
    }

    public override int Width => _original.Width;

    public override int Height => _original.Height;

    public override int ViewDepth => _original.ViewDepth;

    public override ScalarValue this[int y, int x] => _original[y, x];

    public override IEnumerator<ScalarValue> GetEnumerator() => _original.GetEnumerator();

    /// <summary>
    /// Get the result of an earlier check.
    /// </summary>
    /// <param name="count">The limit of the items. A different limit needs a new check.</param>
    /// <param name="error">The error of the first item that is not valid, or null if each item is valid.</param>
    /// <returns><c>false</c> if there was no check for this limit.</returns>
    public bool TryGetError(int count, out XLError? error)
    {
        error = _error;
        return _checkedCount == count;
    }

    public void SaveError(int count, XLError? error)
    {
        _checkedCount = count;
        _error = error;
    }
}

internal class TransposedArray : Array
{
    private readonly Array _original;

    public TransposedArray(Array original)
    {
        _original = original;
        ViewDepth = original.ViewDepth + 1;
    }

    public override ScalarValue this[int y, int x] => _original[x, y];

    public override bool HasReferences => _original.HasReferences;

    public override AnyValue GetItem(int y, int x) => _original.GetItem(x, y);

    public override int Width => _original.Height;

    public override int Height => _original.Width;

    public override int UsedWidth => _original.UsedHeight;

    public override int UsedHeight => _original.UsedWidth;

    public override int ViewDepth { get; }
}

/// <summary>
/// An array that is a rectangular slice of the original array.
/// </summary>
internal class SlicedArray : Array
{
    private readonly Array _original;
    private readonly int _rowOfs;
    private readonly int _colOfs;

    /// <summary>
    /// Create a sliced array from the original array.
    /// </summary>
    /// <param name="original">Original array.</param>
    /// <param name="rowOfs">The row offset indicating the starting row of the slice in the original array.</param>
    /// <param name="rows">The number of rows in the sliced array.</param>
    /// <param name="colOfs">The column offset indicating the starting column of the slice in the original array.</param>
    /// <param name="cols">The number of columns in the sliced array.</param>
    public SlicedArray(Array original, int rowOfs, int rows, int colOfs, int cols)
    {
        if (rowOfs < 0 || rows < 1 || colOfs < 0 || cols < 1 ||
            rowOfs + rows > original.Height ||
            colOfs + cols > original.Width)
            throw new ArgumentOutOfRangeException();

        _original = original;
        _rowOfs = rowOfs;
        Height = rows;
        _colOfs = colOfs;
        Width = cols;
        ViewDepth = original.ViewDepth + 1;
    }

    public override ScalarValue this[int y, int x] => _original[y + _rowOfs, x + _colOfs];

    public override bool HasReferences => _original.HasReferences;

    public override AnyValue GetItem(int y, int x) => _original.GetItem(y + _rowOfs, x + _colOfs);

    public override int Width { get; }

    public override int Height { get; }

    public override int UsedWidth => Math.Clamp(_original.UsedWidth - _colOfs, 0, Width);

    public override int UsedHeight => Math.Clamp(_original.UsedHeight - _rowOfs, 0, Height);

    public override int DistinctHeight => Math.Clamp(_original.DistinctHeight - _rowOfs, 0, Height);

    public override int ViewDepth { get; }
}
