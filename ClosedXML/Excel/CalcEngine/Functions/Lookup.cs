// Keep this file CodeMaid organised and cleaned
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Extensions;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    internal static partial class Lookup
    {
        /// <summary>The longest text of INDIRECT.</summary>
        private const int MaxReferenceTextLength = 255;

        /// <summary>
        /// <c>ADDRESS</c> adds no character of the address after this number of characters. The name of the sheet and the exclamation
        /// mark can have one character more. Recorded results of Excel for Windows have this limit.
        /// </summary>
        private const int MaxAddressLength = 258;

        public static void Register(FunctionRegistry ce)
        {
            ce.RegisterFunction("ADDRESS", 2, 5, WithoutLastOmitted(WithDefaults(AdaptAddress(Address), 2, 1, true), 4), FunctionFlags.Scalar | FunctionFlags.KeepsSingleValue); // Returns a reference as text to a single cell in a worksheet
            ce.RegisterFunction("ANCHORARRAY", 1, 1, AnchorArray, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All); // A function form of the spill range operator #
            ce.RegisterFunction("AREAS", 1, 1, Areas, FunctionFlags.Range, AllowRange.All); // Returns the number of areas in a reference
            ce.RegisterResultFunction("CHOOSE", 2, 255, Adapt(Choose), FunctionFlags.Range | FunctionFlags.ReturnsArray, (1, 254), AllowRange.Except, 0); // Chooses a value from a list of values
            ce.RegisterFunction("COLUMN", 0, 1, Column, FunctionFlags.Range, AllowRange.All); // Returns the column number of a reference
            ce.RegisterFunction("COLUMNS", 1, 1, Adapt(Columns), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the number of columns in a reference
            ce.RegisterFunction("FORMULATEXT", 1, 1, Information.FormulaText, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All); // Returns the formula at the given reference as text
            ce.RegisterFunction("HLOOKUP", 3, 4, AdaptLookupInTable(Hlookup), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 1); // Looks in the top row of an array and returns the value of the indicated cell
            ce.RegisterFunction("HYPERLINK", 1, 2, Adapt(Hyperlink), FunctionFlags.Scalar | FunctionFlags.SideEffect); // Creates a shortcut or jump that opens a document stored on a network server, an intranet, or the Internet
            ce.RegisterFunction("INDEX", 2, 4, AdaptIndex(Index), FunctionFlags.Range | FunctionFlags.UsesFirstItem | FunctionFlags.ReturnsArray | FunctionFlags.ArrayParameters | FunctionFlags.KeepsSingleValue, AllowRange.Only, 0); // Uses an index to choose a value from a reference or array
            ce.RegisterFunction("INDIRECT", 1, 2, AdaptLastOptional(Indirect, true), FunctionFlags.ReturnsReferences | FunctionFlags.Volatile); // Returns a reference indicated by a text value
            ce.RegisterFunction("LOOKUP", 2, 3, AdaptLastOptional(LookupFunction), FunctionFlags.Range | FunctionFlags.ArrayParameters | FunctionFlags.KeepsSingleValue, AllowRange.Except, 0); // Looks up values in a vector or array
            ce.RegisterFunction("MATCH", 2, 3, AdaptMatch(Match), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 1); // Looks up values in a reference or array
            ce.RegisterFunction("OFFSET", 3, 5, AdaptOffset(Offset), FunctionFlags.Range | FunctionFlags.ReturnsReferences | FunctionFlags.ReturnsArray | FunctionFlags.Volatile | FunctionFlags.KeepsSingleValue, AllowRange.Only, 0); // Returns a reference offset from a given reference
            ce.RegisterFunction("ROW", 0, 1, Row, FunctionFlags.Range | FunctionFlags.ReturnsArray, AllowRange.All); // Returns the row number of a reference
            ce.RegisterFunction("ROWS", 1, 1, Adapt(Rows), FunctionFlags.Range | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the number of rows in a reference
            //ce.RegisterFunction("RTD", , Rtd); // Retrieves real-time data from a program that supports COM automation
            ce.RegisterFunction("SINGLE", 1, 1, Single, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All); // A function form of the implicit intersection operator @
            ce.RegisterFunction("TRANSPOSE", 1, 1, Adapt(Transpose), FunctionFlags.Range | FunctionFlags.ReturnsArray | FunctionFlags.ArrayParameters, AllowRange.All); // Returns the transpose of an array
            ce.RegisterFunction("VLOOKUP", 3, 4, AdaptLookupInTable(Vlookup), FunctionFlags.Range | FunctionFlags.KeepsSingleValue, AllowRange.Only, 1); // Looks in the first column of an array and moves across the row to return the value of a cell

            ce.KeepWholeArray(2, "HLOOKUP", "VLOOKUP");
            ce.UseFirstLookupValue("HLOOKUP", "VLOOKUP");
            ce.UseOneResultForOperator("CHOOSE", "INDEX");
            ce.EvaluateOnlySelectedArgument("CHOOSE", static (ctx, index) => index.ToNumber(ctx).TryPickT0(out var number, out _) && number is >= 1 and < 255 ? (int)number : 0);
            ce.KeepFirstResult("SINGLE");
            ce.IntersectInNormalFormula("TRANSPOSE");
            ce.IntersectRange(2, "MATCH");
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

        private static ScalarValue Address(CalcContext ctx, double rowNumber, double? columnNumber, double absNumber, bool a1, string? sheetText)
        {
            // An omitted row is 0, but there is no value for an omitted column.
            if (columnNumber is null)
                return XLError.IncompatibleValue;

            var row = XLMath.ToLowerWholeNumber(rowNumber);
            var column = XLMath.ToLowerWholeNumber(columnNumber.Value);
            var absKind = XLMath.ToLowerWholeNumber(absNumber);
            if (absKind is < 1 or > 4)
                return XLError.IncompatibleValue;

            var absRow = absKind is 1 or 2;
            var absColumn = absKind is 1 or 3;
            if (!IsValid(row, XLHelper.MaxRowNumber, a1 || absRow) || !IsValid(column, XLHelper.MaxColumnNumber, a1 || absColumn))
                return XLError.IncompatibleValue;

            var address = a1
                ? $"{(absColumn ? "$" : "")}{XLHelper.GetColumnLetterFromNumber((int)column)}{(absRow ? "$" : "")}{GetText(row)}"
                : $"R{GetPosition(row, absRow)}C{GetPosition(column, absColumn)}";

            if (sheetText is null)
                return address;

            // An apostrophe in the name counts twice.
            const int maxNameLength = 255;
            if (sheetText.Length > maxNameLength || sheetText.Length + sheetText.AsSpan().Count('\'') > maxNameLength + 1)
                return XLError.IncompatibleValue;

            var name = SheetNameText.NeedsApostrophes(sheetText) ? sheetText.AlwaysEscapeSheetName() : sheetText;
            return name.Length + 1 + address.Length <= MaxAddressLength ? $"{name}!{address}" : CutAddress(name, address);

            // A relative position is the distance from the cell of the formula.
            static bool IsValid(double number, int max, bool isAbsolute) => number <= (isAbsolute ? max : max - 1) && number >= (isAbsolute ? 1 : 1 - max);

            static string GetText(double number) => number.ToString(CultureInfo.InvariantCulture);

            static string GetPosition(double number, bool isAbsolute) => isAbsolute ? GetText(number) : number == 0 ? string.Empty : $"[{GetText(number)}]";
        }

        /// <summary>
        /// Write the result of <c>ADDRESS</c> with a limit. Excel always writes the name and the exclamation mark. Then it writes each
        /// other character and each complete number that still fits, e.g. <c>name!RC16384</c> without the row.
        /// </summary>
        private static string CutAddress(string name, string address)
        {
            // A name of 256 characters with its apostrophes, and the exclamation mark, can have one character more than the limit.
            Span<char> result = stackalloc char[MaxAddressLength + 1];
            name.CopyTo(result);
            var length = name.Length;
            result[length++] = '!';
            for (var i = 0; i < address.Length;)
            {
                var end = i + 1;
                if (IsPartOfNumber(address[i]))
                {
                    while (end < address.Length && IsPartOfNumber(address[end]))
                        end++;
                }

                if (length + end - i <= MaxAddressLength)
                {
                    address.AsSpan(i, end - i).CopyTo(result[length..]);
                    length += end - i;
                }

                i = end;
            }

            return result[..length].ToString();

            static bool IsPartOfNumber(char c) => char.IsAsciiDigit(c) || c == '-';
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

        private static AnyValue Hlookup(CalcContext ctx, ScalarValue lookupValue, AnyValue rangeValue, AnyValue rowNumber, bool approximateSearchFlag)
        {
            if (lookupValue.IsError)
                return lookupValue.ToAnyValue();

            // Only the lookup value is converted to 0, not values in the range
            if (lookupValue.IsBlank)
                lookupValue = 0;

            if (Criteria.IsTooLong(lookupValue))
                return XLError.IncompatibleValue;

            if (rangeValue.TryPickSingleError(ctx, out _) || rangeValue.TryPickScalar(out _, out var range))
                return XLError.NoValueAvailable;

            if (!range.TryPickT0(out var array, out var reference))
            {
                if (reference.Areas.Count > 1)
                    return XLError.NoValueAvailable;

                array = new ReferenceArray(reference.Areas[0], ctx);
            }

            var transposedArray = new TransposedArray(array);
            var foundColumn = approximateSearchFlag
                ? MatchAscending(ctx, lookupValue, transposedArray, ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture))
                : ExactSearch(ctx, lookupValue, transposedArray);
            if (foundColumn == -1)
                return XLError.NoValueAvailable;

            // The search goes before an error in the row number.
            return GetItems(ctx, rowNumber, array, foundColumn, isRowNumber: true);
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

            // A range with rows and columns needs two indexes. An array gives its row.
            if (p.Count == 1 && width > 1 && height > 1 && data.TryPickT0(out _, out _))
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
                    return Select(array, 0, array.Height, colNumber - 1, 1);

                // Return one row at rowNumber
                if (colNumber == 0)
                    return Select(array, rowNumber - 1, 1, 0, array.Width);

                // Return single value
                return array.GetItem(rowNumber - 1, colNumber - 1);
            }

            // A row or a column of the array of a group keeps the rule of a normal formula.
            static AnyValue Select(Array array, int row, int rows, int column, int columns)
            {
                return GroupResultArray.Select(array, new SlicedArray(array, row, rows, column, columns));
            }
        }

        private static AnyValue Indirect(CalcContext ctx, string refText, bool a1)
        {
            if (refText.Length > MaxReferenceTextLength)
                return XLError.IncompatibleValue;

            if (!IsReferenceText(refText))
                return XLError.CellReference;

            refText = WithoutOwnWorkbook(refText, ctx.Workbook);
            if (a1)
                refText = WithoutLeadingZeros(refText);

            return ctx.CalcEngine.EvaluateReferenceText(refText, a1, ctx);
        }

        /// <summary>
        /// Excel accepts only the text of a reference or a name, not each formula with this result. The check also keeps a text
        /// with many nested levels from the parser, because the parser can use the whole stack for it.
        /// </summary>
        private static bool IsReferenceText(ReadOnlySpan<char> text)
        {
            if (text.IsEmpty || text[0] is ' ' or '=')
                return false;

            var isInApostrophes = false;
            var brackets = 0;
            for (var i = 0; i < text.Length; ++i)
            {
                var c = text[i];
                if (c == '\'')
                {
                    // In brackets, the apostrophe is the escape of the next character of a column name.
                    if (brackets > 0)
                        i++;
                    else
                        isInApostrophes = !isInApostrophes;
                }
                else if (isInApostrophes)
                {
                    continue;
                }
                else if (c == '[')
                {
                    brackets++;
                }
                else if (c == ']')
                {
                    brackets--;
                }
                else if (brackets == 0 && c is '(' or '{' or '+' or '-' or '@' or '"' or '\t' or '\r' or '\u00A0')
                {
                    return false;
                }
            }

            var nameEnd = text.IndexOf('!');
            if (isInApostrophes || brackets != 0)
                return false;

            // The name of a sheet in apostrophes can have each character.
            if (text[0] == '\'' || nameEnd < 0)
                return true;

            // The name of a table column can also have an exclamation mark.
            var name = text[..nameEnd];
            if (name.IsEmpty)
                return false;

            if (name[0] == '[')
                name = name[(name.LastIndexOf(']') + 1)..];
            else if (name.Contains('['))
                return true;

            // The name of a sheet can start with a digit here, but it can't have the text of a logical value.
            if (name.IsEmpty || name[0] == '.' || bool.TryParse(name, out _))
                return false;

            if (char.GetUnicodeCategory(name[0]) == UnicodeCategory.CurrencySymbol && !SheetNameText.IsNameCharacter(name[0], true))
                return false;

            foreach (var c in name)
            {
                // A range of sheets has a colon.
                if (c != ':' && !SheetNameText.IsNameCharacter(c, false))
                    return false;
            }

            return true;
        }

        /// <summary>
        /// Remove the name of the workbook, if it is the one of the formula, e.g. in <c>[Book1.xlsx]Sheet1!A1</c>.
        /// </summary>
        private static string WithoutOwnWorkbook(string text, XLWorkbook workbook)
        {
            var start = text.StartsWith('\'') ? 1 : 0;
            var end = text.IndexOf(']');
            if (end < start || text[start] != '[' || !text.AsSpan(end).Contains('!') || workbook.FilePath is not { } path)
                return text;

            // An apostrophe is doubled in a text between apostrophes.
            var name = text[(start + 1)..end];
            if (start == 1)
                name = name.Replace("''", "'");

            var isOwn = name.AsSpan().Equals(Path.GetFileName(path.AsSpan()), StringComparison.OrdinalIgnoreCase);
            return isOwn ? text.Remove(start, end - start + 1) : text;
        }

        /// <summary>
        /// Remove the zeros before the row of a cell. Excel reads <c>A01</c> as <c>A1</c>. A text after the last column or row, e.g.
        /// <c>YTD01</c>, is a name.
        /// </summary>
        private static string WithoutLeadingZeros(string text)
        {
            if (!text.Contains('0'))
                return text;

            // The other texts do not change, because the name of a sheet, a table or a column can also have such a part.
            var match = CellOrRangeText().Match(text);
            if (!match.Success)
                return text;

            var second = match.Groups["second"].Value;
            return match.Groups["sheet"].Value + GetCell(match.Groups["first"].Value) + (second.Length > 0 ? ":" + GetCell(second) : string.Empty);

            static string GetCell(string cell)
            {
                var rowStart = cell.IndexOfAnyInRange('0', '9');
                var withoutZeros = cell[..rowStart] + cell.AsSpan(rowStart).TrimStart('0').ToString();
                return SheetNameText.IsCell(withoutZeros.Replace("$", string.Empty)) ? withoutZeros : cell;
            }
        }

        /// <summary>
        /// A cell or a range of cells, with or without the name of a sheet.
        /// </summary>
        [GeneratedRegex(@"^(?<sheet>(?:(?:'(?:[^']|'')*'|[^'!\[\]]*)!)?[ \n]*)(?<first>\$?[A-Za-z]{1,3}\$?[0-9]+)(?::(?<second>\$?[A-Za-z]{1,3}\$?[0-9]+))?[ \n]*\z", RegexOptions.CultureInvariant)]
        private static partial Regex CellOrRangeText();

        private static AnyValue LookupFunction(CalcContext ctx, ScalarValue lookupValue, AnyValue lookupValues, AnyValue? resultValues)
        {
            if (lookupValue.IsError)
                return lookupValue.ToAnyValue();

            if (Criteria.IsTooLong(lookupValue))
                return XLError.IncompatibleValue;

            // An error value is the result also for an item that the search does not find. An error in a cell is not.
            if (lookupValues.IsError)
                return lookupValues;

            // An empty argument is not a blank cell.
            if (lookupValues.IsBlank)
                return XLError.IncompatibleValue;

            if (resultValues is { IsError: true })
                return resultValues.Value;

            if (resultValues is { IsBlank: true })
                return XLError.IncompatibleValue;

            // Only the lookup value is converted to 0, not the values in the array.
            if (lookupValue.IsBlank)
                lookupValue = 0;

            var lookupArray = lookupValues.TryPickSingleOrMultiValue(out var lookupScalar, out var lookupMulti, ctx)
                ? new ScalarArray(lookupScalar, 1, 1)
                : lookupMulti;

            // A wide array is searched in the first row, otherwise in the first column.
            var searched = lookupArray.Width > lookupArray.Height ? new TransposedArray(lookupArray) : lookupArray;
            var index = MatchAscending(ctx, lookupValue, searched, ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture));
            if (index == -1)
                return XLError.NoValueAvailable;

            // Without a result vector, the result is from the last row or column.
            if (resultValues is null)
                return GetFoundItem(ctx, searched, index, searched.Width - 1);

            if (resultValues.Value.TryPickArea(out var resultArea, out _))
            {
                if (resultArea.RowSpan > 1 && resultArea.ColumnSpan > 1)
                    return XLError.NoValueAvailable;

                // Excel reads a result vector that is shorter than the lookup vector further in its direction. A single
                // cell has the direction of a row.
                var down = resultArea.RowSpan > 1;
                var row = resultArea.FirstAddress.RowNumber + (down ? index : 0);
                var column = resultArea.FirstAddress.ColumnNumber + (down ? 0 : index);
                if (row > XLHelper.MaxRowNumber || column > XLHelper.MaxColumnNumber)
                    return AnyValue.Blank;

                return ctx.GetCellValue(resultArea.Worksheet, row, column).ToAnyValue();
            }

            var resultArray = resultValues.Value.TryPickSingleOrMultiValue(out var resultScalar, out var resultMulti, ctx)
                ? new ScalarArray(resultScalar, 1, 1)
                : resultMulti;
            var resultVector = resultArray.Height == 1 ? new TransposedArray(resultArray) : resultArray;
            if (index >= resultVector.Height)
                return XLError.NoValueAvailable;

            return GetFoundItem(ctx, resultVector, index, 0);
        }

        /// <summary>
        /// Get the item that <c>HLOOKUP</c>, <c>LOOKUP</c> or <c>VLOOKUP</c> found. Unlike for <c>INDEX</c> and <c>XLOOKUP</c>, the result
        /// for a reference is the values of its cells.
        /// </summary>
        private static AnyValue GetFoundItem(CalcContext ctx, Array array, int row, int column)
        {
            var item = array.GetItem(row, column);
            if (!item.TryPickReference(out var reference, out _))
                return item;

            return item.TryPickSingleOrMultiValue(out var single, out _, ctx)
                ? single.ToAnyValue()
                : reference.ToArray(ctx).Match<AnyValue>(static values => values, static error => error);
        }

        private static ScalarValue Match(CalcContext ctx, ScalarValue target, AnyValue lookupArray, int matchType)
        {
            // Only the lookup value is converted to 0, not values in the array
            if (target.IsBlank)
                target = 0;

            if (target.TryPickError(out var error))
                return error;

            if (Criteria.IsTooLong(target))
                return XLError.IncompatibleValue;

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

        private static AnyValue Vlookup(CalcContext ctx, ScalarValue lookupValue, AnyValue rangeValue, AnyValue columnNumber, bool approximateSearchFlag)
        {
            if (lookupValue.IsError)
                return lookupValue.ToAnyValue();

            // Only the lookup value is converted to 0, not values in the range
            if (lookupValue.IsBlank)
                lookupValue = 0;

            if (Criteria.IsTooLong(lookupValue))
                return XLError.IncompatibleValue;

            if (rangeValue.TryPickSingleError(ctx, out _) || rangeValue.TryPickScalar(out _, out var range))
                return XLError.NoValueAvailable;

            if (!range.TryPickT0(out var array, out var reference))
            {
                if (reference.Areas.Count > 1)
                    return XLError.NoValueAvailable;

                array = new ReferenceArray(reference.Areas[0], ctx);
            }

            var foundRow = approximateSearchFlag
                ? MatchAscending(ctx, lookupValue, array, ScalarValueComparer.SortIgnoreCaseWithCulture(ctx.Culture))
                : ExactSearch(ctx, lookupValue, array);
            if (foundRow == -1)
                return XLError.NoValueAvailable;

            // The search goes before an error in the column number.
            return GetItems(ctx, columnNumber, array, foundRow, isRowNumber: false);
        }

        /// <summary>
        /// Get the items of the table for the row number of <c>HLOOKUP</c> or for the column number of <c>VLOOKUP</c>. An array
        /// of numbers has an array of items. If one number has an error, the error is the complete result.
        /// </summary>
        /// <param name="ctx">The context of the calculation.</param>
        /// <param name="numbers">The 1-based numbers.</param>
        /// <param name="table">The table.</param>
        /// <param name="found">The 0-based index of the column that <c>HLOOKUP</c> found, or of the row that <c>VLOOKUP</c> found.</param>
        /// <param name="isRowNumber">Are the numbers rows of the table? If not, they are columns.</param>
        private static AnyValue GetItems(CalcContext ctx, in AnyValue numbers, Array table, int found, bool isRowNumber)
        {
            var count = isRowNumber ? table.Height : table.Width;
            if (numbers.TryPickSingleOrMultiValue(out var number, out var array, ctx))
            {
                if (!GetIndex(ctx, number, count).TryPickT0(out var singleIndex, out var singleError))
                    return singleError;

                return isRowNumber ? GetFoundItem(ctx, table, singleIndex, found) : GetFoundItem(ctx, table, found, singleIndex);
            }

            // A normal formula uses only the first number, also in the argument of a function such as SUM.
            // A text that is not a number is #VALUE!, but such a text in a cell is #REF!.
            if (ctx is { UseImplicitIntersection: true, IsArrayCalculation: false })
            {
                return array[0, 0] is var first && first.IsText && !first.ToNumber(ctx).TryPickT0(out _, out var textError)
                    ? textError
                    : GetItems(ctx, first.ToAnyValue(), table, found, isRowNumber);
            }

            if (array is CheckedArray checkedArray)
            {
                // Each item of the lookup values uses only the first number.
                if (!checkedArray.TryGetError(count, out var firstError))
                {
                    firstError = FindIndexError(ctx, array, count);
                    checkedArray.SaveError(count, firstError);
                }

                return firstError is not null ? firstError.Value : GetItems(ctx, array[0, 0].ToAnyValue(), table, found, isRowNumber);
            }

            // A large range needs no memory for the items if one number has an error.
            if (FindIndexError(ctx, array, count) is { } error)
                return error;

            var items = ctx.AllocateArray<ScalarValue>(array.Height, array.Width);
            for (var row = 0; row < array.Height; ++row)
            {
                for (var column = 0; column < array.Width; ++column)
                {
                    ctx.ThrowIfCancelled();
                    GetIndex(ctx, array[row, column], count).TryPickT0(out var index, out _);
                    items[row, column] = GetItem(index);
                }
            }

            return new ConstArray(items);

            ScalarValue GetItem(int index) => isRowNumber
                ? ReferencesArray.GetValueOrFirstCell(table, index, found, ctx)
                : ReferencesArray.GetValueOrFirstCell(table, found, index, ctx);
        }

        /// <summary>
        /// Get the error of the first number that is not valid, or null.
        /// </summary>
        private static XLError? FindIndexError(CalcContext ctx, Array numbers, int count)
        {
            foreach (var number in numbers)
            {
                ctx.ThrowIfCancelled();
                if (!GetIndex(ctx, number, count).TryPickT0(out _, out var error))
                    return error;
            }

            return null;
        }

        /// <summary>
        /// Get the 0-based index of a row or a column in the table of <c>HLOOKUP</c> or <c>VLOOKUP</c>.
        /// </summary>
        /// <param name="ctx">The context of the calculation.</param>
        /// <param name="value">The 1-based number. An error or a text that is not a number is <c>#REF!</c>.</param>
        /// <param name="count">The number of rows or columns in the table.</param>
        private static OneOf<int, XLError> GetIndex(CalcContext ctx, in ScalarValue value, int count)
        {
            if (!value.ToNumber(ctx).TryPickT0(out var number, out _))
                return XLError.CellReference;

            // A number that is less than each whole number of 32 bits has the same error as a number that is too large.
            var whole = XLMath.ToLowerWholeNumber(number);
            if (whole <= int.MinValue || whole > count)
                return XLError.CellReference;

            return whole >= 1 ? (int)whole - 1 : XLError.IncompatibleValue;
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
