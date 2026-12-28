using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// Gets the text of a formula that Excel shows to the user, e.g. <c>SORT(A1:A9)</c> for <c>_xlfn._xlws.sort(a1:a9)</c>.
/// </summary>
internal sealed partial class DisplayTextVisitor : CollectVisitor<DisplayTextVisitor.Changes>
{
    private const string FuturePrefix = "_xlfn.";
    private const string WorksheetPrefix = "_xlws.";
    private const string SingleFunction = "SINGLE";
    private const string LetFunction = "LET";
    private const string LambdaFunction = "LAMBDA";
    private const string ThisRow = "[#This Row]";
    private static readonly DisplayTextVisitor Instance = new();

    /// <summary>
    /// The result of an operation that binds less than the operator <c>@</c>. The operator needs parentheses before it.
    /// </summary>
    private static readonly object Operation = new();

    /// <summary>
    /// Get the text of a formula without the prefixes of a file. The names of functions, the references, the logical values
    /// and the errors are in upper case.
    /// </summary>
    /// <param name="formula">The formula in A1 form without the equals sign.</param>
    /// <param name="sheet">The sheet of the formula.</param>
    /// <param name="point">The cell of the formula.</param>
    internal static string GetText(string formula, XLWorksheet sheet, Point point)
    {
        formula = FormulaTransformation.RestoreSpillOperator(formula);
        var changes = new Changes(formula, sheet, point);
        try
        {
            FormulaParser<object?, object?, Changes>.CellFormulaA1(formula, changes, Instance);
        }
        catch (ParsingException)
        {
            return formula;
        }

        return TrimmedRange.RestoreOperators(changes.Apply());
    }

    public override object? LogicalNode(Changes context, SymbolRange range, bool value) => context.ToUpper(range);

    public override object? LogicalValue(Changes context, SymbolRange range, bool value) => context.ToUpper(range);

    public override object? ErrorNode(Changes context, SymbolRange range, ReadOnlySpan<char> error)
    {
        // The error can have a sheet, e.g. `Sheet1!#REF!`.
        var start = context.Formula.LastIndexOf('#', range.End - 1);
        if (start > range.Start)
        {
            var sheet = context.Formula[range.Start..(start - 1)].UnescapeSheetName();
            context.ReplaceSheets(range, sheet, sheet);
        }

        return context.ToUpper(new SymbolRange(start, range.End));
    }

    public override object? ErrorValue(Changes context, SymbolRange range, ReadOnlySpan<char> error) => context.ToUpper(range);

    public override object? NumberNode(Changes context, SymbolRange range, double value) => AddNumber(context, range, value);

    public override object? NumberValue(Changes context, SymbolRange range, double value) => AddNumber(context, range, value);

    public override object? Reference(Changes context, SymbolRange range, ReferenceArea reference) => context.ToUpper(range);

    public override object? SheetReference(Changes context, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        context.ReplaceSheets(range, sheet, sheet);
        return context.ToUpperAfterSheet(range);
    }

    public override object? SheetName(Changes context, SymbolRange range, ReadOnlySpan<char> sheet, ReadOnlySpan<char> name)
    {
        context.ReplaceSheets(range, sheet, sheet);
        return null;
    }

    public override object? Function(Changes context, SymbolRange range, ReadOnlySpan<char> sheetName, ReadOnlySpan<char> functionName, IReadOnlyList<object?> args)
    {
        context.ReplaceSheets(range, sheetName, sheetName);
        return null;
    }

    public override object? BangReference(Changes context, SymbolRange range, ReferenceArea reference) => context.ToUpper(range);

    public override object? ExternalSheetReference(Changes context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> sheet, ReferenceArea reference)
    {
        return context.ToUpperAfterSheet(range);
    }

    public override object? ExternalReference3D(Changes context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet, ReferenceArea reference)
    {
        return context.ToUpperAfterSheet(range);
    }

    public override object? Reference3D(Changes context, SymbolRange range, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet, ReferenceArea reference)
    {
        context.ReplaceSheets(range, firstSheet, lastSheet);
        return context.ToUpperAfterSheet(range);
    }

    public override object? Name(Changes context, SymbolRange range, ReadOnlySpan<char> name)
    {
        if (name.StartsWith(FunctionLambda.Prefix, StringComparison.OrdinalIgnoreCase))
            context.Replace(range.Start, name.Length, name[FunctionLambda.Prefix.Length..].ToString().ToUpperInvariant());
        else if (LocalName.HasPrefix(name.ToString()))
            return context.ReplaceLocalName(range.Start, name.ToString(), "{0}");
        else if (LocalName.HasOptionalPrefix(name.ToString()))
            return context.ReplaceLocalName(range.Start, name.ToString(), "[{0}]");

        return null;
    }

    public override object? StructureReference(Changes context, SymbolRange range, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return AddStructuredReference(context, range, 0, area, firstColumn, lastColumn);
    }

    public override object? StructureReference(Changes context, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        return AddStructuredReference(context, range, table.Length, area, firstColumn, lastColumn);
    }

    public override object? ExternalStructureReference(Changes context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> table, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        var workbookLength = context.Formula.IndexOf('!', range.Start) + 1 - range.Start;
        return AddStructuredReference(context, range, workbookLength + table.Length, area, firstColumn, lastColumn);
    }

    /// <summary>
    /// Excel shows <c>@</c> for this row, e.g. <c>T[@a]</c> for <c>T[[#This Row],[a]]</c>. In the table itself, it does not
    /// show the name of the table. A file has <c>T[]</c> for a reference to the full table, and Excel shows <c>T</c>.
    /// </summary>
    private static object? AddStructuredReference(Changes context, SymbolRange range, int tableLength, StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
    {
        var text = context.Formula.AsSpan(range.Start, range.End - range.Start).TrimEnd();
        var table = text[..tableLength];
        var specifier = text[tableLength..];

        var position = range.Start + tableLength;
        if (specifier is "[]" && tableLength > 0)
            context.Replace(position, specifier.Length, string.Empty);

        // Without brackets, or without a text in them, the reference needs the name.
        if (specifier.Length <= "[]".Length)
            return null;

        if (context.IsCellIn(table))
            context.Replace(range.Start, tableLength, string.Empty);

        if (area != StructuredReferenceArea.ThisRow)
        {
            if (specifier.Contains('@'))
            {
                // The formula has T[[@a]] for the single column @a, but a user writes T['@a].
                var isSingleColumn = specifier.StartsWith("[[@") && !specifier.Contains("],[", StringComparison.Ordinal) && !specifier.Contains("]:[", StringComparison.Ordinal);
                context.Replace(position, specifier.Length, Quote(isSingleColumn ? specifier[1..^1] : specifier));
            }

            return null;
        }

        if (firstColumn.IsEmpty)
        {
            context.Replace(position, specifier.Length, "[@]");
            return null;
        }

        // Excel writes the brackets of each column, but the grammar accepts a column without them, e.g. `T[[#This Row],a:b]`.
        var thisRow = specifier.IndexOf(ThisRow, StringComparison.Ordinal);
        var columns = specifier[(thisRow + ThisRow.Length)..^1].Trim(" ,");
        if (!ColumnsInBrackets().IsMatch(columns))
        {
            columns = firstColumn.SequenceEqual(lastColumn)
                ? $"[{Escape(firstColumn)}]"
                : $"[{Escape(firstColumn)}]:[{Escape(lastColumn)}]";
        }

        if (columns.Contains('@'))
            columns = Quote(columns);

        var name = columns[1..^1];
        context.Replace(position, specifier.Length, IsSimpleName(name) ? $"[@{name}]" : $"[@{columns}]");
        return null;

        static string Escape(ReadOnlySpan<char> column)
        {
            return column.ToString().Replace("'", "''").Replace("[", "'[").Replace("]", "']").Replace("#", "'#");
        }

        // A user writes an apostrophe before @ in the name of a column.
        static string Quote(ReadOnlySpan<char> columns) => columns.ToString().Replace("@", "'@", StringComparison.Ordinal);

        static bool IsSimpleName(ReadOnlySpan<char> column)
        {
            // A name with another character needs its own brackets.
            foreach (var character in column)
            {
                if (!char.IsLetterOrDigit(character))
                    return false;
            }

            return true;
        }
    }

    /// <summary>
    /// A column or a range of columns, e.g. <c>[a]:[b]</c>. An apostrophe escapes the next character of a name.
    /// </summary>
    [GeneratedRegex(@"^\[([^\[\]#']|'.)+\](:\[([^\[\]#']|'.)+\])?\z", RegexOptions.Singleline | RegexOptions.ExplicitCapture)]
    private static partial Regex ColumnsInBrackets();

    public override object? Function(Changes context, SymbolRange range, ReadOnlySpan<char> functionName, IReadOnlyList<object?> arguments)
    {
        var isFuture = functionName.StartsWith(FuturePrefix, StringComparison.OrdinalIgnoreCase);
        var name = (isFuture ? functionName[FuturePrefix.Length..] : functionName).ToString();
        if (isFuture && name.StartsWith(WorksheetPrefix, StringComparison.OrdinalIgnoreCase))
            name = name[WorksheetPrefix.Length..];

        if (LocalName.HasPrefix(name))
        {
            context.ReplaceLocalName(range.Start, name, "{0}");
        }
        else if (isFuture && arguments.Count == 1 && name.Equals(SingleFunction, StringComparison.OrdinalIgnoreCase))
        {
            // A file has the function for the operator, e.g. _xlfn.SINGLE(A1:A3) for @A1:A3.
            var end = context.Formula.LastIndexOf(')', range.End - 1);
            var start = context.Formula.IndexOf('(', range.Start);
            var single = new SingleCall(range.Start, start + 1 - range.Start, end, arguments[0] == Operation ? "(" : string.Empty);
            context.Replace(single.Start, single.Length, "@" + single.OpenParenthesis);
            context.Replace(single.End, 1, single.CloseParenthesis);
            return single;
        }
        else if (isFuture || FunctionNames.IsFunction(name))
        {
            context.Replace(range.Start, functionName.Length, name.ToUpperInvariant());

            // LET has a value after each name.
            if (name.Equals(LetFunction, StringComparison.OrdinalIgnoreCase))
                context.UseDefinedNames(arguments, hasValues: true, range.End);
            else if (name.Equals(LambdaFunction, StringComparison.OrdinalIgnoreCase))
                context.UseDefinedNames(arguments, hasValues: false, range.End);
        }

        return null;
    }

    public override object? CellFunction(Changes context, SymbolRange range, RowCol cell, IReadOnlyList<object?> arguments)
    {
        // The parser reads the name of a function as a cell, if a cell can have this name, e.g. `LOG10`.
        var length = context.Formula.IndexOf('(', range.Start) - range.Start;
        var name = context.Formula.Substring(range.Start, length);
        if (FunctionNames.IsFunction(name.Trim()))
            context.Replace(range.Start, length, name.ToUpperInvariant());

        return null;
    }

    public override object? BinaryNode(Changes context, SymbolRange range, BinaryOperation operation, object? leftNode, object? rightNode)
    {
        if (operation is not (BinaryOperation.Range or BinaryOperation.Intersection))
            return Operation;

        AddParentheses(context, leftNode);
        AddParentheses(context, rightNode);
        return null;
    }

    public override object? Unary(Changes context, SymbolRange range, UnaryOperation operation, object? node)
    {
        if (operation != UnaryOperation.SpillRange)
            return Operation;

        AddParentheses(context, node);
        return null;
    }

    /// <summary>
    /// The operators <c>:</c>, <c>#</c> and the space bind more than <c>@</c>. So <c>_xlfn.SINGLE(A1):A3</c> is
    /// <c>(@A1):A3</c>, because <c>@A1:A3</c> is a different formula.
    /// </summary>
    private static void AddParentheses(Changes context, object? operand)
    {
        if (operand is not SingleCall single)
            return;

        context.Replace(single.Start, single.Length, "(@" + single.OpenParenthesis);
        context.Replace(single.End, 1, single.CloseParenthesis + ")");
    }

    /// <summary>
    /// Excel stores the value of a number and not its text. The numbers with an exponent in the result keep their text.
    /// </summary>
    private static object? AddNumber(Changes context, SymbolRange range, double value)
    {
        var text = value.ToString("G15", CultureInfo.InvariantCulture);
        if (!text.Contains('E'))
            context.ReplaceTrimmed(range, text);

        return null;
    }

    /// <summary>
    /// A call of the function for the operator <c>@</c>.
    /// </summary>
    /// <param name="Start">The position of the function name.</param>
    /// <param name="Length">The length of the function name with the opening parenthesis.</param>
    /// <param name="End">The position of the closing parenthesis.</param>
    /// <param name="OpenParenthesis">The opening parenthesis of the argument, or an empty text if the argument needs no parentheses.</param>
    private sealed record SingleCall(int Start, int Length, int End, string OpenParenthesis)
    {
        internal string CloseParenthesis => OpenParenthesis.Length == 0 ? string.Empty : ")";
    }

    /// <summary>
    /// A name of <c>LET</c> or a parameter of <c>LAMBDA</c> in the formula.
    /// </summary>
    /// <param name="Start">The position of the name.</param>
    /// <param name="Length">The length of the name with the prefix.</param>
    /// <param name="Name">The name without the prefix.</param>
    internal sealed record LocalNameUse(int Start, int Length, string Name);

    /// <summary>
    /// The texts that replace parts of a formula.
    /// </summary>
    internal sealed class Changes(string formula, XLWorksheet sheet, Point point)
    {
        private readonly SortedDictionary<int, (int Length, string Text)> _changes = [];

        /// <summary>
        /// The names that have no definition in the visited functions.
        /// </summary>
        private readonly List<LocalNameUse> _localNames = [];

        internal string Formula { get; } = formula;

        /// <summary>
        /// Is the cell of the formula in the table with this name?
        /// </summary>
        internal bool IsCellIn(ReadOnlySpan<char> tableName)
        {
            return !tableName.IsEmpty && sheet.Tables.TryGetTable(tableName.ToString(), out var table) &&
                   table.RangeAddress.IsValid && table.Area.Contains(point);
        }

        internal void Replace(int start, int length, string text) => _changes[start] = (length, text);

        /// <summary>
        /// Replace a part of the formula, but keep the spaces after it.
        /// </summary>
        internal void ReplaceTrimmed(SymbolRange range, string text)
        {
            Replace(range.Start, Formula.AsSpan(range.Start, range.End - range.Start).TrimEnd().Length, text);
        }

        /// <summary>
        /// Excel shows the names of the sheets as the workbook has them. It shows apostrophes only if a name needs them.
        /// </summary>
        internal void ReplaceSheets(SymbolRange range, ReadOnlySpan<char> first, ReadOnlySpan<char> last)
        {
            var worksheets = sheet.Workbook.WorksheetsInternal;
            if (!worksheets.TryGetWorksheet(first.ToString(), out var firstSheet) || !worksheets.TryGetWorksheet(last.ToString(), out var lastSheet))
                return;

            var isQuoted = NameUtils.ShouldQuote(firstSheet.Name) || NameUtils.ShouldQuote(lastSheet.Name);
            var names = first == last ? firstSheet.Name : $"{firstSheet.Name}:{lastSheet.Name}";
            Replace(range.Start, GetSheetEnd(range.Start) - range.Start, isQuoted ? names.AlwaysEscapeSheetName() : names);
        }

        /// <summary>
        /// Get the position after the names of the sheets. A name in apostrophes has two apostrophes for one in the name.
        /// </summary>
        private int GetSheetEnd(int start)
        {
            if (Formula[start] != '\'')
                return Formula.IndexOf('!', start);

            var end = Formula.IndexOf('\'', start + 1) + 1;
            while (Formula[end] == '\'')
                end = Formula.IndexOf('\'', end + 1) + 1;

            return end;
        }

        internal LocalNameUse ReplaceLocalName(int start, string name, string format)
        {
            var localName = new LocalNameUse(start, name.Length, LocalName.RemovePrefix(name));
            _localNames.Add(localName);
            Replace(start, name.Length, string.Format(CultureInfo.InvariantCulture, format, localName.Name));
            return localName;
        }

        /// <summary>
        /// Excel shows a name in the case of its definition, e.g. <c>LET(Xy,1,Xy+1)</c> for <c>LET(Xy,1,xY+1)</c>.
        /// </summary>
        /// <param name="arguments">The arguments of the function that defines the names. The last one is the calculation.</param>
        /// <param name="hasValues">Is a value after each name? The names in this value do not refer to the new name.</param>
        /// <param name="end">The end of the function.</param>
        internal void UseDefinedNames(IReadOnlyList<object?> arguments, bool hasValues, int end)
        {
            var step = hasValues ? 2 : 1;
            for (var i = 0; i < arguments.Count - 1; i += step)
            {
                if (arguments[i] is not LocalNameUse definition)
                    continue;

                var definitionEnd = definition.Start + definition.Length;
                var valueEnd = hasValues ? GetArgumentEnd(Formula.IndexOf(',', definitionEnd) + 1) : definitionEnd;

                // The visitor visits an inner function first, so its names are no longer in the list.
                _localNames.RemoveAll(use =>
                {
                    if (use != definition && (use.Start < valueEnd || use.Start >= end))
                        return false;

                    if (!XLHelper.NameComparer.Equals(use.Name, definition.Name))
                        return false;

                    if (use != definition)
                        Replace(use.Start, use.Length, definition.Name);

                    return true;
                });
            }
        }

        /// <summary>
        /// Get the position of the comma after an argument.
        /// </summary>
        private int GetArgumentEnd(int start)
        {
            var depth = 0;
            var brackets = 0;
            for (var i = start; i < Formula.Length; ++i)
            {
                switch (Formula[i])
                {
                    case '[':
                        ++brackets;
                        break;

                    case ']':
                        --brackets;
                        break;

                    // An apostrophe is before a special character in the name of a column.
                    case '\'' when brackets > 0:
                        ++i;
                        break;

                    // The other characters have no meaning in the name of a column.
                    case var _ when brackets > 0:
                        break;

                    case ',' when depth == 0:
                        return i;

                    case '(' or '{':
                        ++depth;
                        break;

                    case ')' or '}':
                        --depth;
                        break;

                    // The visitor visits only a valid formula, so each text and each sheet name has its end.
                    case '"' or '\'':
                        i = Formula.IndexOf(Formula[i], i + 1);
                        break;
                }
            }

            return Formula.Length;
        }

        internal object? ToUpper(SymbolRange range)
        {
            Replace(range.Start, range.End - range.Start, Formula[range.Start..range.End].ToUpperInvariant());
            return null;
        }

        internal object? ToUpperAfterSheet(SymbolRange range)
        {
            var start = Formula.LastIndexOf('!', range.End - 1, range.End - range.Start) + 1;
            Replace(start, range.End - start, Formula[start..range.End].ToUpperInvariant());
            return null;
        }

        internal string Apply()
        {
            var result = new StringBuilder(Formula.Length);
            var copied = 0;
            foreach (var (start, (length, text)) in _changes)
            {
                result.Append(Formula, copied, start - copied).Append(text);
                copied = start + length;
            }

            return result.Append(Formula, copied, Formula.Length - copied).ToString();
        }
    }
}
