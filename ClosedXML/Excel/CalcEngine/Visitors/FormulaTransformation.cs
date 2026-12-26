using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine.Visitors;

internal static partial class FormulaTransformation
{
    private const string AnchorArray = "_xlfn.ANCHORARRAY(";

    private static readonly Lazy<PrefixTree> FutureFunctionSet = new(() => PrefixTree.Build(XLConstants.FutureFunctionMap.Value.Keys));

    private static readonly OperatorVisitor ReplaceOperators = new();

    /// <summary>
    /// Add necessary prefixes to a user-supplied future functions without a prefix (e.g.
    /// <c>acot(A5)/2</c> to <c>_xlfn.ACOT(A5)/2</c>).
    /// </summary>
    internal static string FixFutureFunctions(string formula, string sheetName, Point origin)
    {
        formula = TrimmedRange.ReplaceOperators(formula);

        // A preliminary check that formula might contain future function. There are two reasons to do this first:
        // * Although parsing is relatively cheap, it's not free. Checking for string is far cheaper.
        // * Risk management, parser might fail for some formulas and limit fallout in such case.
        if (!formula.Contains('(') || !MightContainFutureFunction(formula.AsSpan()))
            return formula;

        try
        {
            var prefixedFormula = LocalNameVisitor.AddPrefixes(formula);
            var renameVisitor = new RenameFunctionsVisitor(XLConstants.FutureFunctionMap);
            var renamedFormula = FormulaConverter.ModifyA1(prefixedFormula, sheetName, origin.Row, origin.Column, renameVisitor);

            // The converter also changes the text of a reference, e.g. 'Sheet1'!A1 to Sheet1!A1. The name of a sheet can
            // look like a future function. So a formula without a future function keeps its text.
            return renameVisitor.HasRenamed ? renamedFormula : prefixedFormula;
        }
        catch (Exception ex) when (ex is ParsingException or ExpressionParseException)
        {
            // The method does not parse a formula without a future function. Thus it also keeps
            // an unparsable formula with a future function.
            return formula;
        }
    }

    /// <summary>
    /// Add the prefix to the names of <c>LET</c> and <c>LAMBDA</c> in a formula that the user evaluates without a cell.
    /// </summary>
    internal static string FixLocalNames(string formula)
    {
        formula = TrimmedRange.ReplaceOperators(formula);
        try
        {
            // The parser doesn't accept the equals sign, but the evaluation does.
            return formula.StartsWith('=')
                ? "=" + LocalNameVisitor.AddPrefixes(formula[1..])
                : LocalNameVisitor.AddPrefixes(formula);
        }
        catch (Exception ex) when (ex is ParsingException or ExpressionParseException)
        {
            // The evaluation throws the exception for the text of the user.
            return formula;
        }
    }

    /// <summary>
    /// Replace the operators <c>#</c> and <c>@</c> with their functions (e.g. <c>SUM(D1#)</c> with
    /// <c>SUM(_xlfn.ANCHORARRAY(D1))</c>). A formula in a file can't have the operators.
    /// </summary>
    /// <param name="formula">The formula in A1 form.</param>
    internal static string ReplaceDynamicArrayOperators(string formula)
    {
        // Most formulas don't have the operators, so don't parse them.
        if (!MightContainOperator(formula))
            return formula;

        try
        {
            // A formula of a data validation can start with the equals sign.
            // The visitor doesn't change a reference, so the sheet and the cell of the formula don't matter.
            return formula.StartsWith('=')
                ? "=" + FormulaConverter.ModifyA1(formula[1..], string.Empty, 1, 1, ReplaceOperators)
                : FormulaConverter.ModifyA1(formula, string.Empty, 1, 1, ReplaceOperators);
        }
        catch (ParsingException)
        {
            // The text is not a formula, e.g. a text in a data validation.
            return formula;
        }
    }

    /// <summary>
    /// Replace the function of the spill range operator with the operator (e.g. <c>SUM(_xlfn.ANCHORARRAY(D1))</c>
    /// with <c>SUM(D1#)</c>) in a formula from a file. A user writes the operator and not the function.
    /// </summary>
    internal static string RestoreSpillOperator(string formula)
    {
        if (!formula.Contains(AnchorArray, StringComparison.OrdinalIgnoreCase))
            return formula;

        var restored = RestoreOperator(formula);

        // The operator doesn't accept each argument of the function, e.g. a number.
        return IsParsable(restored) ? restored : formula;

        static bool IsParsable(string text)
        {
            try
            {
                FormulaConverter.ModifyA1(text, string.Empty, 1, 1, ReplaceOperators);
                return true;
            }
            catch (ParsingException)
            {
                return false;
            }
        }
    }

    /// <summary>
    /// Replace each function that has a cell or a name as its argument. The method goes through the text one time and
    /// skips each text and each quoted sheet name.
    /// </summary>
    private static string RestoreOperator(string formula)
    {
        var restored = new StringBuilder(formula.Length);
        var copied = 0;
        var brackets = 0;
        var i = 0;
        while (i < formula.Length)
        {
            var c = formula[i];
            if (c == '"' || (c == '\'' && brackets == 0))
            {
                // Two quotes in a text or a name are one quote. The loop reads them as the end and a new start.
                var end = formula.IndexOf(c, i + 1);
                i = end < 0 ? formula.Length : end + 1;
                continue;
            }

            // In brackets, an apostrophe is before a special character of a column name, e.g. Table['[].
            if (c == '\'')
            {
                i += 2;
                continue;
            }

            if (c == '[')
                brackets++;
            else if (c == ']' && brackets > 0)
                brackets--;

            var isFunction = c == '_' && brackets == 0 && (i == 0 || !IsNameCharacter(formula[i - 1])) &&
                             string.Compare(formula, i, AnchorArray, 0, AnchorArray.Length, StringComparison.OrdinalIgnoreCase) == 0;
            if (!isFunction)
            {
                i++;
                continue;
            }

            var argumentStart = i + AnchorArray.Length;
            var argument = AnchorArgumentRegex().Match(formula, argumentStart);
            if (!argument.Success)
            {
                i = argumentStart;
                continue;
            }

            // The match ends with the parenthesis of the function.
            restored.Append(formula, copied, i - copied).Append(argument.ValueSpan[..^1]).Append('#');
            i = argumentStart + argument.Length;
            copied = i;
        }

        return restored.Append(formula, copied, formula.Length - copied).ToString();

        static bool IsNameCharacter(char c) => char.IsLetterOrDigit(c) || c is '_' or '.';
    }

    /// <summary>
    /// Matches a cell or a name, e.g. <c>'Sheet 1'!A1</c>, with the end of the function.
    /// </summary>
    [GeneratedRegex(@"\G(?:(?:'(?>(?:[^']|'')+)'|[\w.\[\]]+)!)?[\w.$?\\]+\)", RegexOptions.CultureInvariant)]
    private static partial Regex AnchorArgumentRegex();

    private static bool MightContainFutureFunction(ReadOnlySpan<char> formula)
    {
        for (var i = 0; i < formula.Length; ++i)
        {
            if (FutureFunctionSet.Value.IsPrefixOf(formula[i..]))
                return true;
        }

        return false;
    }

    /// <summary>
    /// The operator is after its operand, e.g. <c>D1#</c>. An error and a part of a structured reference have a
    /// different character before the <c>#</c>, e.g. <c>#REF!</c> or <c>Table[#Data]</c>.
    /// </summary>
    private static bool MightContainOperator(ReadOnlySpan<char> formula)
    {
        if (formula.StartsWith("@"))
            return true;

        for (var i = 1; i < formula.Length; ++i)
        {
            // A structured reference has the character after a bracket, e.g. [@Name].
            if (formula[i] == '@' && formula[i - 1] != '[')
                return true;

            if (formula[i] == '#' && (char.IsLetterOrDigit(formula[i - 1]) || formula[i - 1] is ')' or ']' or '_' or '.' or '?' or '\\'))
                return true;
        }

        return false;
    }

    /// <summary>
    /// Replaces the operators of dynamic arrays with the functions that a file has for them.
    /// </summary>
    private sealed class OperatorVisitor : ColumnKeepingVisitor
    {
        public override TransformedSymbol Unary(ModContext ctx, SymbolRange range, UnaryOperation operation, TransformedSymbol arg)
        {
            var function = operation switch
            {
                UnaryOperation.SpillRange => "_xlfn.ANCHORARRAY",
                UnaryOperation.ImplicitIntersection => "_xlfn.SINGLE",
                _ => null
            };
            if (function is null)
                return base.Unary(ctx, range, operation, arg);

            return ReplaceUnary(ctx, range, $"{function}({arg.AsSpan().TrimEnd()})");
        }
    }

    /// <summary>
    /// Replace a unary operator and its operand with a text. The range can include the spaces after the operator. The
    /// method keeps them, because a space can be the intersection operator.
    /// </summary>
    internal static TransformedSymbol ReplaceUnary(ModContext ctx, SymbolRange range, string replacement)
    {
        var text = ctx.Formula.AsSpan(range.Start, range.End - range.Start);
        var spaces = text[text.TrimEnd().Length..];
        return TransformedSymbol.ToText(ctx.Formula, range, $"{replacement}{spaces}");
    }

    /// <summary>
    /// All functions must have chars in the <c>.</c>-<c>_</c> range (trie range).
    /// </summary>
    private readonly record struct PrefixTree
    {
        private const char LowestChar = '.';
        private const char HighestChar = '_';

        /// <summary>
        /// Indicates the node represents a full prefix. Leaves are always ends and middle nodes
        /// sometimes (e.g. AB and ABC).
        /// </summary>
        private bool IsEnd { get; init; }

        /// <summary>
        /// Something transitions to this tree.
        /// </summary>
        [MemberNotNullWhen(false, nameof(Transitions))]
        private bool IsLeaf => Transitions is null;

        /// <summary>
        /// Index is a character minus <see cref="LowestChar"/>. The possible range of characters
        /// is from <see cref="LowestChar"/> to <see cref="HighestChar"/>.
        /// </summary>
        private PrefixTree[]? Transitions { get; init; }

        public static PrefixTree Build(IEnumerable<string> names)
        {
            var root = new PrefixTree { Transitions = new PrefixTree[HighestChar - LowestChar + 1] };
            foreach (var name in names)
                root.Insert(name.AsSpan());

            return root;
        }

        public bool IsPrefixOf(ReadOnlySpan<char> text)
        {
            var current = this;
            foreach (var c in text)
            {
                if (current.IsEnd)
                    return true;

                if (current.Transitions is null)
                    return false;

                var upperChar = char.ToUpperInvariant(c);
                if (upperChar is < LowestChar or > HighestChar)
                    return false;

                current = current.Transitions[upperChar - LowestChar];
            }

            return current.IsEnd;
        }

        private void Insert(ReadOnlySpan<char> functionName)
        {
            // Prev is necessary to update previous list due to immutability
            Debug.Assert(functionName.Length > 0);
            var prevTransitions = System.Array.Empty<PrefixTree>();
            var prevIndex = -1;
            var curNode = this;
            foreach (var c in functionName)
            {
                // All future function names are uppercase and in range, no need to transform.
                var transitionIndex = c - LowestChar;
                if (curNode.IsLeaf)
                {
                    // Current node is a leaf and thus has no transitions. Add them (kind of complicated thanks to readonly struct).
                    var currentTransitions = new PrefixTree[HighestChar - LowestChar + 1];
                    prevTransitions[prevIndex] = prevTransitions[prevIndex] with { Transitions = currentTransitions };
                    prevTransitions = currentTransitions;

                    // Move along the to a new node
                    curNode = currentTransitions[transitionIndex];
                }
                else
                {
                    prevTransitions = curNode.Transitions;
                    curNode = curNode.Transitions[transitionIndex];
                }

                prevIndex = transitionIndex;
            }

            prevTransitions[prevIndex] = prevTransitions[prevIndex] with { IsEnd = true };
        }
    }
}
