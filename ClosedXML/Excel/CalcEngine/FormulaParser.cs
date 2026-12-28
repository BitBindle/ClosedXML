using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.CompilerServices;
using ClosedXML.Extensions;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine
{
    internal class FormulaParser
    {
        private readonly AstFactory _nodeFactoryA1;
        private readonly AstFactory _nodeFactoryR1C1;
        private readonly AstFactory _nodeFactoryName;
        private readonly AstFactory? _uncheckedFactoryA1;
        private readonly AstFactory? _uncheckedFactoryR1C1;

        /// <param name="functionRegistry">The functions that formulas can call.</param>
        /// <param name="wrongArgumentCountAsErrorValue">
        /// <c>true</c> - a formula with a wrong number of arguments for a function is <c>#VALUE!</c>.
        /// <c>false</c> - the parse of such a formula throws an <see cref="ExpressionParseException"/>.
        /// </param>
        public FormulaParser(FunctionRegistry functionRegistry, bool wrongArgumentCountAsErrorValue = false)
        {
            var argumentCount = wrongArgumentCountAsErrorValue ? ArgumentCount.Signal : ArgumentCount.Throw;
            _nodeFactoryA1 = new AstFactory(functionRegistry, true, argumentCount);
            _nodeFactoryR1C1 = new AstFactory(functionRegistry, false, argumentCount);
            _nodeFactoryName = new AstFactory(functionRegistry, true, argumentCount) { IsNameFormula = true };
            if (wrongArgumentCountAsErrorValue)
            {
                _uncheckedFactoryA1 = new AstFactory(functionRegistry, true, ArgumentCount.Ignore);
                _uncheckedFactoryR1C1 = new AstFactory(functionRegistry, false, ArgumentCount.Ignore);
            }
        }

        /// <summary>
        /// Parse a formula into an abstract syntax tree.
        /// </summary>
        /// <param name="formula">The text of the formula.</param>
        /// <param name="isA1">Has the formula references in A1 style? If not, they are in R1C1 style.</param>
        /// <param name="isValid">
        /// Did the parser already accept the formula? Then a new parse fails only if the stack of the thread has no space.
        /// </param>
        /// <param name="isNameFormula">
        /// Is it the formula of a defined name? Then the relative references belong to the cell <c>A1</c>. In the tree, they are
        /// relative to the cell that uses the name.
        /// </param>
        public Formula GetAst(string formula, bool isA1, bool isValid = false, bool isNameFormula = false)
        {
            // Equality sign at the beginning of formula is only visualization in the GUI, real formulas don't have it.
            if (formula.Length > 0 && formula[0] == '=')
                formula = formula.Substring(1);

            try
            {
                return new Formula(formula, Parse(formula, isA1, isNameFormula ? _nodeFactoryName : isA1 ? _nodeFactoryA1 : _nodeFactoryR1C1));
            }
            catch (ParsingException ex)
            {
                throw new ExpressionParseException(ex.Message) { IsTooDeep = isValid };
            }
            catch (WrongArgumentCountException)
            {
                // The factory stops at the first wrong call. Parse the rest of the formula too, so that
                // a syntax error after the call is still a parse error.
                try
                {
                    Parse(formula, isA1, isA1 ? _uncheckedFactoryA1! : _uncheckedFactoryR1C1!);
                }
                catch (ParsingException ex)
                {
                    throw new ExpressionParseException(ex.Message);
                }

                // The whole formula is the error, so IFERROR in the formula doesn't hide it.
                return new Formula(formula, new ScalarNode(XLError.IncompatibleValue));
            }
        }

        /// <summary>
        /// Throw a parse error if the stack of the thread has no space for one more level of the formula.
        /// The visitors of the AST recurse for each nested node. The parser can accept a formula that
        /// is still too deep for them, and a stack overflow stops the process.
        /// </summary>
        internal static void EnsureSufficientStack()
        {
            if (!RuntimeHelpers.TryEnsureSufficientExecutionStack())
                throw new ExpressionParseException("The formula has too many nesting levels.") { IsTooDeep = true };
        }

        private static ValueNode Parse(string formula, bool isA1, AstFactory factory)
        {
            return isA1
                ? FormulaParser<ScalarValue, ValueNode, string>.CellFormulaA1(formula, formula, factory)
                : FormulaParser<ScalarValue, ValueNode, string>.CellFormulaR1C1(formula, formula, factory);
        }

        /// <summary>
        /// What the factory does with a call of a known function with a wrong number of arguments.
        /// </summary>
        private enum ArgumentCount
        {
            /// <summary>Throw an <see cref="ExpressionParseException"/>.</summary>
            Throw,

            /// <summary>Throw a <see cref="WrongArgumentCountException"/>.</summary>
            Signal,

            /// <summary>Create the function node.</summary>
            Ignore,
        }

        /// <summary>
        /// The factory throws this exception for a wrong number of arguments, when the formula is
        /// <c>#VALUE!</c> instead of a parse error.
        /// </summary>
        private sealed class WrongArgumentCountException : Exception
        {
        }

        /// <summary>
        /// Factory to create abstract syntax tree for a formula in A1 notation.
        /// </summary>
        private sealed class AstFactory : IAstFactory<ScalarValue, ValueNode, string>
        {
            /// <summary>
            /// A prefix for so-called future functions. Excel can add functions, but to avoid name collisions,
            /// it prefixes names of function with this prefix. The prefix is omitted from GUI.
            /// </summary>
            /// <example>
            /// If you write <c>CONCAT(A1,B1)</c> in Excel 2021 (not present in Excel 2013), it is saved to the
            /// worksheet file as <c>_xlfn.CONCAT(A1,B1)</c>, but the Excel GUI will show only <c>CONCAT(A1,B1)</c>,
            /// without the <c>_xlfn</c>.
            /// </example>
            private const string DefaultFunctionNameSpace = "_xlfn";

            /// <summary>
            /// A second prefix of a future function that only a cell formula can use, e.g. <c>_xlfn._xlws.SORT(A1:A3)</c>.
            /// </summary>
            private const string WorksheetFunctionNameSpace = "_xlws";

            private readonly FunctionRegistry _functionRegistry;
            private readonly bool _isA1;
            private readonly ArgumentCount _argumentCount;

            internal AstFactory(FunctionRegistry functionRegistry, bool isA1, ArgumentCount argumentCount)
            {
                _functionRegistry = functionRegistry;
                _isA1 = isA1;
                _argumentCount = argumentCount;
            }

            /// <summary>
            /// Does the factory create the nodes for the formula of a defined name?
            /// </summary>
            internal bool IsNameFormula { get; init; }

            public ScalarValue LogicalValue(string context, SymbolRange range, bool logical) => logical;

            public ScalarValue NumberValue(string context, SymbolRange range, double number) => LimitDigits(context.AsSpan(range.Start, range.End - range.Start), number);

            public ScalarValue TextValue(string context, SymbolRange range, ReadOnlySpan<char> text) => text.ToString();

            public ScalarValue ErrorValue(string context, SymbolRange range, ReadOnlySpan<char> errorText)
            {
                return GetErrorValue(errorText);
            }

            public ValueNode ArrayNode(string context, SymbolRange range, int rows, int columns,
                IReadOnlyList<ScalarValue> elements)
            {
                var array = new LiteralArray(rows, columns, elements);
                return new ArrayNode(array);
            }

            public ValueNode BlankNode(string context, SymbolRange range)
            {
                return new ScalarNode(ScalarValue.Blank);
            }

            public ValueNode LogicalNode(string context, SymbolRange range, bool logical)
            {
                return new ScalarNode(logical);
            }

            public ValueNode ErrorNode(string context, SymbolRange range, ReadOnlySpan<char> errorText)
            {
                var error = GetErrorValue(errorText);
                return new ScalarNode(error);
            }

            public ValueNode NumberNode(string context, SymbolRange range, double number)
            {
                return new ScalarNode(LimitDigits(context.AsSpan(range.Start, range.End - range.Start), number));
            }

            public ValueNode TextNode(string context, SymbolRange range, ReadOnlySpan<char> text)
            {
                return new ScalarNode(text.ToString());
            }

            public ValueNode Reference(string context, SymbolRange range, ReferenceArea area)
            {
                return CreateReference(null, area);
            }

            private ReferenceNode CreateReference(PrefixNode? prefix, ReferenceArea area)
            {
                var isRelative = IsNameFormula && area.HasRelativePosition();
                return new ReferenceNode(prefix, isRelative ? area.ToR1C1(new Point(1, 1)) : area, _isA1 && !isRelative);
            }

            public ValueNode SheetReference(string context, SymbolRange range, ReadOnlySpan<char> sheet, ReferenceArea area)
            {
                var prefixNode = new PrefixNode(null, sheet.ToString(), null, null);
                return CreateReference(prefixNode, area);
            }

            public ValueNode BangReference(string context, SymbolRange range, ReferenceArea reference)
            {
                return new NotSupportedNode("Bang reference");
            }

            public ValueNode Reference3D(string context, SymbolRange range, ReadOnlySpan<char> firstSheet, ReadOnlySpan<char> lastSheet,
                ReferenceArea area)
            {
                var prefixNode = new PrefixNode(null, null, firstSheet.ToString(), lastSheet.ToString());
                return CreateReference(prefixNode, area);
            }

            public ValueNode ExternalSheetReference(string context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> sheet,
                ReferenceArea area)
            {
                var fileNode = new FileNode(workbookIndex);
                var prefixNode = new PrefixNode(fileNode, sheet.ToString(), null, null);
                return CreateReference(prefixNode, area);
            }

            public ValueNode ExternalReference3D(string context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> firstSheet,
                ReadOnlySpan<char> lastSheet, ReferenceArea area)
            {
                var fileNode = new FileNode(workbookIndex);
                var prefixNode = new PrefixNode(fileNode, null, firstSheet.ToString(), lastSheet.ToString());
                return CreateReference(prefixNode, area);
            }

            public ValueNode Function(string context, SymbolRange range, ReadOnlySpan<char> name,
                IReadOnlyList<ValueNode> args)
            {
                var functionName = name.ToString();
                return GetFunctionNode(null, functionName, args);
            }

            public ValueNode Function(string context, SymbolRange range, ReadOnlySpan<char> sheetName, ReadOnlySpan<char> name,
                IReadOnlyList<ValueNode> args)
            {
                var prefixNode = new PrefixNode(null, sheetName.ToString(), null, null);
                return GetFunctionNode(prefixNode, name.ToString(), args);
            }

            public ValueNode ExternalFunction(string context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> sheet,
                ReadOnlySpan<char> name, IReadOnlyList<ValueNode> args)
            {
                var prefixNode = new PrefixNode(new FileNode(workbookIndex), sheet.ToString(), null, null);
                return GetFunctionNode(prefixNode, name.ToString(), args);
            }

            public ValueNode ExternalFunction(string context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> name,
                IReadOnlyList<ValueNode> args)
            {
                var prefixNode = new PrefixNode(new FileNode(workbookIndex), null, null, null);
                return GetFunctionNode(prefixNode, name.ToString(), args);
            }

            public ValueNode LambdaCall(string context, SymbolRange range, ValueNode function, IReadOnlyList<ValueNode> arguments)
            {
                return new LambdaCallNode(function, arguments);
            }

            public ValueNode CellFunction(string context, SymbolRange range, RowCol cell,
                IReadOnlyList<ValueNode> args)
            {
                // Grammar technically allows to evaluate a function from a different cell. The intended
                // usage is likely for lambda functions. Excel (as of 2022) doesn't do that, so use preference
                // as LOG10. Parser doesn't know about names of functions, so names such as LOG10 will always end up
                // here.
                var functionName = context.Substring(range.Start, context.IndexOf('(', range.Start) - range.Start);
                if (_functionRegistry.TryGetFunc(functionName, out _, out _))
                    return new FunctionNode(functionName, args);

                // Nonexistent function is evaluated to #NAME?, but cell function should be evaluated to #REF!
                return new ScalarNode(XLError.CellReference);
            }

            public ValueNode StructureReference(string context, SymbolRange range, StructuredReferenceArea area,
                ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                return new StructuredReferenceNode(null, null, area, ColumnOrNull(firstColumn), ColumnOrNull(lastColumn));
            }

            public ValueNode StructureReference(string context, SymbolRange range, ReadOnlySpan<char> table, StructuredReferenceArea area,
                ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                return new StructuredReferenceNode(null, table.ToString(), area, ColumnOrNull(firstColumn), ColumnOrNull(lastColumn));
            }

            public ValueNode ExternalStructureReference(string context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> table,
                StructuredReferenceArea area, ReadOnlySpan<char> firstColumn, ReadOnlySpan<char> lastColumn)
            {
                return new StructuredReferenceNode(new PrefixNode(new FileNode(workbookIndex), null, null, null), table.ToString(),
                    area, ColumnOrNull(firstColumn), ColumnOrNull(lastColumn));
            }

            public ValueNode Name(string context, SymbolRange range, ReadOnlySpan<char> name)
            {
                return new NameNode(null, name.ToString());
            }

            public ValueNode SheetName(string context, SymbolRange range, ReadOnlySpan<char> sheet, ReadOnlySpan<char> name)
            {
                var prefixNode = new PrefixNode(null, sheet.ToString(), null, null);
                return new NameNode(prefixNode, name.ToString());
            }

            public ValueNode BangName(string context, SymbolRange range, ReadOnlySpan<char> name)
            {
                return new NotSupportedNode("Bang name");
            }

            public ValueNode ExternalName(string context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> name)
            {
                var prefixNode = new PrefixNode(new FileNode(workbookIndex), null, null, null);
                return new NameNode(prefixNode, name.ToString());
            }

            public ValueNode ExternalSheetName(string context, SymbolRange range, int workbookIndex, ReadOnlySpan<char> sheet, ReadOnlySpan<char> name)
            {
                var prefixNode = new PrefixNode(new FileNode(workbookIndex), sheet.ToString(), null, null);
                return new NameNode(prefixNode, name.ToString());
            }

            public ValueNode BinaryNode(string context, SymbolRange range, BinaryOperation operation, ValueNode leftNode,
                ValueNode rightNode)
            {
                var op = operation switch
                {
                    BinaryOperation.Concat => BinaryOp.Concat,
                    BinaryOperation.GreaterOrEqualThan => BinaryOp.Gte,
                    BinaryOperation.LessOrEqualThan => BinaryOp.Lte,
                    BinaryOperation.LessThan => BinaryOp.Lt,
                    BinaryOperation.GreaterThan => BinaryOp.Gt,
                    BinaryOperation.NotEqual => BinaryOp.Neq,
                    BinaryOperation.Equal => BinaryOp.Eq,
                    BinaryOperation.Addition => BinaryOp.Add,
                    BinaryOperation.Subtraction => BinaryOp.Sub,
                    BinaryOperation.Multiplication => BinaryOp.Mult,
                    BinaryOperation.Division => BinaryOp.Div,
                    BinaryOperation.Power => BinaryOp.Exp,
                    BinaryOperation.Union => BinaryOp.Union,
                    BinaryOperation.Intersection => BinaryOp.Intersection,
                    BinaryOperation.Range => BinaryOp.Range,
                    _ => throw new NotSupportedException($"'{operation}' is not a binary operation.")
                };

                return new BinaryNode(op, leftNode, rightNode);
            }

            public ValueNode Unary(string context, SymbolRange range, UnaryOperation operation, ValueNode node)
            {
                var op = operation switch
                {
                    UnaryOperation.Plus => UnaryOp.Add,
                    UnaryOperation.Minus => UnaryOp.Subtract,
                    UnaryOperation.Percent => UnaryOp.Percentage,
                    UnaryOperation.ImplicitIntersection => UnaryOp.ImplicitIntersection,
                    UnaryOperation.SpillRange => UnaryOp.SpillRange,
                    _ => throw new NotSupportedException($"'{operation}' is not a unary operation.")
                };
                return new UnaryNode(op, node);
            }

            public ValueNode Nested(string context, SymbolRange range, ValueNode node)
            {
                if (node is BinaryNode binaryNode)
                    binaryNode.IsInBraces = true;

                // Excel does not read a range of sheets in parentheses. It reads the name of the first sheet as a defined name.
                if (node is ReferenceNode { Prefix: { FirstSheet: { } firstSheet, LastSheet: { } lastSheet } } && !XLHelper.SheetComparer.Equals(firstSheet, lastSheet))
                    return new ScalarNode(XLError.NameNotRecognized);

                return node;
            }

            private ValueNode GetFunctionNode(PrefixNode? prefixNode, string functionName,
                IReadOnlyList<ValueNode> argumentNodes)
            {
                var foundFunction = _functionRegistry.TryGetFunc(functionName, out var minParams, out var maxParams);

                // If function is a future function, strip the prefix because all registration of functions
                // are without a prefix. That should change, but it's a reality for now.
                if (!foundFunction && functionName.StartsWith($"{DefaultFunctionNameSpace}."))
                {
                    functionName = functionName.Substring(DefaultFunctionNameSpace.Length + 1);
                    if (functionName.StartsWith($"{WorksheetFunctionNameSpace}."))
                        functionName = functionName.Substring(WorksheetFunctionNameSpace.Length + 1);

                    foundFunction = _functionRegistry.TryGetFunc(functionName, out minParams, out maxParams);
                }

                // Even if we haven't found anything, don't crash. Missing function will be evaluated to `#NAME?`,
                // or it can be a call of a lambda that has a name.
                if (!foundFunction)
                    return new FunctionNode(prefixNode, functionName, argumentNodes);

                var isLet = XLHelper.FunctionComparer.Equals(functionName, "LET");
                var isWrongCount = (minParams != -1 && argumentNodes.Count < minParams) ||
                                   (maxParams != -1 && argumentNodes.Count > maxParams) ||
                                   FunctionNames.HasIncompletePair(functionName, argumentNodes.Count);
                if (isWrongCount && _argumentCount == ArgumentCount.Signal)
                    throw new WrongArgumentCountException();

                if (isWrongCount && _argumentCount == ArgumentCount.Ignore)
                    return new FunctionNode(prefixNode, functionName, argumentNodes);

                if (minParams != -1 && argumentNodes.Count < minParams)
                    throw new ExpressionParseException(
                        $"Too few parameters for function '{functionName}'. Expected a minimum of {minParams} and a maximum of {maxParams}.");

                if (maxParams != -1 && argumentNodes.Count > maxParams)
                    throw new ExpressionParseException(
                        $"Too many parameters for function '{functionName}'.Expected a minimum of {minParams} and a maximum of {maxParams}.");

                if (isWrongCount)
                    throw new ExpressionParseException(isLet
                        ? $"Function '{functionName}' needs a value for each name and a result."
                        : $"Function '{functionName}' has an incomplete pair of arguments.");

                if (isLet)
                    return CreateLet(argumentNodes);

                if (XLHelper.FunctionComparer.Equals(functionName, "LAMBDA"))
                    return CreateLambda(argumentNodes);

                return new FunctionNode(prefixNode, functionName, argumentNodes);
            }

            private static ValueNode CreateLet(IReadOnlyList<ValueNode> argumentNodes)
            {
                var names = new (string, ValueNode)[argumentNodes.Count / 2];
                for (var i = 0; i < names.Length; ++i)
                {
                    if (!TryGetLocalName(argumentNodes[2 * i], out var name))
                        return new ScalarNode(XLError.IncompatibleValue);

                    names[i] = (name, argumentNodes[2 * i + 1]);
                }

                return new LetNode(names, argumentNodes[^1]);
            }

            private static ValueNode CreateLambda(IReadOnlyList<ValueNode> argumentNodes)
            {
                var parameters = new string[argumentNodes.Count - 1];
                System.Array.Fill(parameters, string.Empty);
                var requiredCount = 0;
                for (var i = 0; i < parameters.Length; ++i)
                {
                    var isOptional = TryGetOptionalName(argumentNodes[i], out var name);
                    if (!isOptional && !TryGetLocalName(argumentNodes[i], out name))
                    {
                        // With a cell as a parameter, e.g. LAMBDA(A1,1), the result is a function. Only its call fails.
                        ValueNode error = new ScalarNode(XLError.IncompatibleValue);
                        return argumentNodes[i] is ReferenceNode ? new LambdaNode(parameters, 0, error) : error;
                    }

                    parameters[i] = name!;
                    if (isOptional)
                        continue;

                    // Excel does not accept a required parameter after an optional one.
                    if (requiredCount != i)
                        return new ScalarNode(XLError.IncompatibleValue);

                    ++requiredCount;
                }

                return new LambdaNode(parameters, requiredCount, argumentNodes[^1]);
            }

            /// <summary>
            /// Get the name of an optional parameter. A file has a prefix, e.g. <c>LAMBDA(_xlpm.x,_xlop.y,_xlpm.x)</c>. A
            /// user writes <c>LAMBDA(x,[y],x)</c>, and the parser reads <c>[y]</c> as a column of a table.
            /// </summary>
            private static bool TryGetOptionalName(ValueNode node, [NotNullWhen(true)] out string? name)
            {
                name = node switch
                {
                    NameNode { Prefix: null } nameNode when LocalName.HasOptionalPrefix(nameNode.Name) => LocalName.RemovePrefix(nameNode.Name),
                    StructuredReferenceNode { Prefix: null, Table: null, Area: StructuredReferenceArea.None } column when column.FirstColumn == column.LastColumn && LocalName.IsValid(column.FirstColumn) => column.FirstColumn,
                    _ => null
                };
                return name is not null;
            }

            private static bool TryGetLocalName(ValueNode node, [NotNullWhen(true)] out string? name)
            {
                name = node is NameNode { Prefix: null } nameNode ? LocalName.RemovePrefix(nameNode.Name) : null;
                return name is not null;
            }

            /// <summary>
            /// The parser gives an empty column name for a reference to the whole table. The node uses <c>null</c> for it.
            /// </summary>
            private static string? ColumnOrNull(ReadOnlySpan<char> column)
            {
                return column.IsEmpty ? null : column.ToString();
            }

            /// <summary>
            /// Excel reads only the first 15 significant digits of a number in a formula and does not round the number. The other
            /// digits are zeros. The conversion is the same as for a text, so the result is not always the nearest number. A number
            /// below the smallest normal double is zero. A number in a cell without a formula keeps all digits.
            /// </summary>
            /// <param name="text">The number in the formula. A number of an array can have a sign.</param>
            /// <param name="number">The value of all digits.</param>
            private static double LimitDigits(ReadOnlySpan<char> text, double number)
            {
                const int maxStackLength = 64;

                // The number can be too large, e.g. 1E999.
                if (!double.IsNormal(number))
                    return Functions.XLMath.ToZeroIfSubnormal(number);

                if (text.Length <= ScalarValue.MaxNumberDigits)
                    return Functions.XLMath.ToZeroIfSubnormal(ScalarValue.ConvertDigits(text, number));

                // White space can be between the sign and the number.
                text = text[text.IndexOfAny(".0123456789")..];
                var cutText = text.Length <= maxStackLength ? stackalloc char[text.Length] : new char[text.Length];
                text.CopyTo(cutText);
                if (ScalarValue.CutDigits(cutText))
                    number = Math.CopySign(double.Parse(cutText, NumberStyles.Float, CultureInfo.InvariantCulture), number);

                return Functions.XLMath.ToZeroIfSubnormal(ScalarValue.ConvertDigits(cutText, number));
            }

            private static XLError GetErrorValue(ReadOnlySpan<char> error)
            {
                if (!XLErrorParser.TryParseError(error.ToString(), out var errorEnum))
                    throw new InvalidOperationException($"'{error.ToString()}' is not error.");
                return errorEnum;
            }
        }
    }
}
