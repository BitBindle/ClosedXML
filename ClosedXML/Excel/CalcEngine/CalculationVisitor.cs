using System;
using System.Buffers;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using ClosedXML.Excel.CalcEngine.Functions;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine
{
    internal class CalculationVisitor : IFormulaVisitor<CalcContext, AnyValue>
    {
        private readonly FunctionRegistry _functions;
        private readonly ArrayPool<AnyValue> _argsPool;

        public CalculationVisitor(FunctionRegistry functions)
        {
            _functions = functions;
            _argsPool = ArrayPool<AnyValue>.Create(XLConstants.MaxFunctionArguments, 100);
        }

        public AnyValue Visit(CalcContext context, ScalarNode node)
        {
            return node.Value.ToAnyValue();
        }

        public AnyValue Visit(CalcContext context, ArrayNode node)
        {
            return node.Value;
        }

        public AnyValue Visit(CalcContext context, UnaryNode node)
        {
            FormulaParser.EnsureSufficientStack();
            var arg = node.Operation is UnaryOp.SpillRange or UnaryOp.ImplicitIntersection
                ? node.Expression.Accept(context, this)
                : GetOperand(context, node.Expression);

            return node.Operation switch
            {
                UnaryOp.Add => arg.UnaryPlus(context),
                UnaryOp.Subtract => arg.UnaryMinus(context),
                UnaryOp.Percentage => arg.UnaryPercent(context),
                UnaryOp.SpillRange => context.GetSpillRange(ReferencesArray.ToFirstInNormalFormula(arg, context)),
                UnaryOp.ImplicitIntersection => arg.ImplicitIntersectionOperator(context),
                _ => throw new NotSupportedException($"Unknown operator {node.Operation}.")
            };
        }

        public AnyValue Visit(CalcContext context, BinaryNode node)
        {
            FormulaParser.EnsureSufficientStack();
            AnyValue leftArg;
            AnyValue rightArg;
            if (node.Operation is BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersection)
            {
                leftArg = ReferencesArray.ToFirstInNormalFormula(node.LeftExpression.Accept(context, this), context);
                rightArg = ReferencesArray.ToFirstInNormalFormula(node.RightExpression.Accept(context, this), context);
            }
            else
            {
                leftArg = GetOperand(context, node.LeftExpression);
                rightArg = GetOperand(context, node.RightExpression);
            }

            return node.Operation switch
            {
                BinaryOp.Range => AnyValue.ReferenceRange(leftArg, rightArg, context),
                BinaryOp.Union => AnyValue.ReferenceUnion(leftArg, rightArg, context),
                BinaryOp.Intersection => AnyValue.ReferenceIntersection(leftArg, rightArg, context),
                BinaryOp.Concat => AnyValue.Concat(leftArg, rightArg, context),
                BinaryOp.Add => AnyValue.BinaryPlus(leftArg, rightArg, context, node.IsLastOperation),
                BinaryOp.Sub => AnyValue.BinaryMinus(leftArg, rightArg, context, node.IsLastOperation),
                BinaryOp.Mult => AnyValue.BinaryMult(leftArg, rightArg, context),
                BinaryOp.Div => AnyValue.BinaryDiv(leftArg, rightArg, context),
                BinaryOp.Exp => AnyValue.BinaryExp(leftArg, rightArg, context),
                BinaryOp.Lt => AnyValue.IsLessThan(leftArg, rightArg, context),
                BinaryOp.Lte => AnyValue.IsLessThanOrEqual(leftArg, rightArg, context),
                BinaryOp.Eq => AnyValue.IsEqual(leftArg, rightArg, context),
                BinaryOp.Neq => AnyValue.IsNotEqual(leftArg, rightArg, context),
                BinaryOp.Gte => AnyValue.IsGreaterThanOrEqual(leftArg, rightArg, context),
                BinaryOp.Gt => AnyValue.IsGreaterThan(leftArg, rightArg, context),
                _ => throw new NotSupportedException($"Unknown operator {node.Operation}.")
            };
        }

        /// <summary>
        /// Get the value of an operand. In a normal formula, a range has implicit intersection there. But Excel uses all cells of the range
        /// that some functions return, e.g. in <c>SUM(TAKE(A1:A3,2)*2)</c>. See <see cref="FunctionDefinition.HasAllCellsForOperator"/>.
        /// </summary>
        private AnyValue GetOperand(CalcContext context, ValueNode node) => GetAllCells(context, node, node.Accept(context, this));

        private AnyValue GetAllCells(CalcContext context, ValueNode node, AnyValue value)
        {
            if (context.IsArrayCalculation || node is not FunctionNode function || !value.TryPickReference(out var reference, out _) || reference.IsSingleCell())
                return value;

            // The operator or the function has the error for a range of sheets.
            if (reference.IsThreeDimensional || !_functions.TryGetFunc(function.Name, out var definition) || !definition.HasAllCellsForOperator)
                return value;

            return value.TryPickSingleOrMultiValue(out var single, out var array, context) ? single.ToAnyValue() : array;
        }

        public AnyValue Visit(CalcContext context, FunctionNode functionNode)
        {
            FormulaParser.EnsureSufficientStack();
            var parameters = functionNode.Parameters;
            if (!_functions.TryGetFunc(functionNode.Name, out var fn))
            {
                // A name can have the text of a function that the calculation doesn't have. The function has priority.
                if (FunctionNames.IsFunction(functionNode.Name))
                    return XLError.NameNotRecognized;

                if (functionNode.Prefix is null && LocalNames<AnyValue>.TryGetValue(context.LocalNames, functionNode.Name, out var local))
                    return CallLambda(context, local, parameters);

                if (!context.HasWorksheet || functionNode.Prefix?.File is not null)
                    return XLError.NameNotRecognized;

                return CallLambda(context, new NameNode(functionNode.Prefix, functionNode.Name).GetValue(context, isCall: true), parameters);
            }

            int? selected = null;
            var pool = _argsPool.Rent(parameters.Count);
            var args = new Span<AnyValue>(pool, 0, parameters.Count);
            try
            {
                for (var i = 0; i < parameters.Count; ++i)
                {
                    if (selected is not null && i != selected)
                    {
                        args[i] = AnyValue.Blank;
                        continue;
                    }

                    // Arguments of array parameters are evaluated as an array formula, e.g. SUMPRODUCT(A1:A3*B1:B3).
                    // But SUMPRODUCT(TRANSPOSE(A1:A3*1)) has implicit intersection.
                    var isArrayCalculation = context.IsArrayCalculation;
                    var isLetInArgument = context.IsLetInArgument;
                    context.IsLetInArgument = isLetInArgument && !fn.IsArrayParameter(i, parameters.Count);
                    context.IsArrayCalculation = !fn.HasIntersectedArguments(context) && (isArrayCalculation || fn.IsArrayParameter(i, parameters.Count));
                    var isOmitted = parameters[i] is ScalarNode { Value.IsBlank: true };
                    var arg = fn.IsLambdaParameter(i, parameters.Count) ? GetFunctions(context, parameters[i]) : parameters[i].Accept(context, this);
                    if (fn.UsesAllCells(i, parameters.Count))
                        arg = GetAllCells(context, parameters[i], arg);

                    args[i] = fn.GetArgument(arg, isOmitted);
                    context.IsArrayCalculation = isArrayCalculation;
                    context.IsLetInArgument = isLetInArgument;

                    // A lambda that calls itself needs a condition that stops the calls. And a recursion without an end stops the complete
                    // formula. So the calculation evaluates only the used argument, as Excel does.
                    if (i == 0 && fn.ArgumentSelector is not null)
                        selected = GetSelectedArgument(context, fn.ArgumentSelector, args[0]);
                }

                var result = !context.IsArrayCalculation
                    ? fn.CallFunction(context, args)
                    : fn.CallAsArray(context, args);

                // Excel has a different error for a range of sheets that is the result of a function.
                if (result.TryPickReference(out var reference, out _) && reference is { IsThreeDimensional: true, IsFunctionResult: false })
                    return reference.ToFunctionResult();

                result = GroupItemResults.Select(functionNode.Name, result);
                return fn.HasOneResultForOperator ? FirstResultArray.Create(context, result) : result;
            }
            finally
            {
                _argsPool.Return(pool);
            }
        }

        public AnyValue Visit(CalcContext context, LetNode node)
        {
            FormulaParser.EnsureSufficientStack();
            var outerNames = context.LocalNames;
            var isLetInArgument = context.IsLetInArgument;
            context.IsLetInArgument = context.IsArrayCalculation;
            try
            {
                foreach (var (name, value) in node.Names)
                    context.LocalNames = new LocalNames<AnyValue>(context.LocalNames, name, GroupItemResults.ToFirstValue(FirstResultArray.ToAll(value.Accept(context, this))));

                return FirstResultArray.Create(context, GroupItemResults.Select("LET", FirstResultArray.ToAll(node.Result.Accept(context, this))));
            }
            finally
            {
                context.LocalNames = outerNames;
                context.IsLetInArgument = isLetInArgument;
            }
        }

        public AnyValue Visit(CalcContext context, LambdaNode node)
        {
            return new FormulaLambda(node, context.LocalNames, context, this);
        }

        public AnyValue Visit(CalcContext context, ReferenceNode node)
        {
            return node.GetReference(context);
        }

        public AnyValue Visit(CalcContext context, NameNode node)
        {
            var hasPrefix = FunctionLambda.HasPrefix(node.Name);
            if (node.Prefix is not null || !(hasPrefix || IsFunctionValue(context, node.Name)))
                return FirstResultArray.Create(context, node.GetValue(context));

            // The parameters of LET and LAMBDA are names, so a call with values is not possible.
            var function = hasPrefix ? node.Name[FunctionLambda.Prefix.Length..] : node.Name;
            if (XLHelper.FunctionComparer.Equals(function, "LET") || XLHelper.FunctionComparer.Equals(function, "LAMBDA"))
                return XLError.NameNotRecognized;

            return _functions.TryGetFunc(function, out var definition)
                ? new FunctionLambda(function, definition)
                : XLError.NameNotRecognized;
        }

        private static bool IsFunctionValue(CalcContext context, string name)
        {
            return !LocalNames<AnyValue>.TryGetValue(context.LocalNames, name, out _) &&
                   FunctionNames.IsFunctionValue(name, context.HasWorkbook ? context.Workbook : null, context.NameScope ?? (context.HasWorksheet ? context.Worksheet : null));
        }

        public AnyValue Visit(CalcContext context, NotSupportedNode node)
            => throw new NotImplementedException($"Evaluation of {node.FeatureName} is not implemented.");

        public AnyValue Visit(CalcContext context, StructuredReferenceNode node)
        {
            // The file does not have the tables of a different workbook.
            if (node.Prefix is not null)
                return XLError.CellReference;

            if (!TryGetTable(context, node.Table, out var table))
            {
                // A blocked table fails also when the workbook doesn't have it.
                if (node.Table is not null)
                    context.Workbook.ThrowIfBlockedName(null, node.Table);

                return XLError.CellReference;
            }

            context.Workbook.ThrowIfBlockedName(null, table.Name);

            // A delete of all cells of the table, or an insert that moves it out of the sheet, makes its address invalid.
            if (!table.RangeAddress.IsValid)
                return XLError.CellReference;

            var area = table.Area;
            if (!TryGetColumn(context, table, node.FirstColumn, area.LeftColumn, out var colStart))
                return XLError.CellReference;

            var colEnd = colStart;
            var isOneColumn = node.FirstColumn is not null && node.FirstColumn == node.LastColumn;
            if (!isOneColumn && !TryGetColumn(context, table, node.LastColumn, area.RightColumn, out colEnd))
                return XLError.CellReference;

            if (colStart > colEnd)
                (colEnd, colStart) = (colStart, colEnd);

            // Only a reference to this row needs the cell of the formula.
            var formulaRow = node.Area == StructuredReferenceArea.ThisRow ? context.FormulaPoint.Row : 0;
            if (!node.TryGetRows(table, formulaRow, out var rowStart, out var rowEnd, out var error))
                return error;

            var range = new Area(rowStart, colStart, rowEnd, colEnd);
            return new Reference(XLRangeAddress.FromSheetRange(table.Worksheet, range));

            static bool TryGetTable(CalcContext context, string? tableName, [NotNullWhen(true)] out XLTable? table)
            {
                // table-less references are allowed only in a table area. Excel doesn't allow
                // to set it in GUI, but interprets such situation as #REF!.
                if (tableName is not null)
                {
                    return context.Workbook.TryGetTable(tableName, out table);
                }

                return context.Worksheet.Tables.TryGetTable(context.FormulaPoint, out table);
            }

            static bool TryGetColumn(CalcContext context, XLTable table, string? column, int defaultColumn, out int columnNo)
            {
                if (column is null)
                {
                    columnNo = defaultColumn;
                    return true;
                }

                if (table.GetFieldIndexForCalculation(column, context) is not { } fieldIndex)
                {
                    columnNo = default;
                    return false;
                }

                columnNo = fieldIndex + table.Area.LeftColumn;
                return true;
            }
        }

        public AnyValue Visit(CalcContext context, LambdaCallNode node)
        {
            FormulaParser.EnsureSufficientStack();
            return CallLambda(context, node.Function.Accept(context, this), node.Arguments);
        }

        private AnyValue CallLambda(CalcContext context, AnyValue called, IReadOnlyList<ValueNode> arguments)
        {
            if (called.IsError)
                return called;

            // A cell can't have a lambda. Excel gives this error for (A1)(5).
            if (called.IsReference)
                return XLError.CellReference;

            if (!called.TryPickArray(out var array) || array is not LambdaArray lambda)
                return XLError.IncompatibleValue;

            if (!lambda.AcceptsArgumentCount(arguments.Count))
                return XLError.IncompatibleValue;

            // The filter of the exception runs before the inner calls restore the depth.
            var isOutermost = context.LambdaDepth == 0;
            try
            {
                var args = new AnyValue[arguments.Count];
                for (var i = 0; i < args.Length; ++i)
                    args[i] = FirstResultArray.ToAll(arguments[i].Accept(context, this));

                return FirstResultArray.Create(context, lambda.Call(context, args));
            }
            catch (ExpressionParseException ex) when (ex is { IsTooDeep: true, IsRecursion: false } && isOutermost)
            {
                // An argument needs the full stack.
                throw ExpressionParseException.CreateForRecursion();
            }
        }

        /// <summary>
        /// Get the functions for the argument <see cref="FunctionDefinition.LambdaParameter"/>. An array of values can't contain a
        /// lambda, so <c>HSTACK(SUM,COUNT)</c> and <c>VSTACK(HSTACK(SUM,COUNT),{"Sum","Count"})</c> have a special value.
        /// </summary>
        private AnyValue GetFunctions(CalcContext context, ValueNode node)
        {
            var functions = GetFunctionItems(context, node);
            return functions.TryPickArray(out var array) && IsStack(node, out _) ? new FunctionTable(array) : functions;
        }

        /// <summary>
        /// Get the value of a part of the argument with the functions. The items of <c>HSTACK</c> and <c>VSTACK</c> can be lambdas.
        /// </summary>
        private AnyValue GetFunctionItems(CalcContext context, ValueNode node)
        {
            if (!IsStack(node, out var stack))
                return node.Accept(context, this);

            FormulaParser.EnsureSufficientStack();
            var items = new AnyValue[stack.Parameters.Count];
            for (var i = 0; i < items.Length; ++i)
            {
                items[i] = GetFunctionItems(context, stack.Parameters[i]);
                if (items[i].TryPickArray(out var array) && array is LambdaArray function)
                    items[i] = new FunctionItem(function);
            }

            return ArrayShape.Stack(context, items, isVertical: XLHelper.FunctionComparer.Equals(stack.Name, "VSTACK"));
        }

        private static bool IsStack(ValueNode node, [NotNullWhen(true)] out FunctionNode? stack)
        {
            stack = node as FunctionNode;
            return stack is { Prefix: null, Parameters.Count: > 0 } &&
                   (XLHelper.FunctionComparer.Equals(stack.Name, "HSTACK") || XLHelper.FunctionComparer.Equals(stack.Name, "VSTACK"));
        }

        /// <summary>
        /// Get the index of the only argument that the function uses after its first argument. It is <c>0</c> if the function uses no
        /// other argument. It is <c>null</c> if the first argument is an array, because the size of the result comes from all arguments.
        /// </summary>
        /// <param name="context">The context of the calculation.</param>
        /// <param name="selector">Gets the index from the value of the first argument.</param>
        /// <param name="value">The first argument.</param>
        private static int? GetSelectedArgument(CalcContext context, Func<CalcContext, ScalarValue, int> selector, AnyValue value)
        {
            // IFERROR and IFNA return the lambda, and the others give an error for it.
            if (value.IsLambda)
                return 0;

            value = ReferencesArray.ToFirstInNormalFormula(value, context);
            if (!context.IsArrayCalculation)
                value = value.ImplicitIntersection(context);

            return value.TryPickSingleOrMultiValue(out var single, out _, context) ? selector(context, single) : null;
        }

        public AnyValue Visit(CalcContext context, PrefixNode node)
            => throw new InvalidOperationException("Node should never be visited.");

        public AnyValue Visit(CalcContext context, FileNode node)
            => throw new InvalidOperationException("Node should never be visited.");
    }
}
