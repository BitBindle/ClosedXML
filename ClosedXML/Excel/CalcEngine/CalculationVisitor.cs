using System;
using System.Buffers;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine
{
    internal class CalculationVisitor : IFormulaVisitor<CalcContext, AnyValue>
    {
        /// <summary>
        /// The maximum number of lambda calls that a lambda call can be in. Excel has a similar limit.
        /// </summary>
        private const int MaxLambdaDepth = 1024;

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
            var arg = node.Expression.Accept(context, this);

            return node.Operation switch
            {
                UnaryOp.Add => arg.UnaryPlus(),
                UnaryOp.Subtract => arg.UnaryMinus(context),
                UnaryOp.Percentage => arg.UnaryPercent(context),
                UnaryOp.SpillRange => context.GetSpillRange(arg),
                UnaryOp.ImplicitIntersection => arg.ImplicitIntersectionOperator(context),
                _ => throw new NotSupportedException($"Unknown operator {node.Operation}.")
            };
        }

        public AnyValue Visit(CalcContext context, BinaryNode node)
        {
            FormulaParser.EnsureSufficientStack();
            var leftArg = node.LeftExpression.Accept(context, this);
            var rightArg = node.RightExpression.Accept(context, this);

            return node.Operation switch
            {
                BinaryOp.Range => AnyValue.ReferenceRange(leftArg, rightArg, context),
                BinaryOp.Union => AnyValue.ReferenceUnion(leftArg, rightArg),
                BinaryOp.Intersection => AnyValue.ReferenceIntersection(leftArg, rightArg, context),
                BinaryOp.Concat => AnyValue.Concat(leftArg, rightArg, context),
                BinaryOp.Add => AnyValue.BinaryPlus(leftArg, rightArg, context),
                BinaryOp.Sub => AnyValue.BinaryMinus(leftArg, rightArg, context),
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

            // A lambda that calls itself needs a condition that stops the calls. So a lambda evaluates only the used
            // argument of IF.
            var selectsArgument = context.LambdaDepth > 0 && XLHelper.FunctionComparer.Equals(functionNode.Name, "IF");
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
                    var isArrayArgument = !context.IsArrayCalculation && fn.IsArrayParameter(i);
                    context.IsArrayCalculation |= isArrayArgument;
                    var isOmitted = parameters[i] is ScalarNode { Value.IsBlank: true };
                    args[i] = fn.GetArgument(parameters[i].Accept(context, this), isOmitted);
                    if (isArrayArgument)
                        context.IsArrayCalculation = false;

                    if (selectsArgument && i == 0)
                        selected = GetSelectedArgument(context, args[0]);
                }

                return !context.IsArrayCalculation
                    ? fn.CallFunction(context, args)
                    : fn.CallAsArray(context, args);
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
            try
            {
                foreach (var (name, value) in node.Names)
                    context.LocalNames = new LocalNames<AnyValue>(context.LocalNames, name, value.Accept(context, this));

                return node.Result.Accept(context, this);
            }
            finally
            {
                context.LocalNames = outerNames;
            }
        }

        public AnyValue Visit(CalcContext context, LambdaNode node)
        {
            return new LambdaArray(node, context.LocalNames, context);
        }

        public AnyValue Visit(CalcContext context, ReferenceNode node)
        {
            return node.GetReference(context);
        }

        public AnyValue Visit(CalcContext context, NameNode node)
        {
            return node.GetValue(context);
        }

        public AnyValue Visit(CalcContext context, NotSupportedNode node)
            => throw new NotImplementedException($"Evaluation of {node.FeatureName} is not implemented.");

        public AnyValue Visit(CalcContext context, StructuredReferenceNode node)
        {
            // We don't support external links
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

            var area = table.Area;
            if (!TryGetColumn(table, node.FirstColumn, area.LeftColumn, out var colStart))
                return XLError.CellReference;

            if (!TryGetColumn(table, node.LastColumn, area.RightColumn, out var colEnd))
                return XLError.CellReference;

            if (colStart > colEnd)
                (colEnd, colStart) = (colStart, colEnd);

            // Row range is always continuous, so the result is an area. [[#Header],[#Totals]] is
            // not allowed by grammar.
            if (!TryGetRows(context, table, node.Area, out var rowStart, out var rowEnd, out var error))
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

                // Avoid LINQ allocation.
                var formulaPoint = context.FormulaPoint;
                foreach (var sheetTable in context.Worksheet.Tables)
                {
                    if (sheetTable.Area.Contains(formulaPoint))
                    {
                        table = sheetTable;
                        return true;
                    }
                }

                table = null;
                return false;
            }

            static bool TryGetColumn(XLTable table, string? column, int defaultColumn, out int columnNo)
            {
                if (column is null)
                {
                    columnNo = defaultColumn;
                    return true;
                }

                if (!table.FieldNames.TryGetValue(column, out var field))
                {
                    columnNo = default;
                    return false;
                }

                columnNo = field.Index + table.Area.LeftColumn;
                return true;
            }

            static bool TryGetRows(CalcContext context, XLTable table, StructuredReferenceArea tableArea,
                out int rowStartNo, out int rowEndNo, out XLError error)
            {
                var area = table.Area;
                var dataStartRowNo = table.ShowHeaderRow ? area.TopRow + 1 : area.TopRow;
                var dataEndRowNo = table.ShowTotalsRow ? area.BottomRow - 1 : area.BottomRow;
                switch (tableArea)
                {
                    case StructuredReferenceArea.None:
                    case StructuredReferenceArea.Data:
                        rowStartNo = dataStartRowNo;
                        rowEndNo = dataEndRowNo;
                        break;
                    case StructuredReferenceArea.Headers:
                        rowStartNo = area.TopRow;
                        rowEndNo = area.TopRow;
                        break;
                    case StructuredReferenceArea.Headers | StructuredReferenceArea.Data:
                        rowStartNo = area.TopRow;
                        rowEndNo = dataEndRowNo;
                        break;
                    case StructuredReferenceArea.Totals:
                        var hasTotals = table.ShowTotalsRow;
                        if (!hasTotals)
                        {
                            rowStartNo = rowEndNo = default;
                            error = XLError.CellReference;
                            return false;
                        }

                        rowStartNo = area.BottomRow;
                        rowEndNo = area.BottomRow;
                        break;
                    case StructuredReferenceArea.Totals | StructuredReferenceArea.Data:
                        rowStartNo = dataStartRowNo;
                        rowEndNo = area.BottomRow;
                        break;
                    case StructuredReferenceArea.All:
                        rowStartNo = area.TopRow;
                        rowEndNo = area.BottomRow;
                        break;
                    case StructuredReferenceArea.ThisRow:
                        var thisRow = context.FormulaPoint.Row;
                        if (thisRow < dataStartRowNo || dataEndRowNo < thisRow)
                        {
                            rowStartNo = rowEndNo = default;
                            error = XLError.IncompatibleValue;
                            return false;
                        }

                        rowStartNo = thisRow;
                        rowEndNo = thisRow;
                        break;
                    default:
                        throw new NotSupportedException($"Unexpected value {tableArea}.");
                }

                // A loaded table can be without data rows.
                if (rowStartNo > rowEndNo)
                {
                    error = XLError.CellReference;
                    return false;
                }

                error = default;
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

            if (!called.TryPickArray(out var array) || array is not LambdaArray lambda)
                return XLError.IncompatibleValue;

            var parameters = lambda.Node.Parameters;
            if (parameters.Count != arguments.Count)
                return XLError.IncompatibleValue;

            context.ThrowIfCancelled();
            var isArrayCalculation = context.IsArrayCalculation;
            var isOutermost = context.LambdaDepth == 0;
            try
            {
                if (context.LambdaDepth >= MaxLambdaDepth)
                    throw new ExpressionParseException("A lambda calls itself too many times.") { IsTooDeep = true };

                var localNames = lambda.LocalNames;
                for (var i = 0; i < parameters.Count; ++i)
                    localNames = new LocalNames<AnyValue>(localNames, parameters[i], arguments[i].Accept(context, this));

                return EvaluateLambda(lambda, localNames, context);
            }
            catch (ExpressionParseException ex) when (ex.IsTooDeep && isOutermost)
            {
                // The outermost call gets the error. If each call got it, a lambda with two calls of itself would
                // go to the maximum depth again and again.
                context.IsArrayCalculation = isArrayCalculation;
                return XLError.NumberInvalid;
            }
        }

        private AnyValue EvaluateLambda(LambdaArray lambda, LocalNames<AnyValue>? localNames, CalcContext caller)
        {
            var context = lambda.Context;
            var (outerNames, outerDepth, outerIsArray) = (context.LocalNames, context.LambdaDepth, context.IsArrayCalculation);
            try
            {
                context.LocalNames = localNames;
                context.LambdaDepth = caller.LambdaDepth + 1;

                // The lambda of a defined name has no cell, so an implicit intersection of a range is not possible.
                context.IsArrayCalculation = caller.IsArrayCalculation || !context.HasFormulaAddress;
                return lambda.Node.Result.Accept(context, this);
            }
            finally
            {
                (context.LocalNames, context.LambdaDepth, context.IsArrayCalculation) = (outerNames, outerDepth, outerIsArray);
            }
        }

        /// <summary>
        /// Get the index of the argument that is the result of <c>IF</c>. It is <c>0</c> if the condition is an error,
        /// and <c>null</c> if the condition has more than one value.
        /// </summary>
        private static int? GetSelectedArgument(CalcContext context, AnyValue condition)
        {
            if (!context.IsArrayCalculation)
                condition = condition.ImplicitIntersection(context);

            if (!condition.TryPickSingleOrMultiValue(out var single, out var array, context))
            {
                if (array.Width != 1 || array.Height != 1)
                    return null;

                single = array[0, 0];
            }

            if (!single.TryCoerceLogicalOrBlankOrNumberOrText(out var isTrue, out _))
                return 0;

            return isTrue ? 1 : 2;
        }

        public AnyValue Visit(CalcContext context, PrefixNode node)
            => throw new InvalidOperationException("Node should never be visited.");

        public AnyValue Visit(CalcContext context, FileNode node)
            => throw new InvalidOperationException("Node should never be visited.");
    }
}
