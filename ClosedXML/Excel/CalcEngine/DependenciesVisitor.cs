using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Functions;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Extensions;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// <para>
    /// Visit each node and determine all ranges that might affect the formula.
    /// It uses concrete values (e.g. actual range for structured references) and
    /// should be refreshed when structured reference or name is changed in a workbook.
    /// </para>
    /// <para>
    /// The areas found by the visitor shouldn't change when data on a worksheet changes,
    /// so the output is a superset of areas, if necessary.
    /// </para>
    /// <para>
    /// Precedents visitor is not completely accurate, in case of uncertainty, it uses
    /// a larger area. At worst the end result is unnecessary recalculation. For simple
    /// cases, it works fine and freaks like <c>A1:IF(Other!B5,B7,Different!G3)</c>
    /// will be marked as dirty more often than strictly necessary.
    /// </para>
    /// <para>
    /// Each node visitor evaluates, if the output is a reference or a value/array. If
    /// the result is an array, it propagates to upper nodes, where can be things like
    /// range operator.
    /// </para>
    /// </summary>
    internal class DependenciesVisitor : IFormulaVisitor<DependenciesContext, List<SheetArea>?>
    {
        /// <summary>
        /// The maximum number of lambda calls that the visitor visits for a formula. A lambda can call other lambdas
        /// many times, so the number can become very large. A formula with more calls depends on all cells.
        /// </summary>
        private const int MaxLambdaCalls = 1000;

        public List<SheetArea>? Visit(DependenciesContext context, ScalarNode node)
        {
            // Scalar node can't contain sub-nodes or references.
            return null;
        }

        public List<SheetArea>? Visit(DependenciesContext context, ArrayNode node)
        {
            // Array node can't contain sub-nodes or references.
            return null;
        }

        public List<SheetArea>? Visit(DependenciesContext context, UnaryNode node)
        {
            FormulaParser.EnsureSufficientStack();
            var sheetAreas = node.Expression.Accept(context, this);

            // If the operand of unary node is not a reference -> end immediately,
            // operator can't modify non-reference into a reference.
            if (sheetAreas is null)
                return null;

            // Operand is a reference
            if (node.Operation is UnaryOp.ImplicitIntersection or UnaryOp.SpillRange)
            {
                // The spill range is known only after the calculation. A change of the
                // range marks the first cell as dirty, so the operand is enough.
                // *Implicit intersection* only makes area smaller and is pretty
                // rare operators = skip for now (won't affect correctness).
                context.HasSpillReference |= node.Operation == UnaryOp.SpillRange;

                // The reference must be propagated upward, because there could be
                // a range operator (e.g. `B7:@A1:A5`)
                return sheetAreas;
            }

            // Some other operator is applied to the reference -> reference is converted
            // to an array
            context.AddAreas(sheetAreas);
            return null;
        }

        public List<SheetArea>? Visit(DependenciesContext context, BinaryNode node)
        {
            FormulaParser.EnsureSufficientStack();
            // Only range operations transform ranges
            var leftAreas = node.LeftExpression.Accept(context, this);
            var rightAreas = node.RightExpression.Accept(context, this);

            // Reference operation only makes sense, if both sides are references.
            // Otherwise reference operation results into an error.
            if (leftAreas is not null && rightAreas is not null)
            {
                // Both sides are references - calculate new ranges and propagate
                if (node.Operation == BinaryOp.Union)
                {
                    leftAreas.AddRange(rightAreas);
                    return leftAreas;
                }

                if (node.Operation == BinaryOp.Range)
                {
                    var rangeResult = new List<SheetArea>();

                    // Create a new range from both operands. It must deal with
                    // situation where there are multiple sheets for both operands,
                    // e.g. `IF(G4,Sheet1!A1,Sheet2!A2):IF(H3,Sheet2!C4,Sheet1!C5)`
                    // that creates a valid range. The visitor gives the sheet of the formula to
                    // an operand without a sheet, as the calculation does.
                    var sheetGroups = leftAreas.GroupBy(area => area.Name, XLHelper.SheetComparer);

                    // There is no simple way to go through all paths, so try to find
                    // largest possible ranges that could be the result. For normal
                    // operands(A1:B2:C3), it will work fine and for freaks, it will
                    // find largest possible range that is a superset of actual result.
                    foreach (var sheetGroup in sheetGroups)
                    {
                        var rightSheetAreas = rightAreas
                            .Where(area => XLHelper.SheetComparer.Equals(area.Name, sheetGroup.Key))
                            .ToList();

                        // Operands on different sheets give an error.
                        if (rightSheetAreas.Count == 0)
                            continue;

                        var rangeArea = rightSheetAreas[0].Area;
                        foreach (var sheetArea in sheetGroup.Concat(rightSheetAreas))
                            rangeArea = rangeArea.Range(sheetArea.Area);

                        // An operand can be larger than its area, e.g. D1#:F1.
                        if (context.HasSpillReference)
                            rangeArea = new Area(rangeArea.FirstPoint, new Point(XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber));

                        rangeResult.Add(new SheetArea(sheetGroup.Key, rangeArea));
                    }

                    // It's enough to return result of range operation. Operands can
                    // be discarded, because they are included in the result.
                    return rangeResult;
                }

                if (node.Operation == BinaryOp.Intersection)
                {
                    // Intersection makes range smaller, so it's rather hard to optimize
                    // areas. We make a special case for the most frequent case.
                    if (leftAreas.Count == 1 && rightAreas.Count == 1 && !context.HasSpillReference)
                    {
                        var leftArea = leftAreas[0];
                        var rightArea = rightAreas[0];
                        var intersection = leftArea.Intersect(rightArea);

                        // Propagate only the intersection, not operands. Even if operands
                        // change, it doesn't affect the formula, because cells outside
                        // intersection are never used.
                        if (intersection is not null)
                            return new List<SheetArea> { intersection.Value };

                        return null;
                    }

                    // Anything else is too complicated and thus just propagate all references.
                    leftAreas.AddRange(rightAreas);
                    return leftAreas;
                }

                // Operand is not a reference one, so reference is turned to array of values.
                context.AddAreas(leftAreas);
                context.AddAreas(rightAreas);
                return null;
            }

            // Both children aren't references or only one is -> binary operation transforms it
            // to a non-reference, either value or #REF!
            if (leftAreas is not null)
                context.AddAreas(leftAreas);

            if (rightAreas is not null)
                context.AddAreas(rightAreas);

            return null;
        }

        public List<SheetArea>? Visit(DependenciesContext context, FunctionNode node)
        {
            FormulaParser.EnsureSufficientStack();
            if (IsLambdaCall(context, node))
                return VisitLambdaCall(context, node);

            // According to grammar, ref functions are: CHOOSE, IF, INDEX, INDIRECT, OFFSET, XLOOKUP, SINGLE, ANCHORARRAY,
            // LET, LAMBDA, TAKE, DROP, IFS, SWITCH, TRIMRANGE and the functions of trimmed ranges. Only these functions and a
            // call of a lambda are allowed to return references, per grammar.
            // However, OFFSET and INDIRECT are volatile function that always have to be
            // recalculated (=are always marked dirty).
            if (ReturnsUnknownReference(node.Name))
            {
                // The result reference is known only at evaluation, so the formula depends on
                // every cell. A change anywhere marks it dirty, like a volatile function in Excel.
                context.AddAllCells();
            }

            if (XLHelper.FunctionComparer.Equals(node.Name, "IF"))
            {
                // Tested value is not propagated, it's evaluated as an argument
                var testReference = node.Parameters[0].Accept(context, this);
                if (testReference is not null)
                    context.AddAreas(testReference);

                // If argument is reference and test is evaluated to TRUE,
                // the reference is returned => propagate.
                var valueIfTrueReference = node.Parameters[1].Accept(context, this);
                var valueIfFalseReference = node.Parameters.Count == 3
                    ? node.Parameters[2].Accept(context, this)
                    : null;

                if (valueIfFalseReference is not null && valueIfTrueReference is not null)
                {
                    valueIfTrueReference.AddRange(valueIfFalseReference);
                    return valueIfTrueReference;
                }

                return valueIfFalseReference ?? valueIfTrueReference;
            }

            if (XLHelper.FunctionComparer.Equals(node.Name, "INDEX"))
            {
                // Add argument references, INDEX can have 2 or 3 arguments
                for (var i = 1; i < node.Parameters.Count; ++i)
                {
                    var argReference = node.Parameters[i].Accept(context, this);
                    if (argReference is not null)
                        context.AddAreas(argReference);
                }

                // If INDEX function indexes into an area, it returns reference,
                // not a value. Either way, return whole reference that is indexed,
                // even though it's larger than actual function result.
                var arrayReference = node.Parameters[0].Accept(context, this);
                return arrayReference;
            }

            // The result is a reference to a part of the return array, or the value for no match.
            if (XLHelper.FunctionComparer.Equals(node.Name, "XLOOKUP"))
                return VisitResultFunction(context, node, static (i, _) => i is 2 or 3);

            // Index argument is used to select value.
            if (XLHelper.FunctionComparer.Equals(node.Name, "CHOOSE"))
                return VisitResultFunction(context, node, static (i, _) => i > 0);

            // Each condition is before its result.
            if (XLHelper.FunctionComparer.Equals(node.Name, "IFS"))
                return VisitResultFunction(context, node, static (i, _) => i % 2 != 0);

            // Each value is before its result. The last of an even number of arguments is the default result.
            if (XLHelper.FunctionComparer.Equals(node.Name, "SWITCH"))
                return VisitResultFunction(context, node, static (i, count) => i > 0 && (i % 2 == 0 || i == count - 1));

            // The result is a reference to a part of the array.
            if (XLHelper.FunctionComparer.Equals(node.Name, "TAKE") || XLHelper.FunctionComparer.Equals(node.Name, "DROP") ||
                XLHelper.FunctionComparer.Equals(node.Name, "TRIMRANGE") || TrimmedRange.IsFunction(node.Name))
                return VisitResultFunction(context, node, static (i, _) => i == 0);

            if (node.Parameters.Count == 3 &&
                (XLHelper.FunctionComparer.Equals(node.Name, "SUMIF") || XLHelper.FunctionComparer.Equals(node.Name, "AVERAGEIF")))
            {
                // SUMIF and AVERAGEIF read the last range from its first cell in the size of the first range,
                // e.g. SUMIF(A1:A3,">0",B1) reads B1:B3. Add the resized last range.
                var rangeAreas = node.Parameters[0].Accept(context, this);
                var criteriaAreas = node.Parameters[1].Accept(context, this);
                var sumAreas = node.Parameters[2].Accept(context, this);
                if (rangeAreas is not null)
                    context.AddAreas(rangeAreas);

                if (criteriaAreas is not null)
                    context.AddAreas(criteriaAreas);

                if (sumAreas is not null)
                {
                    // Range operator across sheets can return an empty list.
                    var height = rangeAreas?.Select(x => x.Area.Height).DefaultIfEmpty(1).Max() ?? 1;
                    var width = rangeAreas?.Select(x => x.Area.Width).DefaultIfEmpty(1).Max() ?? 1;

                    // The range can be larger than its area, e.g. SUMIF(C1#,">0",D1).
                    if (context.HasSpillReference)
                        (height, width) = (XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber);

                    // The first cell of the sum range can be each cell of the area, e.g. SUMIF(A1:A3,">0",INDEX(B1:B3,3)).
                    // A structured reference gives more than one area if only the calculation can find its column.
                    var isAnyCellFirst = node.Parameters[2] switch
                    {
                        ReferenceNode => false,
                        StructuredReferenceNode => sumAreas.Count > 1,
                        _ => true
                    };
                    context.AddAreas(sumAreas.Select(x => new SheetArea(x.Name, x.Area
                        .ExtendBelow(isAnyCellFirst ? height - 1 : Math.Max(0, height - x.Area.Height))
                        .ExtendRight(isAnyCellFirst ? width - 1 : Math.Max(0, width - x.Area.Width)))).ToList());
                }

                return null;
            }

            if (node.Parameters.Count == 3 && XLHelper.FunctionComparer.Equals(node.Name, "LOOKUP"))
            {
                VisitLookup(context, node);
                return null;
            }

            if (XLHelper.FunctionComparer.Equals(node.Name, "ANCHORARRAY") && node.Parameters.Count == 1)
            {
                context.HasSpillReference = true;
                return node.Parameters[0].Accept(context, this);
            }

            // The result is a reference to one cell of the argument.
            if (XLHelper.FunctionComparer.Equals(node.Name, "SINGLE") && node.Parameters.Count == 1)
                return node.Parameters[0].Accept(context, this);

            var isReduce = XLHelper.FunctionComparer.Equals(node.Name, "REDUCE");
            if (isReduce || LambdaFunctions.CallsLastArgument(node.Name))
                return VisitItemFunction(context, node, isReduce);

            if (context.Workbook.CalcEngine.GetFunction(node.Name) is { LambdaParameter: not null } function)
            {
                for (var i = 0; i < node.Parameters.Count; ++i)
                {
                    if (function.IsLambdaParameter(i, node.Parameters.Count))
                        VisitFunctions(context, node.Parameters[i]);
                    else if (node.Parameters[i].Accept(context, this) is { } areas)
                        context.AddAreas(areas);
                }

                return null;
            }

            AddSettings(context, node.Name);

            // The second argument of GETPIVOTDATA is any cell of the pivot table, and the function reads a different cell of the sheet.
            var pivotTableNode = XLHelper.FunctionComparer.Equals(node.Name, "GETPIVOTDATA") ? node.Parameters.ElementAtOrDefault(1) : null;

            // All other functions can have references as arguments, but not as an output value.
            foreach (var parameterNode in node.Parameters)
            {
                var paramReference = parameterNode.Accept(context, this);
                if (paramReference is null)
                    continue;

                context.AddAreas(parameterNode == pivotTableNode
                    ? paramReference.Select(static x => new SheetArea(x.Name, Area.Full)).Distinct().ToList()
                    : paramReference);
            }

            return null;
        }

        private static bool ReturnsUnknownReference(string function)
        {
            return XLHelper.FunctionComparer.Equals(function, "INDIRECT") || XLHelper.FunctionComparer.Equals(function, "OFFSET");
        }

        /// <summary>
        /// Visit <c>LOOKUP</c> with a result range. The function reads a result range that is shorter than the searched range
        /// further in its direction, e.g. <c>LOOKUP(3,A1:A3,B1:B2)</c> reads <c>B3</c>. A single cell has the direction of a row.
        /// </summary>
        private void VisitLookup(DependenciesContext context, FunctionNode node)
        {
            if (node.Parameters[0].Accept(context, this) is { } valueAreas)
                context.AddAreas(valueAreas);

            var searchedAreas = node.Parameters[1].Accept(context, this);
            if (searchedAreas is not null)
                context.AddAreas(searchedAreas);

            if (node.Parameters[2].Accept(context, this) is not { } resultAreas)
                return;

            var length = context.HasSpillReference ? XLHelper.MaxRowNumber : GetSearchedLength();

            // The result range can be a part of the area. A structured reference gives more than one area if only the calculation
            // can find its column.
            var isPart = GetReferenceNode(context, node.Parameters[2]) is null || resultAreas.Count > 1;
            context.AddAreas(resultAreas.Select(x => new SheetArea(x.Name, Extend(x.Area))).ToList());

            int GetSearchedLength()
            {
                var searched = node.Parameters[1];
                if (searchedAreas is null)
                    return GetMaxLength(context, searched);

                var isReference = searched is BinaryNode { Operation: BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersection } ||
                                  GetReferenceNode(context, searched) is not null;
                var areasLength = GetLength(searchedAreas);

                // A function that can return a reference can also return a longer array, e.g. CHOOSE({1,2,3},A1,A2,A3).
                return isReference ? areasLength : Math.Max(areasLength, GetMaxLength(context, searched));
            }

            Area Extend(Area area)
            {
                if (isPart)
                    return area.ExtendBelow(length - 1).ExtendRight(length - 1);

                // The result of a range with more than one row and more than one column is an error.
                return (area.Height > 1, area.Width > 1) switch
                {
                    (true, true) => area,
                    (true, false) => area.ExtendBelow(Math.Max(0, length - area.Height)),
                    _ => area.ExtendRight(Math.Max(0, length - area.Width))
                };
            }
        }

        /// <summary>
        /// Get the largest number of rows or columns that the value of a formula can have. The value is not a reference.
        /// </summary>
        /// <returns>The number, or the number of rows of a sheet if only the calculation knows it.</returns>
        private int GetMaxLength(DependenciesContext context, ValueNode node)
        {
            FormulaParser.EnsureSufficientStack();
            if (GetReferenceNode(context, node) is { } reference)
                return reference.Accept(context, this) is { } areas ? GetLength(areas) : XLHelper.MaxRowNumber;

            switch (node)
            {
                case ScalarNode:
                    return 1;
                case ArrayNode { Value: var array }:
                    return Math.Max(array.Height, array.Width);
                case UnaryNode { Operation: not UnaryOp.SpillRange } unary:
                    return GetMaxLength(context, unary.Expression);
                case BinaryNode { Operation: not (BinaryOp.Range or BinaryOp.Union or BinaryOp.Intersection) } binary:
                    return Math.Max(GetMaxLength(context, binary.LeftExpression), GetMaxLength(context, binary.RightExpression));

                // Without the flag, a function has one result for each item of its arguments.
                case FunctionNode function when context.Workbook.CalcEngine.GetFunction(function.Name) is { } definition && !definition.ReturnsArray:
                    return function.Parameters.Select(x => GetMaxLength(context, x)).DefaultIfEmpty(1).Max();
                default:
                    return XLHelper.MaxRowNumber;
            }
        }

        /// <summary>
        /// Get the node of a reference. The node can also be the name of a reference. A name with a different formula has no such
        /// node. A name can use other names, so a visit of each formula can need a long time.
        /// </summary>
        private static ValueNode? GetReferenceNode(DependenciesContext context, ValueNode node)
        {
            if (node is NameNode name &&
                !(name.Prefix is null && LocalNames<LocalDependency>.TryGetValue(context.LocalNames, name.Name, out _)) &&
                TryGetName(context, name, out var definedName, out _) &&
                context.TryGetNameNode(definedName.RefersTo, out var formula))
                node = formula;

            return node is ReferenceNode or StructuredReferenceNode ? node : null;
        }

        // The range operator across sheets can return an empty list.
        private static int GetLength(List<SheetArea> areas) => areas.Select(static x => Math.Max(x.Area.Height, x.Area.Width)).DefaultIfEmpty(1).Max();

        /// <summary>
        /// Add the states of the workbook that the function reads.
        /// </summary>
        private static void AddSettings(DependenciesContext context, string function)
        {
            if (XLHelper.FunctionComparer.Equals(function, "SUBTOTAL") || XLHelper.FunctionComparer.Equals(function, "AGGREGATE"))
                context.Dependencies.Settings |= CalculationSettings.FilteredRows;
            else if (XLHelper.FunctionComparer.Equals(function, "INFO"))
                context.Dependencies.Settings |= CalculationSettings.CalculationMode;
            else if (XLHelper.FunctionComparer.Equals(function, "CELL"))
                context.Dependencies.Settings |= CalculationSettings.FileName;
            else if (XLHelper.FunctionComparer.Equals(function, "FORMULATEXT"))
                context.Dependencies.Settings |= CalculationSettings.FormulaText;
            else if (XLHelper.FunctionComparer.Equals(function, "RAND") || XLHelper.FunctionComparer.Equals(function, "RANDARRAY") || XLHelper.FunctionComparer.Equals(function, "RANDBETWEEN"))
                context.Dependencies.Settings |= CalculationSettings.RandomNumbers;
        }

        /// <summary>
        /// Visit a function that calls the lambda in its last argument for each item, row or column of the other arguments.
        /// The value of a parameter can be a reference to a part of the argument.
        /// </summary>
        /// <param name="context">The context of the formula.</param>
        /// <param name="node">The function.</param>
        /// <param name="isReduce">Is the result the last result of the lambda? It can be a reference.</param>
        private List<SheetArea>? VisitItemFunction(DependenciesContext context, FunctionNode node, bool isReduce)
        {
            var itemArguments = GetArguments(context, node.Parameters.Take(node.Parameters.Count - 1).ToList());
            for (var i = 0; i < itemArguments.Length; ++i)
            {
                // The first call can get a lambda, but the next call can get a different one.
                itemArguments[i] = new LocalDependency(itemArguments[i].Areas, null);
            }

            var functionNode = node.Parameters[^1];
            if (functionNode.Accept(context, this) is { } functionAreas)
                context.AddAreas(functionAreas);

            if (TryGetFunction(context, functionNode, out var functionName))
            {
                // An item of an array can be a lambda, and a function such as MAP calls it. The lambda can read any cell.
                if (context.Workbook.CalcEngine.GetFunction(functionName) is { LambdaParameter: not null })
                    context.AddAllCells();

                // A function such as CHOOSE returns one of its arguments.
                return isReduce ? itemArguments.SelectMany(static x => x.Areas ?? []).ToList() : null;
            }

            // Without an initial value, the first parameter of REDUCE and SCAN gets the first item. It can be a reference.
            var hasPreviousResult = isReduce || XLHelper.FunctionComparer.Equals(node.Name, "SCAN");
            if (hasPreviousResult && itemArguments.Length > 1 && itemArguments[1].Areas is { } itemAreas)
                itemArguments[0] = new LocalDependency([.. itemArguments[0].Areas ?? [], .. itemAreas], null);

            var lambda = GetKnownLambda(context, functionNode);
            var result = VisitLambdaCall(context, lambda, itemArguments);

            // The first parameter of the lambda also gets the previous result, and it can be a different reference.
            if (hasPreviousResult && result is not null && !Covers(itemArguments[0].Areas, result))
            {
                itemArguments[0] = new LocalDependency([.. itemArguments[0].Areas ?? [], .. result], null);
                if (VisitLambdaCall(context, lambda, itemArguments) is { } nextResult)
                {
                    if (!Covers(itemArguments[0].Areas, nextResult))
                        context.AddAllCells();

                    result.AddRange(nextResult);
                }
            }

            if (result is not null)
                context.AddAreas(result);

            return isReduce ? result : null;

            static bool Covers(List<SheetArea>? areas, List<SheetArea> other)
            {
                return areas is not null && other.TrueForAll(area => areas.Exists(x => XLHelper.SheetComparer.Equals(x.Name, area.Name) && x.Area.Covers(area.Area)));
            }
        }

        /// <summary>
        /// Visit a function that is a value, e.g. <c>_xleta.SUM</c>. The formula can call it.
        /// </summary>
        private static void VisitFunction(DependenciesContext context, string function)
        {
            if (ReturnsUnknownReference(function))
                context.AddAllCells();

            AddSettings(context, function);
        }

        /// <summary>
        /// Get the name of the function if the part of the formula is a function as a value, e.g. <c>_xleta.SUM</c> or <c>SUM</c>.
        /// </summary>
        private static bool TryGetFunction(DependenciesContext context, ValueNode node, [NotNullWhen(true)] out string? function)
        {
            function = null;
            if (node is not NameNode { Prefix: null } name)
                return false;

            if (FunctionLambda.HasPrefix(name.Name))
                function = name.Name[FunctionLambda.Prefix.Length..];
            else if (!LocalNames<LocalDependency>.TryGetValue(context.LocalNames, name.Name, out _) && !TryGetName(context, name, out _, out _) && FunctionNames.IsFunction(name.Name))
                function = name.Name;

            return function is not null;
        }

        /// <summary>
        /// Visit the argument with the functions that another function calls. The arguments of the calls are values.
        /// </summary>
        private void VisitFunctions(DependenciesContext context, ValueNode node)
        {
            FormulaParser.EnsureSufficientStack();
            if (TryGetFunction(context, node, out _))
            {
                node.Accept(context, this);
                return;
            }

            // Each argument of HSTACK and VSTACK can be a function or have the labels of the functions.
            if (node is FunctionNode { Prefix: null } stack &&
                (XLHelper.FunctionComparer.Equals(stack.Name, "HSTACK") || XLHelper.FunctionComparer.Equals(stack.Name, "VSTACK")))
            {
                foreach (var parameter in stack.Parameters)
                    VisitFunctions(context, parameter);

                return;
            }

            if (node.Accept(context, this) is { } areas)
                context.AddAreas(areas);

            // A cell, a constant and the result of an operator can't be a function.
            if (node is ScalarNode or ArrayNode or BinaryNode || GetReferenceNode(context, node) is not null)
                return;

            var lambda = GetKnownLambda(context, node);
            var arguments = new LocalDependency[lambda?.Node.Parameters.Count ?? 0];
            System.Array.Fill(arguments, new LocalDependency(null, null));
            if (VisitLambdaCall(context, lambda, arguments) is { } resultAreas)
                context.AddAreas(resultAreas);
        }

        /// <summary>
        /// Visit a function whose result can be one of its arguments, or a part of it. Only the calculation knows which one,
        /// so all of them are the result.
        /// </summary>
        /// <param name="context">The context of the formula.</param>
        /// <param name="node">The function.</param>
        /// <param name="isResult">Can the argument be the result? The parameters are the index and the number of the arguments.</param>
        private List<SheetArea>? VisitResultFunction(DependenciesContext context, FunctionNode node, Func<int, int, bool> isResult)
        {
            // Initialize list as null to reduce allocations
            List<SheetArea>? resultReference = null;
            for (var i = 0; i < node.Parameters.Count; ++i)
            {
                var argReference = node.Parameters[i].Accept(context, this);
                if (argReference is null)
                    continue;

                if (!isResult(i, node.Parameters.Count))
                    context.AddAreas(argReference);
                else if (resultReference is not null)
                    resultReference.AddRange(argReference);
                else
                    resultReference = argReference;
            }

            return resultReference;
        }

        public List<SheetArea>? Visit(DependenciesContext context, LetNode node)
        {
            FormulaParser.EnsureSufficientStack();
            var outerNames = context.LocalNames;
            foreach (var (name, value) in node.Names)
                context.LocalNames = new LocalNames<LocalDependency>(context.LocalNames, name, GetLocalDependency(context, value));

            // The result can be a reference, e.g. LET(x,A1:A3,x).
            var result = node.Result.Accept(context, this);
            context.LocalNames = outerNames;
            return result;
        }

        public List<SheetArea>? Visit(DependenciesContext context, LambdaNode node)
        {
            // The call of the lambda visits the result.
            return null;
        }

        /// <summary>
        /// Get the dependencies of a value with a name. The formula depends on the value, even if nothing uses the name.
        /// </summary>
        private LocalDependency GetLocalDependency(DependenciesContext context, ValueNode value)
        {
            var areas = value.Accept(context, this);
            if (areas is not null)
                context.AddAreas(areas);

            return new LocalDependency(areas, GetKnownLambda(context, value));
        }

        /// <summary>
        /// Get the lambda that is the value of the node. It is <c>null</c> if the value is not a lambda, or if only a
        /// calculation can find it, e.g. <c>IF(A1,LAMBDA(x,x),LAMBDA(x,-x))</c>.
        /// </summary>
        private static KnownLambda? GetKnownLambda(DependenciesContext context, ValueNode node)
        {
            if (node is LambdaNode lambdaNode)
                return new KnownLambda(lambdaNode, context.LocalNames, context.NameScope);

            if (node is not NameNode nameNode || nameNode.Prefix?.File is not null)
                return null;

            if (nameNode.Prefix is null && LocalNames<LocalDependency>.TryGetValue(context.LocalNames, nameNode.Name, out var local))
                return local?.Lambda;

            if (!TryGetName(context, nameNode, out var definedName, out var scope) || context.Workbook.IsBlockedName(scope, definedName.Name))
                return null;

            if (!context.TryGetNameNode(definedName.RefersTo, out var formula))
                return KnownLambda.Unreadable;

            if (formula is LambdaNode nameLambda)
                return new KnownLambda(nameLambda, null, scope);

            // The name can be a different text for the name of a lambda. Two such names can refer to each other.
            if (formula is not NameNode || !context.VisitedNames.Add((scope, definedName.RefersTo)))
                return null;

            FormulaParser.EnsureSufficientStack();
            var (outerNames, outerScope) = (context.LocalNames, context.NameScope);
            (context.LocalNames, context.NameScope) = (null, scope);
            var lambda = GetKnownLambda(context, formula);
            (context.LocalNames, context.NameScope) = (outerNames, outerScope);
            context.VisitedNames.Remove((scope, definedName.RefersTo));
            return lambda;
        }

        private static bool IsLambdaCall(DependenciesContext context, FunctionNode node)
        {
            // The result of a function that the calculation doesn't have is #NAME?, also if a name has the same text.
            return !context.Workbook.CalcEngine.HasFunction(node.Name) && !FunctionNames.IsFunction(node.Name);
        }

        public List<SheetArea>? Visit(DependenciesContext context, LambdaCallNode node)
        {
            FormulaParser.EnsureSufficientStack();
            var arguments = GetArguments(context, node.Arguments);
            var functionAreas = node.Function.Accept(context, this);
            if (functionAreas is not null)
                context.AddAreas(functionAreas);

            return VisitLambdaCall(context, GetKnownLambda(context, node.Function), arguments);
        }

        private LocalDependency[] GetArguments(DependenciesContext context, IReadOnlyList<ValueNode> nodes)
        {
            var arguments = new LocalDependency[nodes.Count];
            for (var i = 0; i < arguments.Length; ++i)
                arguments[i] = GetLocalDependency(context, nodes[i]);

            return arguments;
        }

        private List<SheetArea>? VisitLambdaCall(DependenciesContext context, FunctionNode node)
        {
            var arguments = GetArguments(context, node.Parameters);
            if (node.Prefix?.File is not null)
                return null;

            // The visit of a name adds the name to the dependencies. The value of a lambda has no areas.
            var called = new NameNode(node.Prefix, node.Name);
            var isLocal = node.Prefix is null && LocalNames<LocalDependency>.TryGetValue(context.LocalNames, node.Name, out _);
            var isName = !isLocal && TryGetName(context, called, out _, out _);
            var calledAreas = called.Accept(context, this);
            if (calledAreas is not null)
                context.AddAreas(calledAreas);

            // Without a value with this name, the result is #NAME?.
            if (!isLocal && !isName)
                return null;

            return VisitLambdaCall(context, GetKnownLambda(context, called), arguments);
        }

        /// <param name="context">The context of the formula.</param>
        /// <param name="lambda">The lambda, or <c>null</c> if only a calculation can find it.</param>
        /// <param name="arguments">The dependencies of the arguments.</param>
        private List<SheetArea>? VisitLambdaCall(DependenciesContext context, KnownLambda? lambda, LocalDependency[] arguments)
        {
            if (lambda is null || ++context.VisitedLambdaCalls > MaxLambdaCalls)
            {
                context.AddAllCells();
                return null;
            }

            var parameters = lambda.Node.Parameters;
            if (arguments.Length < lambda.Node.RequiredCount || arguments.Length > parameters.Count)
                return null;

            // The value of an omitted parameter is blank.
            if (arguments.Length < parameters.Count)
                arguments = [.. arguments, .. Enumerable.Repeat(new LocalDependency(null, null), parameters.Count - arguments.Length)];

            foreach (var outerCall in context.LambdaCalls)
            {
                if (!outerCall.HasSameLambda(lambda))
                    continue;

                // The lambda calls itself. The outer call finds the dependencies, if its arguments have the same areas.
                if (outerCall.Covers(arguments))
                    outerCall.IsRecursive = true;
                else
                    context.AddAllCells();

                return null;
            }

            var (outerNames, outerScope) = (context.LocalNames, context.NameScope);
            var localNames = lambda.LocalNames;
            for (var i = 0; i < arguments.Length; ++i)
                localNames = new LocalNames<LocalDependency>(localNames, parameters[i], arguments[i]);

            var call = new LambdaCall(lambda, arguments);
            (context.LocalNames, context.NameScope) = (localNames, lambda.NameScope);
            context.LambdaCalls.Push(call);
            var result = lambda.Node.Result.Accept(context, this);
            context.LambdaCalls.Pop();
            (context.LocalNames, context.NameScope) = (outerNames, outerScope);

            // The result used the inner call as a value without areas. If the call gives a reference, this is not correct.
            if (call.IsRecursive && result is not null)
                context.AddAllCells();

            return result;
        }

        public List<SheetArea>? Visit(DependenciesContext context, NotSupportedNode node)
        {
            return null;
        }

        public List<SheetArea>? Visit(DependenciesContext context, ReferenceNode node)
        {
            var prefix = node.Prefix;
            string sheetName;
            if (prefix is not null)
            {
                // The file has the values of a different workbook. The dependency tree has only the cells of this workbook.
                if (prefix.File is not null)
                {
                    if (prefix.File.Numeric is { } number)
                        context.Dependencies.AddExternalBook(number);

                    return null;
                }

                // 3D reference depends on the area in each sheet.
                if (prefix.FirstSheet is not null && prefix.LastSheet is not null)
                {
                    var sheets = prefix.GetWorksheets(context.Workbook);
                    if (sheets is null)
                        return null;

                    var area = node.ReferenceArea.ToArea(context.FormulaArea.Area.FirstPoint);
                    return sheets.Select(sheet => new SheetArea(sheet.Name, area)).ToList();
                }

                sheetName = prefix.Sheet ?? throw new InvalidOperationException("Prefix doesn't contain sheet.");
            }
            else
            {
                sheetName = context.FormulaArea.Name;
            }

            var anchor = context.FormulaArea.Area.FirstPoint;
            var sheetRange = node.ReferenceArea.ToArea(anchor);
            return new List<SheetArea> { new(sheetName, sheetRange) };
        }

        public List<SheetArea>? Visit(DependenciesContext context, NameNode node)
        {
            // A name can refer to itself.
            FormulaParser.EnsureSufficientStack();

            if (node.Prefix?.File is { } file)
            {
                if (file.Numeric is { } number)
                    context.Dependencies.AddExternalBook(number);

                return null;
            }

            // The caller can change the list, so give it a copy.
            if (node.Prefix is null && LocalNames<LocalDependency>.TryGetValue(context.LocalNames, node.Name, out var local))
                return local?.Areas?.ToList();

            // The user can add a defined name or a table with the text of the function later, so also add the name.
            if (TryGetFunction(context, node, out var function))
                VisitFunction(context, function);

            var name = (node.Prefix?.Sheet ?? context.NameScope?.Name) is { } sheetName
                ? new XLName(sheetName, node.Name)
                : new XLName(node.Name);
            context.AddName(name);

            // Name is not found in the workbook, or the evaluation of a blocked name throws. Don't read the formula of
            // a blocked name, it can be malformed or a cycle.
            if (!TryGetName(context, node, out var definedName, out var scope) || context.Workbook.IsBlockedName(scope, definedName.Name))
                return null;

            if (!context.TryGetNameNode(definedName.RefersTo, out var formula))
                return null;

            // The formula of the name uses the name itself, e.g. the name `N` with the formula `N(1)+1`.
            if (!context.VisitedNames.Add((scope, definedName.RefersTo)))
            {
                context.AddAllCells();
                return null;
            }

            // The formula of the name does not see the names of LET and the parameters of LAMBDA.
            var (outerNames, outerScope) = (context.LocalNames, context.NameScope);
            (context.LocalNames, context.NameScope) = (null, scope);

            // If the formula returned a reference, propagate it, rather
            // than add to the context (required for `A1:name` ).
            var nameReferences = formula.Accept(context, this);
            (context.LocalNames, context.NameScope) = (outerNames, outerScope);
            context.VisitedNames.Remove((scope, definedName.RefersTo));
            return nameReferences;
        }

        /// <summary>
        /// Find a defined name. A name with the scope of the sheet is before a name with the scope of the workbook.
        /// </summary>
        private static bool TryGetName(DependenciesContext context, NameNode node, [NotNullWhen(true)] out XLDefinedName? definedName, out XLWorksheet? scope)
        {
            var sheetName = node.Prefix?.Sheet ?? context.NameScope?.Name ?? context.FormulaArea.Name;
            if (context.Workbook.TryGetWorksheet(sheetName, out XLWorksheet? sheet) &&
                sheet.DefinedNames.TryGetScopedValue(node.Name, out definedName))
            {
                scope = sheet;
                return true;
            }

            scope = null;
            return context.Workbook.DefinedNamesInternal.TryGetScopedValue(node.Name, out definedName);
        }

        public List<SheetArea>? Visit(DependenciesContext context, StructuredReferenceNode node)
        {
            // The file does not have the tables of a different workbook.
            if (node.Prefix is not null)
                return null;

            // Add the table also when the result is an error. A change of the tables can give a reference later.
            XLTable? table;
            var formulaPoint = context.FormulaArea.Area.FirstPoint;
            if (node.Table is not null)
            {
                context.Dependencies.AddTable(node.Table);
                if (!context.Workbook.TryGetTable(node.Table, out table))
                    return null;
            }
            else
            {
                context.Dependencies.HasTableOfCell = true;
                if (!context.Workbook.TryGetWorksheet(context.FormulaArea.Name, out XLWorksheet? sheet) || !sheet.Tables.TryGetTable(formulaPoint, out table))
                    return null;
            }

            if (!table.RangeAddress.IsValid)
                return null;

            // The calculation of the header row can give the name to a different column.
            var area = table.Area;
            var tableSheetName = table.Worksheet.Name;
            var headerRow = new SheetArea(tableSheetName, area.SliceFromTop(1));
            var usesHeaderRow = node.FirstColumn is not null && table.HasFieldNameFromFormula();

            if (!node.TryGetRows(table, formulaPoint.Row, out var firstRow, out var lastRow, out _))
            {
                // The error for a missing column is different from the error for missing rows. An operator can ignore the
                // area of the reference, but the formula always depends on the header row.
                if (usesHeaderRow)
                    context.AddAreas([headerRow]);

                return null;
            }

            var allColumns = new SheetArea(tableSheetName, new Area(firstRow, area.LeftColumn, lastRow, area.RightColumn));
            if (node.FirstColumn is null || node.LastColumn is null)
                return [allColumns];

            if (usesHeaderRow)
                return [allColumns, headerRow];

            // Without the column, the result is an error until the table changes.
            if (table.GetFieldIndexForCalculation(node.FirstColumn) is not { } firstIndex)
                return null;

            var isOneColumn = node.LastColumn == node.FirstColumn;
            if ((isOneColumn ? firstIndex : table.GetFieldIndexForCalculation(node.LastColumn)) is not { } lastIndex)
                return null;

            var firstColumn = area.LeftColumn + Math.Min(firstIndex, lastIndex);
            var lastColumn = area.LeftColumn + Math.Max(firstIndex, lastIndex);
            return [new SheetArea(tableSheetName, new Area(firstRow, firstColumn, lastRow, lastColumn))];
        }

        public List<SheetArea> Visit(DependenciesContext context, PrefixNode node)
        {
            throw new InvalidOperationException("Should never be called.");
        }

        public List<SheetArea> Visit(DependenciesContext context, FileNode node)
        {
            throw new InvalidOperationException("Should never be called.");
        }
    }
}
