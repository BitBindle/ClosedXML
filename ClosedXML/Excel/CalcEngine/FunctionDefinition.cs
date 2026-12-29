using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using ClosedXML.Excel.CalcEngine.Exceptions;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// Function definition class (keeps function name, parameter counts, and delegate).
    /// </summary>
    internal class FunctionDefinition
    {
        /// <summary>
        /// The argument for a blank value that is not an omitted argument. See <see cref="FunctionFlags.KeepsSingleValue"/>.
        /// </summary>
        private static readonly ScalarArray BlankArgument = new(ScalarValue.Blank, 1, 1);

        /// <summary>
        /// The largest <see cref="Array.ViewDepth"/> of a result. A read of an element needs the stack for each level.
        /// </summary>
        private const int MaxViewDepth = 100;

        private readonly CalcEngineFunction _function;

        private readonly FunctionFlags _flags;

        /// <summary>
        /// Can the function return more items than its largest argument? See <see cref="FunctionFlags.ReturnsArray"/>.
        /// </summary>
        public bool ReturnsArray => _flags.HasFlag(FunctionFlags.ReturnsArray);

        private readonly AllowRange _allowRanges;

        /// <summary>
        /// Which parameters of the function are marked. The values are indexes of the function parameters, starting from 0.
        /// Used to determine which arguments allow ranges and which don't.
        /// </summary>
        private readonly IReadOnlyCollection<int> _markedParams;

        public FunctionDefinition(int minParams, int maxParams, CalcEngineFunction function, FunctionFlags flags, AllowRange allowRanges, IReadOnlyCollection<int> markedParams)
        {
            if (allowRanges == AllowRange.None && markedParams.Any())
                throw new ArgumentException(nameof(markedParams));

            MinParams = minParams;
            MaxParams = maxParams;
            _allowRanges = allowRanges;
            _markedParams = markedParams;
            _function = function;
            _flags = flags;
        }

        public int MinParams { get; }

        public int MaxParams { get; }

        /// <summary>
        /// The first and the last index of the parameters that can be the result. Examples are the second and the third
        /// parameter of IF, and <c>if_not_found</c> of XLOOKUP. The parameters accept an array. If the function is calculated for each
        /// item of another argument, an item gets only the value at its position, e.g. <c>IF({TRUE;FALSE},{1;2},{3;4})</c>
        /// is <c>{1;4}</c>.
        /// </summary>
        public (int First, int Last)? ResultParameters { get; init; }

        /// <summary>
        /// Does an operator or a parameter for one value use only the first result of the function in a normal formula? Excel has this rule
        /// for functions that can return a reference, but not for <c>IFS</c> and <c>SWITCH</c>. See <see cref="FirstResultArray"/>.
        /// </summary>
        public bool HasOneResultForOperator { get; set; }

        /// <summary>
        /// A method that gets the index of the only argument that the function uses, from the value of the first argument. It returns
        /// <c>0</c> if the function uses no other argument. The value is <c>null</c> for a function that uses all arguments.
        /// </summary>
        public Func<CalcContext, ScalarValue, int>? ArgumentSelector { get; set; }

        /// <summary>
        /// Do an operator and a parameter for one value use all cells of a range that the function returns? Such a range has no implicit
        /// intersection in a normal formula. Excel has this rule for <c>TAKE</c>, but not for <c>TRIMRANGE</c>. See <see cref="UsesAllCells"/>.
        /// </summary>
        public bool HasAllCellsForOperator { get; set; }

        /// <summary>
        /// Does the function apply the implicit intersection to its argument itself? Then it gets a <see cref="FirstResultArray"/>, e.g.
        /// <c>SINGLE</c>, which is the operator <c>@</c> in a file.
        /// </summary>
        public bool IntersectsArgument { get; set; }

        /// <summary>
        /// Does the function use only the first lookup value in a normal formula, e.g. in <c>SUM(XLOOKUP({1;2},A1:A3,B1:B3))</c>?
        /// </summary>
        public bool UsesFirstLookupValue { get; set; }

        /// <summary>
        /// How the parameters that accept a range read an array of references.
        /// </summary>
        public ReferenceItems ReferenceItems { get; set; }

        /// <summary>
        /// Do the parameters that accept a range read all references of an array in a normal formula? The other
        /// functions read only the first one, e.g. <c>SUM</c>.
        /// </summary>
        public bool ReadsAllReferences { get; set; }

        /// <summary>
        /// How the parameters that accept a range read the arrays of an array.
        /// </summary>
        public NestedArrayItems NestedArrayItems { get; set; }

        /// <summary>
        /// Does the function use only the first value of a <see cref="GroupResultArray"/> in all arguments of a normal formula? Other
        /// functions use all values in an argument of e.g. <c>SUMPRODUCT</c>.
        /// </summary>
        public bool UsesFirstValueOfGroup { get; set; }

        /// <summary>
        /// The index of the first parameter with the rule of <see cref="ReferenceItems"/>. The parameters before it read each
        /// reference as <c>#VALUE!</c>, e.g. the first reference of <c>AGGREGATE</c>.
        /// </summary>
        public int FirstReferenceItems { get; set; }

        /// <summary>
        /// The index of the last parameter with the rule of <see cref="ReferenceItems"/>, e.g. <c>0</c> for <c>FREQUENCY</c>.
        /// </summary>
        public int LastReferenceItems { get; set; } = int.MaxValue;

        /// <summary>
        /// Does the last argument ignore the references and the arrays of an array, as it ignores a text? The other arguments have the
        /// rule of <see cref="ReferenceItems"/>, e.g. the first argument of <c>COVAR</c>.
        /// </summary>
        public bool IgnoresLastReferenceItems { get; set; }

        /// <summary>
        /// Is the last argument of an even number of arguments one of the <see cref="ResultParameters"/>? It is the default
        /// result of SWITCH. With one more argument, the same parameter is a value for the comparison.
        /// </summary>
        public bool HasDefaultResult { get; init; }

        /// <summary>
        /// Do the <see cref="ResultParameters"/> accept only one value, when the function is calculated for more than one
        /// item of another argument? Then a larger range or array is <c>#VALUE!</c>, e.g. <c>XLOOKUP({1;9},{1;2},{3;4},{5;6})</c> is
        /// <c>{3;#VALUE!}</c>. In a normal formula, the first item of the result still uses the first value of the array.
        /// </summary>
        public bool HasSingleResults { get; init; }

        /// <summary>
        /// The index of the parameter of a single value that does not accept a reference to more than one cell, e.g. the
        /// field of <c>DSUM</c>. Such a reference has no implicit intersection and no calculation for each cell.
        /// </summary>
        public int? CellParameter { get; init; }

        /// <summary>
        /// Do the parameters of a single value refuse a reference to more than one cell? Such an argument is
        /// <c>#VALUE!</c>, also in an array formula, e.g. <c>EDATE(A1:A3,1)</c>. An array has a result for each item, e.g.
        /// <c>EDATE(A1:A3+0,1)</c>.
        /// </summary>
        public bool RefusesRanges { get; set; }

        /// <summary>
        /// The index of a parameter with implicit intersection in a function that <see cref="RefusesRanges"/>.
        /// </summary>
        public int? IntersectedParameter { get; set; }

        /// <summary>
        /// The index of a parameter of a single value that keeps an array, e.g. the column number of <c>VLOOKUP</c>. The array
        /// does not cause a calculation for each item. The function reads all items of the array. In a normal formula, it
        /// reads only the first item, and a reference still has implicit intersection.
        /// </summary>
        public int? WholeArrayParameter { get; set; }

        /// <summary>
        /// The index of a parameter that reads a range with implicit intersection, also in an array formula, e.g. the match
        /// type of <c>MATCH</c>. A range without an intersection and a cell without a number are <c>#REF!</c>.
        /// </summary>
        public int? IntersectedRangeParameter { get; set; }

        /// <summary>
        /// Do ranges have implicit intersection in the normal formula of a cell, e.g. in <c>SUMPRODUCT(TRANSPOSE(A1:A3*1))</c>?
        /// An array of constants does not change. A formula without a cell has no implicit intersection.
        /// </summary>
        public bool IntersectsInNormalFormula { get; set; }

        /// <summary>
        /// The error that replaces a range of sheets in a parameter that accepts a range, e.g. <c>N(Jan:Mar!A1)</c>. It is
        /// <c>null</c>, if the function reads the range of sheets or finds the error.
        /// </summary>
        public XLError? SheetRangeError { get; set; }

        /// <summary>
        /// Is the error for a range of sheets that is the result of a function <c>#VALUE!</c>, also in a normal formula? An example is
        /// <c>SORT(IF(TRUE,Jan:Mar!A1))</c>.
        /// </summary>
        public bool HasValueErrorForSheetRangeResult { get; set; }

        /// <summary>
        /// Does the function give <c>#VALUE!</c> for cells of a different workbook in a parameter that accepts a range?
        /// </summary>
        public bool RefusesExternalReferences { get; set; }

        /// <summary>
        /// The index of the parameter that accepts one or more functions, e.g. <c>GROUPBY(A1:A9,B1:B9,HSTACK(SUM,COUNT))</c>.
        /// It is <see cref="LastParameter"/>, if the last argument is the function, e.g. <c>MAP(A1:A9,B1:B9,LAMBDA(x,y,x*y))</c>.
        /// </summary>
        public int? LambdaParameter { get; init; }

        /// <summary>
        /// The value of <see cref="LambdaParameter"/> for the last argument.
        /// </summary>
        internal const int LastParameter = -1;

        /// <summary>
        /// Is the argument the function that this function calls?
        /// </summary>
        public bool IsLambdaParameter(int paramIndex, int argCount) => paramIndex == (LambdaParameter == LastParameter ? argCount - 1 : LambdaParameter);

        /// <summary>
        /// Do the ranges in the arguments have implicit intersection? See <see cref="IntersectsInNormalFormula"/>. The body of a
        /// <c>LAMBDA</c> in a normal formula also has it.
        /// </summary>
        public bool HasIntersectedArguments(CalcContext ctx) => IntersectsInNormalFormula && ctx.HasFormulaAddress && !ctx.IsArrayFormula;

        /// <summary>
        /// Is the argument of the parameter evaluated as an array, even in a normal formula? See <see cref="FunctionFlags.ArrayParameters"/>.
        /// </summary>
        public bool IsArrayParameter(int paramIndex, int argCount) => _flags.HasFlag(FunctionFlags.ArrayParameters) && !IsParameterSingleValue(paramIndex, argCount);

        /// <summary>
        /// Does the parameter have a result for each cell of a range, if the range has no implicit intersection? See
        /// <see cref="HasAllCellsForOperator"/>. A function that refuses a range also refuses it here. A function that uses only the first item
        /// of an array, e.g. <c>INDEX</c>, keeps the implicit intersection.
        /// </summary>
        public bool UsesAllCells(int paramIndex, int argCount)
        {
            return HasResultForEachItem(paramIndex, argCount) && !RefusesRanges && !_flags.HasFlag(FunctionFlags.UsesFirstItem) &&
                   !(UsesFirstLookupValue && paramIndex == 0) && paramIndex != IntersectedRangeParameter && paramIndex != CellParameter;
        }

        /// <summary>
        /// Is the argument the blank result of a function, e.g. of <c>IF(TRUE,)</c>? A blank cell is a reference.
        /// </summary>
        public static bool IsBlankResult(AnyValue argument) => argument.TryPickArray(out var array) && array == BlankArgument;

        /// <summary>
        /// Get the argument of the function for a result of the argument expression. Only the caller knows if the
        /// formula omits the argument.
        /// </summary>
        public AnyValue GetArgument(AnyValue value, bool isOmitted)
        {
            return value.IsBlank && !isOmitted && _flags.HasFlag(FunctionFlags.KeepsSingleValue) ? BlankArgument : value;
        }

        /// <param name="ctx">The context of the formula.</param>
        /// <param name="args">The arguments.</param>
        /// <param name="isFunctionValue">Is the function a value, e.g. <c>f</c> in <c>LET(f,TRANSPOSE,SUM(f(A1:A3)))</c>? Such a function
        /// does not have the rule of <see cref="IntersectsInNormalFormula"/>.</param>
        public AnyValue CallFunction(CalcContext ctx, Span<AnyValue> args, bool isFunctionValue = false)
        {
            ReadFirstValuesOfGroupResults(args);
            ReadFunctions(ctx, args);

            // The first reference of an array can be a range that the function refuses.
            ReadReferences(ctx, args);
            ReplaceRefusedReferences(ctx, args);
            IntersectRange(ctx, args, isFunctionValue);
            if (HasLargeCellArgument(args))
                return XLError.IncompatibleValue;

            if (ctx.UseImplicitIntersection)
                IntersectArguments(ctx, args);

            if (UsesFirstLookupValue && ctx.HasFormulaAddress && args[0].TryPickArray(out var lookupValues) && !IsArrayOfGroup(args[0]))
                args[0] = GetArgument(GetFirstItem(lookupValues), isOmitted: false);

            if (HasOneResultForOperator && ResultParameters is not null && ctx.UseImplicitIntersection && ctx.HasFormulaAddress && HasRangeResult(args) && HasMultiValueScalarArgument(args) && !HasGroupResult(ctx, args))
                return CallForRanges(ctx, args);

            // An array has a result for each item, also in a normal formula, e.g. SUM(COUNTIF(A1:A3,{"a","b"})). But INDEX uses only
            // the first item. VLOOKUP and HLOOKUP also do this, if the column number or the row number is an array.
            return Call(ctx, args, callItems: !_flags.HasFlag(FunctionFlags.UsesFirstItem) && !HasWholeArray(args));
        }

        private bool HasRangeResult(Span<AnyValue> args)
        {
            for (var i = 0; i < args.Length; ++i)
            {
                if (IsResultParameter(i) && args[i].TryPickReference(out var reference, out _) && !reference.IsSingleCell())
                    return true;
            }

            return false;
        }

        private AnyValue CallForRanges(CalcContext ctx, Span<AnyValue> args)
        {
            // The call for all items changes its arguments.
            var arguments = args.ToArray();
            var firstArguments = args.ToArray();
            for (var i = 0; i < args.Length; ++i)
            {
                if (HasResultForEachItem(i, args.Length) && args[i].TryPickArray(out var array))
                    firstArguments[i] = GetArgument(GetFirstItem(array), isOmitted: false);
            }

            return new FirstResultArray(() => Call(ctx, arguments, callItems: true), CallForFirst);

            AnyValue CallForFirst()
            {
                // An omitted argument, a blank cell and a blank item stay blank, e.g. in IF({TRUE;TRUE},Z:Z)&"|".
                var first = Call(ctx, firstArguments, callItems: true);
                if (first.IsLambda)
                    return XLError.Calculation;

                return first.TryPickArray(out var array) ? array[0, 0].ToAnyValue() : first.ImplicitIntersection(ctx);
            }
        }

        private static AnyValue GetFirstItem(Array array) => array[0, 0].ToAnyValue();

        /// <summary>
        /// Is the argument of the <see cref="WholeArrayParameter"/> an array or a range? An array of one item is also an array.
        /// </summary>
        private bool HasWholeArray(Span<AnyValue> args)
        {
            if (!(WholeArrayParameter < args.Length))
                return false;

            // The function reads a cell only if it finds the lookup value.
            var arg = args[WholeArrayParameter.Value];
            return arg.TryPickReference(out var reference, out _)
                ? reference.Areas.Count == 1 && !reference.IsSingleCell()
                : !arg.IsScalarType;
        }

        /// <summary>
        /// Evaluate the function with array formula semantic.
        /// </summary>
        /// <inheritdoc cref="CallFunction"/>
        public AnyValue CallAsArray(CalcContext ctx, Span<AnyValue> args, bool isFunctionValue = false)
        {
            ReadFirstValuesOfGroups(args, ctx.UsesFirstValueOfGroup || (UsesFirstValueOfGroup && ctx.IntersectsArrayOfGroup));

            ReadFirstValuesOfGroupResults(args);
            ReadFunctions(ctx, args);
            ReadReferences(ctx, args);
            ReplaceRefusedReferences(ctx, args);
            IntersectRange(ctx, args, isFunctionValue);
            return Call(ctx, args, callItems: true);
        }

        /// <summary>
        /// Change an array that can have functions to one value for the <see cref="LambdaParameter"/>, e.g. for <c>GROUPBY</c>.
        /// </summary>
        private void ReadFunctions(CalcContext ctx, Span<AnyValue> args)
        {
            for (var i = 0; LambdaParameter is not null && i < args.Length; ++i)
            {
                ref var arg = ref args[i];
                if (!IsLambdaParameter(i, args.Length) || !arg.TryPickArray(out var array) || !NestedArray.ContainsLambda(array, ctx))
                    continue;

                arg = LambdaArray.TryGet(arg, out var lambda) ? lambda : new FunctionTable(array);
            }
        }

        /// <summary>
        /// Replace the results for the array of a group with the first result, e.g. for <c>IFERROR</c>.
        /// </summary>
        private void ReadFirstValuesOfGroupResults(Span<AnyValue> args)
        {
            if (!UsesFirstValueOfGroup)
                return;

            foreach (ref var arg in args)
                arg = GroupItemResults.ToFirstValue(arg);
        }

        /// <summary>
        /// Replace each array of a group with its first value, if the parameter has one value.
        /// </summary>
        /// <param name="args">The arguments.</param>
        /// <param name="usesFirstValue">Does the formula use only the first value of each array of a group?</param>
        private void ReadFirstValuesOfGroups(Span<AnyValue> args, bool usesFirstValue)
        {
            // These functions have a result for each value of the array of a group, also in a normal formula.
            if (RefusesRanges)
                return;

            for (var i = 0; i < args.Length; ++i)
            {
                if (!IsItemParameter(i, args.Length) || !args[i].TryPickArray(out var array))
                    continue;

                if (array is GroupResultArray group && (usesFirstValue || group.ShowsFirstValue))
                    args[i] = GroupResultArray.ToFirstValue(args[i]);
            }
        }

        /// <summary>
        /// Replace the arrays of references, if the function does not calculate a result for each reference.
        /// </summary>
        private void ReadReferences(CalcContext ctx, Span<AnyValue> args)
        {
            for (var i = 0; i < args.Length; ++i)
            {
                ref var arg = ref args[i];
                if (!arg.TryPickArray(out var array) || !array.HasReferences)
                    continue;

                if (NestedArray.ContainsArray(array, ctx))
                {
                    arg = ReadNestedArrays(ctx, args, i, array);
                    if (!arg.TryPickArray(out array))
                        continue;
                }

                var items = GetReferenceItems(i, args.Length);
                if (items is ReferenceItems.Each or ReferenceItems.EachInArrayFormula && NestedArray.ContainsLambda(array, ctx) && !array.ContainsReference(ctx))
                {
                    // An array of functions and values has no reference, so it is a usual array for a function such as COUNTIF.
                    arg = ReferencesArray.Read(array, ReferenceItems.Text, ctx);
                    continue;
                }

                if (items == ReferenceItems.Each || (items == ReferenceItems.EachInArrayFormula && ctx.IsArrayFormula))
                    continue;

                // The value of an item is #VALUE!, so there is no other array for it. A normal formula can also get a view of the references,
                // e.g. from a function that a LAMBDA calls. It reads all items of the view.
                if (!ctx.IsArrayFormula && !(ReadsAllReferences && !IsParameterSingleValue(i, args.Length)) && array is ReferencesArray)
                    arg = array.GetItem(0, 0);
                else if (IsResultParameter(i) && !HasMultiValueScalarArgument(args))
                    continue; // The result is the complete argument.
                else if (items is not (ReferenceItems.ValueError or ReferenceItems.EachInArrayFormula))
                    arg = ReferencesArray.Read(array, items, ctx);
            }
        }

        /// <summary>
        /// Replace the arrays that are items of an argument with the values that the function reads.
        /// </summary>
        private AnyValue ReadNestedArrays(CalcContext ctx, Span<AnyValue> args, int paramIndex, Array array)
        {
            // The function calculates a result for each item.
            var items = GetReferenceItems(paramIndex, args.Length);
            if (HasResultForEachItem(paramIndex, args.Length) || items is ReferenceItems.Each or ReferenceItems.EachInArrayFormula)
                return NestedArray.ReadFirstValues(array, ctx);

            if (NestedArrayItems == NestedArrayItems.AllValues)
            {
                try
                {
                    return NestedArray.ReadAllValues(array, ctx);
                }
                catch (ArrayTooLargeException)
                {
                    return XLError.NumberInvalid;
                }
            }

            // A function that moves items keeps all of them, e.g. INDEX.
            if (NestedArrayItems != NestedArrayItems.NotAvailableError && items is not (ReferenceItems.Text or ReferenceItems.NumberError or ReferenceItems.NotAvailableError))
                return array;

            // The other functions have a value for an array. A lambda is an error for them.
            array = NestedArray.ReadLambdas(array, ctx);
            if (!NestedArray.ContainsArray(array, ctx))
                return array;

            // FREQUENCY uses only the bins before the first array.
            if (NestedArrayItems == NestedArrayItems.NotAvailableError)
                return paramIndex <= LastReferenceItems ? GetOtherError(ctx, args) ?? XLError.NoValueAvailable : NestedArray.ReadValuesBeforeArray(array, ctx);

            return items switch
            {
                ReferenceItems.Text => NestedArray.Replace(array, string.Empty, ctx),
                ReferenceItems.NumberError => NestedArray.Replace(array, XLError.NumberInvalid, ctx),
                _ => NestedArray.Replace(array, XLError.NoValueAvailable, ctx),
            };
        }

        /// <summary>
        /// Get the first error of the arguments that is not the value of an array or of a reference in an array. A text argument that
        /// is not a number is also an error, and a lambda in an array too.
        /// </summary>
        private static XLError? GetOtherError(CalcContext ctx, Span<AnyValue> args)
        {
            foreach (var arg in args)
            {
                if (arg.TryPickScalar(out var scalar, out _))
                {
                    if (!scalar.ToNumber(ctx).TryPickT0(out _, out var error))
                        return error;
                }
                else if (arg.TryPickArray(out var array) && array.HasReferences)
                {
                    for (var row = 0; row < array.Height; ++row)
                    {
                        ctx.ThrowIfCancelled();
                        for (var column = 0; column < array.Width; ++column)
                        {
                            var item = array.GetItem(row, column);
                            if (item.IsLambda)
                                return XLError.Calculation;

                            if (item.TryPickError(out var error))
                                return error;
                        }
                    }
                }
                else
                {
                    foreach (var value in ctx.GetNonBlankValues(arg))
                    {
                        if (value.TryPickError(out var error))
                            return error;
                    }
                }
            }

            return null;
        }

        /// <summary>
        /// Does the function calculate a result for each reference of the argument?
        /// </summary>
        private bool HasResultForEachReference(int paramIndex, Span<AnyValue> args)
        {
            return args[paramIndex].TryPickArray(out var array) &&
                   array.HasReferences &&
                   GetReferenceItems(paramIndex, args.Length) is ReferenceItems.Each or ReferenceItems.EachInArrayFormula;
        }

        private ReferenceItems GetReferenceItems(int paramIndex, int argCount)
        {
            if (IgnoresLastReferenceItems && paramIndex == argCount - 1)
                return ReferenceItems.Text;

            if (paramIndex < FirstReferenceItems || paramIndex > LastReferenceItems)
                return ReferenceItems.ValueError;

            // Only one kind also applies to a parameter of one value, e.g. the third parameter of LINEST.
            return ReferenceItems != ReferenceItems.OneCell && IsParameterSingleValue(paramIndex, argCount) ? ReferenceItems.ValueError : ReferenceItems;
        }

        private AnyValue Call(CalcContext ctx, Span<AnyValue> args, bool callItems)
        {
            // Only a direct use of CHOOSE or IF has implicit intersection, but a function such as TAKE or IF can return its argument. A call
            // for one item does not need the items of an argument that it does not select, e.g. in IF(FALSE,CHOOSE({1;1},A:A),1).
            var usesAllResults = callItems && HasMultiValueScalarArgument(args);
            for (var i = 0; i < args.Length; ++i)
            {
                if (usesAllResults || !(IntersectsArgument || IsResultParameter(i)))
                    args[i] = FirstResultArray.ToAll(args[i]);
            }

            try
            {
                return FirstResultArray.ToAll(callItems ? CallItems(ctx, args) : Invoke(ctx, args));
            }
            catch (ArrayTooLargeException)
            {
                return XLError.NumberInvalid;
            }
        }

        private AnyValue CallItems(CalcContext ctx, Span<AnyValue> args)
        {
            if (_flags.HasFlag(FunctionFlags.ReturnsArray) && _allowRanges == AllowRange.All && !HasMultiValueScalarArgument(args))
            {
                return Invoke(ctx, args);
            }

            if (HasLargeCellArgument(args))
                return XLError.IncompatibleValue;

            // Without a multi-value argument of a scalar parameter, there is nothing to calculate per item and
            // the result can stay a reference or an array, e.g. INDEX(A1:B3,0,1).
            if (!HasMultiValueScalarArgument(args))
            {
                return Invoke(ctx, args);
            }

            ctx.HasArrayOperation |= !HasOnlyArraysOfGroups(args);
            var isGroupResult = HasGroupResult(ctx, args);

            if (HasSingleResults && HasManyItems(args))
                RejectLargeResults(ctx, args);

            // Step 1: For scalar parameters of function, determine maximum size of scalar
            // parameters from argument arrays
            var (totalRows, totalColumns) = GetScalarArgsMaxSize(args, countResults: true);

            var keepsSingleValue = _flags.HasFlag(FunctionFlags.KeepsSingleValue);
            var isOmitted = keepsSingleValue ? new bool[args.Length] : [];
            for (var i = 0; i < isOmitted.Length; ++i)
                isOmitted[i] = args[i].IsBlank;

            // Step 2: Normalize arguments. Single params are converted to array of same size, multi params are converted from scalars
            for (var i = 0; i < args.Length; ++i)
            {
                ref var arg = ref args[i];

                // Each item reads the complete array, e.g. the column numbers of VLOOKUP({1,2},A1:C3,E1:E2).
                if (i == WholeArrayParameter && !arg.TryPickSingleOrMultiValue(out _, out var wholeArray, ctx))
                {
                    arg = new CheckedArray(wholeArray);
                    continue;
                }

                // A range parameter keeps a reference, e.g. the range of COUNTIF(A1:A3,A1:A3).
                if (!IsItemParameter(i, args.Length) && arg.IsReference)
                    continue;

                // The only item of an array can be a lambda.
                if (IsItemParameter(i, args.Length) && LambdaArray.TryGet(arg, out var lambda))
                    arg = lambda;

                // Each item gets the lambda, not its error value.
                if (arg.IsLambda || HasResultForEachReference(i, args))
                    continue;

                // A single value has no array.
                arg.TryPickSingleOrMultiValue(out var single, out var multi, ctx);
                if (IsItemParameter(i, args.Length))
                {
                    arg = multi is null
                        ? new ScalarArray(single, totalColumns, totalRows)
                        : multi.Broadcast(totalRows, totalColumns);
                }
                else if (multi is not null)
                {
                    arg = multi;
                }
                else if (!keepsSingleValue)
                {
                    // 18.17.2.4 When a function expects a multi-valued argument but a single-valued
                    // expression is passed, that single-valued argument is treated as a 1x1 array.
                    // If there is an error as a single value, e.g. reference to a single cell, the SUMIF behaves
                    // as it was converted to 1x1 array and doesn't return error, just because it found an error.
                    // Ergo: for ranges, we don't immediately return error, just because range parameter contains an error
                    arg = new ScalarArray(single, 1, 1);
                }
            }

            // Step 3: For each item in total array, calculate function
            var items = args.ToArray();

            // The recorded results of Excel for IF, IFS and SWITCH have no blank item. XLOOKUP has no recorded result.
            var hasBlankItems = ResultParameters is null || HasSingleResults;
            if (_flags.HasFlag(FunctionFlags.ReturnsReferences))
            {
                var references = ctx.AllocateArray<AnyValue>(totalRows, totalColumns);
                for (var row = 0; row < totalRows; ++row)
                {
                    for (var column = 0; column < totalColumns; ++column)
                        references[row, column] = InvokeForItem(row, column);
                }

                return new ReferencesArray(references);
            }

            var results = Array.CreateRows(totalRows, totalColumns, GetDistinctHeight(), (result, row) =>
            {
                for (var column = 0; column < totalColumns; ++column)
                {
                    var itemResult = InvokeForItem(row, column);
                    if (itemResult.IsLambda)
                    {
                        // The result of this calculation has only values.
                        result[row, column] = XLError.Calculation;
                        continue;
                    }

                    // Even if function returns an array, only the top-left value of array is used
                    // as a result for the item, per tests with FILTERXML.
                    result[row, column] = itemResult.TryPickSingleOrMultiValue(out var scalarResult, out var arrayResult, ctx)
                        ? scalarResult
                        : ReferencesArray.GetValueOrFirstCell(arrayResult, 0, 0, ctx);
                    if (!hasBlankItems && result[row, column].IsBlank)
                        result[row, column] = 0;
                }
            }, ctx);
            return isGroupResult ? new GroupItemResults(results) : results;

            AnyValue InvokeForItem(int row, int column)
            {
                // One item can need a long time, and an array can have all its items in one row.
                ctx.ThrowIfCancelled();
                var itemArg = new AnyValue[items.Length];
                for (var i = 0; i < itemArg.Length; ++i)
                {
                    ref var arg = ref items[i];
                    if (HasResultForEachReference(i, items))
                    {
                        var reference = ReferencesArray.GetItemOfCall(arg.GetArray(), row, column);
                        if (IsRefusedExternalReference(reference))
                            itemArg[i] = XLError.IncompatibleValue;
                        else if (reference.IsBlank)
                            itemArg[i] = BlankArgument; // A function reads a blank value as an omitted argument.
                        else
                            itemArg[i] = IsRefusedSheetRange(reference) ? GetSheetRangeError(ctx) : reference;

                        continue;
                    }

                    if (!IsItemParameter(i, items.Length) || arg.IsLambda)
                    {
                        itemArg[i] = arg;
                        continue;
                    }

                    var array = arg.GetArray();
                    if (array.HasReferences && array.GetItem(row, column) is { IsLambda: true } function)
                    {
                        itemArg[i] = function;
                        continue;
                    }

                    var item = array[row, column];
                    itemArg[i] = keepsSingleValue && item.IsBlank && !isOmitted[i]
                        ? new ScalarArray(item, 1, 1)
                        : item.ToAnyValue();
                }

                return Invoke(ctx, itemArg);
            }

            int GetDistinctHeight()
            {
                // Each item has its own random number, also for the same arguments. A lambda can also have random numbers.
                if (_flags.HasFlag(FunctionFlags.Volatile) || LambdaParameter is not null)
                    return totalRows;

                var height = 0;
                for (var i = 0; i < items.Length; ++i)
                {
                    if (HasResultForEachReference(i, items))
                        return totalRows;

                    if (IsItemParameter(i, items.Length) && !items[i].IsLambda)
                        height = Math.Max(height, items[i].GetArray().DistinctHeight);
                }

                return height;
            }
        }

        /// <summary>
        /// Call the function. A cell can't have a value that is not a finite number, so such a result is <c>#NUM!</c>. A
        /// lambda that calls itself can make a view of a view many times, so such a result is a copy.
        /// </summary>
        private AnyValue Invoke(CalcContext ctx, Span<AnyValue> args)
        {
            var result = _function(ctx, args);
            if (result.TryPickArray(out var array) && array.ViewDepth > MaxViewDepth)
                return array.Copy(ctx);

            return result.TryPickScalar(out var scalar, out _) && scalar.IsNumber && !double.IsFinite(scalar.GetNumber())
                ? XLError.NumberInvalid
                : result;
        }

        private static bool IsArrayOfGroup(AnyValue value) => value.TryPickArray(out var array) && array is GroupResultArray;

        /// <summary>
        /// Is the result a <see cref="GroupItemResults"/>, if all arrays of the arguments are arrays of a group?
        /// </summary>
        private bool HasGroupResult(CalcContext ctx, Span<AnyValue> args)
        {
            for (var i = 0; i < args.Length; ++i)
            {
                if (!IsItemParameter(i, args.Length) || !args[i].TryPickArray(out var array))
                    continue;

                if (array is GroupItemResults ? ctx.KeepsGroupItemResults : RefusesRanges && array is GroupResultArray && ctx.HasGroupItemResultsOfToolPak)
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Are all arguments with more than one value, for a parameter of one value, arrays of a group?
        /// </summary>
        private bool HasOnlyArraysOfGroups(Span<AnyValue> args)
        {
            for (var i = 0; i < args.Length; ++i)
            {
                if (!IsItemParameter(i, args.Length) || args[i].IsLambda || args[i].TryPickScalar(out _, out _))
                    continue;

                var isOneValue = args[i].TryPickArray(out var array)
                    ? array == BlankArgument || array is GroupResultArray or GroupItemResults
                    : args[i].TryPickReference(out var reference, out _) && reference.IsSingleCell();
                if (!isOneValue)
                    return false;
            }

            return true;
        }

        private void IntersectArguments(CalcContext ctx, Span<AnyValue> args)
        {
            for (var i = 0; i < args.Length; ++i)
            {
                if (IsParameterSingleValue(i, args.Length) && !(RefusesRanges && IsArrayOfGroup(args[i])))
                {
                    // The first item of an array can be blank. This is not an omitted argument.
                    args[i] = GetArgument(args[i].ImplicitIntersection(ctx), isOmitted: args[i].IsBlank);
                }
            }
        }

        /// <summary>
        /// Replace the ranges of <see cref="IntersectsInNormalFormula"/> and <see cref="IntersectedRangeParameter"/> with a cell.
        /// </summary>
        private void IntersectRange(CalcContext ctx, Span<AnyValue> args, bool isFunctionValue)
        {
            if (!isFunctionValue && HasIntersectedArguments(ctx))
            {
                foreach (ref var item in args)
                    item = item.ImplicitIntersection(ctx);
            }

            if (!(IntersectedRangeParameter < args.Length))
                return;

            ref var arg = ref args[IntersectedRangeParameter.Value];
            if (!arg.TryPickReference(out var reference, out _))
                return;

            if (!reference.IsSingleCell())
            {
                if (!ctx.HasFormulaAddress)
                    return;

                arg = arg.ImplicitIntersection(ctx);
            }

            if (arg.TryPickSingleOrMultiValue(out var value, out _, ctx) && !value.ToNumber(ctx).TryPickT0(out _, out _))
                arg = XLError.CellReference;
        }

        private void ReplaceRefusedReferences(CalcContext ctx, Span<AnyValue> args)
        {
            if (!RefusesRanges && !RefusesExternalReferences && SheetRangeError is null)
                return;

            for (var i = 0; i < args.Length; ++i)
            {
                if (!args[i].TryPickReference(out var reference, out _))
                    continue;

                var isSingleValue = IsParameterSingleValue(i, args.Length);
                if (!isSingleValue && IsRefusedExternalReference(args[i]))
                    args[i] = XLError.IncompatibleValue;

                if (reference.IsSingleCell())
                    continue;

                if (isSingleValue)
                {
                    if (RefusesRanges && i != IntersectedParameter)
                        args[i] = XLError.IncompatibleValue;
                }
                else if (IsRefusedSheetRange(args[i]))
                {
                    args[i] = reference.IsFunctionResult ? GetSheetRangeError(ctx) : SheetRangeError!.Value;
                }
            }
        }

        private bool IsRefusedExternalReference(in AnyValue value)
        {
            return RefusesExternalReferences && value.TryPickReference(out var reference, out _) && reference.IsExternal;
        }

        private bool IsRefusedSheetRange(in AnyValue value)
        {
            return SheetRangeError is not null && value.TryPickReference(out var reference, out _) && reference.IsThreeDimensional;
        }

        /// <summary>
        /// Get the error for a range of sheets that is the result of a function. An array formula has a different error.
        /// </summary>
        private XLError GetSheetRangeError(CalcContext ctx) => ctx.IsArrayFormula || HasValueErrorForSheetRangeResult ? XLError.IncompatibleValue : SheetRangeError!.Value;

        private bool HasLargeCellArgument(Span<AnyValue> args)
        {
            return CellParameter < args.Length &&
                   args[CellParameter.Value].TryPickReference(out var reference, out _) &&
                   !reference.IsSingleCell();
        }

        private bool HasManyItems(Span<AnyValue> args)
        {
            for (var i = 0; i < args.Length; ++i)
            {
                if (HasResultForEachItem(i, args.Length) && !IsResultParameter(i) && args[i].GetArraySize() != (1, 1))
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Replace each larger result with <c>#VALUE!</c>. In a normal formula, the first item still gets the first value.
        /// </summary>
        private void RejectLargeResults(CalcContext ctx, Span<AnyValue> args)
        {
            var (rows, columns) = ctx.IsArrayCalculation ? (0, 0) : GetScalarArgsMaxSize(args, countResults: false);
            for (var i = 0; i < args.Length; ++i)
            {
                ref var arg = ref args[i];
                if (!IsResultParameter(i) || arg.IsLambda || arg.GetArraySize() == (1, 1))
                    continue;

                if (ctx.IsArrayCalculation)
                {
                    arg = XLError.IncompatibleValue;
                    continue;
                }

                arg.TryPickSingleOrMultiValue(out _, out var values, ctx);
                var results = ctx.AllocateArray<ScalarValue>(rows, columns);
                foreach (ref var result in MemoryMarshal.CreateSpan(ref results[0, 0], results.Length))
                    result = XLError.IncompatibleValue;

                results[0, 0] = values![0, 0];
                arg = new ConstArray(results);
            }
        }

        private (int Rows, int Columns) GetScalarArgsMaxSize(Span<AnyValue> args, bool countResults)
        {
            var maxRows = 1;
            var maxColumns = 1;
            for (var i = 0; i < args.Length; ++i)
            {
                ref var arg = ref args[i];
                if (HasResultForEachItem(i, args.Length) || (countResults && IsResultParameter(i)) || HasResultForEachReference(i, args))
                {
                    var (argRows, argColumns) = arg.GetArraySize();
                    maxRows = Math.Max(maxRows, argRows);
                    maxColumns = Math.Max(maxColumns, argColumns);
                }
            }

            return (maxRows, maxColumns);
        }

        private bool HasMultiValueScalarArgument(Span<AnyValue> args)
        {
            for (var i = 0; i < args.Length; ++i)
            {
                ref var arg = ref args[i];
                var isMultiValue = (arg.TryPickArray(out var array) && array != BlankArgument && array is not LambdaArray and not FunctionTable) || (arg.TryPickReference(out var reference, out _) && !reference.IsSingleCell());
                if (isMultiValue && (HasResultForEachItem(i, args.Length) || HasResultForEachReference(i, args)))
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Does the parameter get one value for each item, when the function is calculated for each item?
        /// </summary>
        private bool IsItemParameter(int paramIndex, int argCount) => HasResultForEachItem(paramIndex, argCount) || IsResultParameter(paramIndex);

        /// <summary>
        /// Does the function calculate a result for each item of an array in the parameter?
        /// </summary>
        private bool HasResultForEachItem(int paramIndex, int argCount) => IsParameterSingleValue(paramIndex, argCount) && paramIndex != WholeArrayParameter;

        private bool IsResultParameter(int paramIndex) => paramIndex >= ResultParameters?.First && paramIndex <= ResultParameters?.Last;

        private bool IsParameterSingleValue(int paramIndex, int argCount)
        {
            if (HasDefaultResult && argCount % 2 == 0 && paramIndex == argCount - 1)
                return false;

            var paramAllowsMultiValues = _allowRanges switch
            {
                AllowRange.None => false,
                AllowRange.Except => !_markedParams.Contains(paramIndex),
                AllowRange.Only => _markedParams.Contains(paramIndex),
                AllowRange.All => true,
                _ => throw new NotSupportedException($"Unexpected value {_allowRanges}")
            };
            return !paramAllowsMultiValues;
        }
    }
}
