using System;
using System.Collections.Generic;
using ClosedXML.Parser;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The value of a <c>LAMBDA</c> that a formula did not call. An operator or a function that needs a number, a text or
/// a logical value reads it as <c>#VALUE!</c>. A function that selects a value, e.g. <c>IF</c>, keeps the lambda.
/// <c>LET</c>, a defined name and an argument of a lambda also keep it. The lambda itself is not an error, so
/// <c>ISERROR</c> is <c>FALSE</c>. If it is the result of the formula, the cell shows <c>#CALC!</c>.
/// </summary>
internal abstract class LambdaArray : ScalarArray
{
    /// <summary>
    /// The maximum number of lambda calls that a lambda call can be in. Excel has a similar limit.
    /// </summary>
    private const int MaxDepth = 1024;

    protected LambdaArray()
        : base(XLError.IncompatibleValue, 1, 1)
    {
    }

    /// <summary>
    /// The minimum number of arguments of a call.
    /// </summary>
    internal abstract int MinArguments { get; }

    /// <summary>
    /// The maximum number of arguments of a call.
    /// </summary>
    internal abstract int MaxArguments { get; }

    /// <summary>
    /// Can a call have this number of arguments?
    /// </summary>
    internal virtual bool AcceptsArgumentCount(int count) => count >= MinArguments && count <= MaxArguments;

    /// <summary>
    /// The text that describes the lambda in the result of a function, e.g. <c>SUM</c>.
    /// </summary>
    internal abstract string Label { get; }

    /// <summary>
    /// Call the lambda.
    /// </summary>
    /// <param name="caller">The context of the formula with the call.</param>
    /// <param name="args">The arguments. Their number is correct.</param>
    internal AnyValue Call(CalcContext caller, AnyValue[] args)
    {
        caller.ThrowIfCancelled();
        var isArrayCalculation = caller.IsArrayCalculation;
        var isLetInArgument = caller.IsLetInArgument;
        var isOutermost = caller.LambdaDepth == 0;
        try
        {
            if (caller.LambdaDepth >= MaxDepth)
                throw new ExpressionParseException("A lambda calls itself too many times.") { IsTooDeep = true };

            return FirstResultArray.ToAll(Evaluate(caller, args));
        }
        catch (ExpressionParseException ex) when (ex.IsTooDeep && isOutermost)
        {
            // The outermost call gets the error. If each call got it, a lambda with two calls of itself would
            // go to the maximum depth again and again.
            caller.IsArrayCalculation = isArrayCalculation;
            caller.IsLetInArgument = isLetInArgument;
            return XLError.NumberInvalid;
        }
    }

    /// <summary>
    /// Call the lambda for one item of an array. The calculation of the lambda is a calculation of an array, also in a
    /// normal formula.
    /// </summary>
    internal AnyValue CallForItem(CalcContext caller, AnyValue[] args)
    {
        var isArrayCalculation = caller.IsArrayCalculation;
        caller.IsArrayCalculation = true;
        try
        {
            return ReferencesArray.ToFirstInNormalFormula(Call(caller, args), caller);
        }
        finally
        {
            caller.IsArrayCalculation = isArrayCalculation;
        }
    }

    /// <summary>
    /// Has a call the same result for each blank cell of a sheet? If not, or if it is not known, the lambda must
    /// calculate each cell.
    /// </summary>
    internal abstract bool HasSameResultForBlankCells { get; }

    protected abstract AnyValue Evaluate(CalcContext caller, AnyValue[] args);
}

/// <summary>
/// The value of the function <c>LAMBDA</c>.
/// </summary>
internal sealed class FormulaLambda : LambdaArray
{
    private readonly LambdaNode _node;
    private readonly LocalNames<AnyValue>? _localNames;
    private readonly CalcContext _context;
    private readonly CalculationVisitor _visitor;

    /// <param name="node">The <c>LAMBDA</c> function.</param>
    /// <param name="localNames">
    /// The local names at the position of the <c>LAMBDA</c> function. The calculation of the lambda can use them.
    /// </param>
    /// <param name="context">
    /// The context of the formula that has the <c>LAMBDA</c> function. The formula of a defined name has its own context.
    /// </param>
    /// <param name="visitor">The visitor that calculates the result.</param>
    internal FormulaLambda(LambdaNode node, LocalNames<AnyValue>? localNames, CalcContext context, CalculationVisitor visitor)
    {
        _node = node;
        _localNames = localNames;
        _context = context;
        _visitor = visitor;
    }

    internal override int MinArguments => _node.RequiredCount;

    internal override int MaxArguments => _node.Parameters.Count;

    internal override string Label => "CUSTOM";

    internal override bool HasSameResultForBlankCells => PositionVisitor.IsIndependentOfPosition(_node, _localNames, _context);

    protected override AnyValue Evaluate(CalcContext caller, AnyValue[] args)
    {
        // A blank value is an omitted argument for ISOMITTED.
        var localNames = _localNames;
        for (var i = 0; i < _node.Parameters.Count; ++i)
            localNames = new LocalNames<AnyValue>(localNames, _node.Parameters[i], i < args.Length ? ArrayView.ToOriginal(args[i]) : AnyValue.Blank);

        var (outerNames, outerDepth, outerIsArray) = (_context.LocalNames, _context.LambdaDepth, _context.IsArrayCalculation);
        try
        {
            _context.LocalNames = localNames;
            _context.LambdaDepth = caller.LambdaDepth + 1;

            // The lambda of a defined name has no cell, so an implicit intersection of a range is not possible.
            _context.IsArrayCalculation = caller.IsArrayCalculation || !_context.HasFormulaAddress;
            return _node.Result.Accept(_context, _visitor);
        }
        finally
        {
            (_context.LocalNames, _context.LambdaDepth, _context.IsArrayCalculation) = (outerNames, outerDepth, outerIsArray);
        }
    }
}

/// <summary>
/// A function of Excel as a value. A file has a prefix for it, e.g. <c>_xlfn.GROUPBY(A1:A9,B1:B9,_xleta.SUM)</c>.
/// </summary>
internal sealed class FunctionLambda : LambdaArray
{
    internal const string Prefix = "_xleta.";

    private readonly FunctionDefinition _function;

    /// <param name="name">The name of the function without a prefix.</param>
    /// <param name="function">The function.</param>
    internal FunctionLambda(string name, FunctionDefinition function)
    {
        Label = name.ToUpperInvariant();
        _function = function;
    }

    internal override int MinArguments => _function.MinParams;

    internal override int MaxArguments => _function.MaxParams;

    internal override bool AcceptsArgumentCount(int count)
    {
        return base.AcceptsArgumentCount(count) && !FunctionNames.HasIncompletePair(Label, count);
    }

    internal override string Label { get; }

    internal override bool HasSameResultForBlankCells => PositionVisitor.IsIndependentOfPosition(Label);

    internal static bool HasPrefix(string name) => name.StartsWith(Prefix, StringComparison.OrdinalIgnoreCase);

    protected override AnyValue Evaluate(CalcContext caller, AnyValue[] args)
    {
        FormulaParser.EnsureSufficientStack();
        for (var i = 0; i < args.Length; ++i)
            args[i] = _function.GetArgument(args[i], isOmitted: false);

        // The function has the rules of the body of a LAMBDA.
        caller.LambdaDepth++;
        try
        {
            return caller.IsArrayCalculation ? _function.CallAsArray(caller, args, isFunctionValue: true) : _function.CallFunction(caller, args, isFunctionValue: true);
        }
        finally
        {
            caller.LambdaDepth--;
        }
    }
}

/// <summary>
/// The functions of an argument such as <c>HSTACK(SUM,COUNT)</c>. An array of values can't contain a lambda, so only the
/// parameter <see cref="FunctionDefinition.LambdaParameter"/> gets this value.
/// </summary>
internal sealed class FunctionTable : ScalarArray
{
    private readonly Array _items;

    internal FunctionTable(Array items)
        : base(XLError.IncompatibleValue, 1, 1)
    {
        _items = items;
    }

    /// <summary>
    /// Get the functions of the first row or of the first column, if all of its items are functions. If the row and the column have
    /// several functions, the direction is not clear and Excel has an error.
    /// </summary>
    /// <param name="ctx">The context of the formula.</param>
    /// <param name="functions">
    /// The functions. The array is empty if the first row and the first column also have values, or if both have several functions.
    /// </param>
    /// <param name="labels">
    /// The items of the second row or column, e.g. the texts of <c>VSTACK(HSTACK(SUM,COUNT),{"Sum","Count"})</c>. Excel does not
    /// read more rows or columns.
    /// </param>
    /// <param name="isVertical">Are the functions below each other, e.g. in <c>VSTACK(SUM,COUNT)</c>?</param>
    internal void Read(CalcContext ctx, out LambdaArray[] functions, out ScalarValue[]? labels, out bool isVertical)
    {
        functions = GetFunctions(ctx, isColumn: false);
        isVertical = false;
        labels = null;
        var column = functions.Length <= 1 || _items.Height > 1 ? GetFunctions(ctx, isColumn: true) : [];
        if (functions.Length > 1 && column.Length > 0)
        {
            functions = [];
            return;
        }

        if (column.Length > 0 && (functions.Length == 0 || _items.Height > 1))
        {
            functions = column;
            isVertical = true;
        }

        if (functions.Length == 0 || (isVertical ? _items.Width : _items.Height) == 1)
            return;

        labels = ctx.AllocateArray<ScalarValue>(functions.Length);
        for (var i = 0; i < labels.Length; ++i)
            labels[i] = isVertical ? _items[i, 1] : _items[1, i];
    }

    private LambdaArray[] GetFunctions(CalcContext ctx, bool isColumn)
    {
        var functions = new List<LambdaArray>();
        for (var i = 0; i < (isColumn ? _items.Height : _items.Width); ++i)
        {
            ctx.ThrowIfCancelled();
            var item = isColumn ? _items.GetItem(i, 0) : _items.GetItem(0, i);
            if (!item.TryPickArray(out var array) || array is not LambdaArray function)
                return [];

            functions.Add(function);
        }

        return functions.ToArray();
    }
}

/// <summary>
/// A function as the item of a <see cref="FunctionTable"/>. As a value, it is <c>#CALC!</c>, as in other arrays.
/// </summary>
internal sealed class FunctionItem : ScalarArray
{
    private readonly LambdaArray _function;

    internal FunctionItem(LambdaArray function)
        : base(XLError.Calculation, 1, 1)
    {
        _function = function;
    }

    public override AnyValue GetItem(int y, int x) => _function;
}
