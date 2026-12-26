using System;
using System.Collections.Generic;

namespace ClosedXML.Excel.CalcEngine.Functions;

internal class TallyNumbers : ITally
{
    private readonly bool _ignoreScalarBlank;
    private readonly bool _ignoreErrors;
    private readonly Func<CalcContext, Reference, IEnumerable<ScalarValue>> _getNonBlankValues;

    /// <summary>
    /// Tally numbers.
    /// </summary>
    internal static readonly TallyNumbers Default = new();

    /// <summary>
    /// Ignore blank from scalar values. Basically used for <c>PRODUCT</c> function, so it doesn't end up with 0.
    /// </summary>
    internal static readonly TallyNumbers WithoutScalarBlank = new(ignoreScalarBlank: true);

    /// <summary>
    /// Tally algorithm for <c>SUBTOTAL</c> functions 1..11.
    /// </summary>
    internal static readonly TallyNumbers Subtotal10 = new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference));

    /// <summary>
    /// Tally algorithm for the <c>SUBTOTAL</c> function 2. As <c>COUNT</c>, it ignores errors.
    /// </summary>
    internal static readonly TallyNumbers Subtotal10Count = new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference), ignoreErrors: true);

    /// <summary>
    /// Tally algorithm for <c>SUBTOTAL</c> functions 101..111.
    /// </summary>
    internal static readonly TallyNumbers Subtotal100 = new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, skipHiddenRows: true));

    /// <summary>
    /// Tally algorithm for the <c>SUBTOTAL</c> function 102. As <c>COUNT</c>, it ignores errors.
    /// </summary>
    internal static readonly TallyNumbers Subtotal100Count = new(static (ctx, reference) => ctx.GetFilteredNonBlankValues(reference, skipHiddenRows: true), ignoreErrors: true);

    /// <summary>
    /// Tally numbers. Any error (including conversion), logical, text is ignored and not tallied.
    /// </summary>
    internal static readonly TallyNumbers IgnoreErrors = new(ignoreErrors: true);

    /// <summary>
    /// Tally numbers of the values that the function selects from a reference.
    /// </summary>
    internal static TallyNumbers Create(Func<CalcContext, Reference, IEnumerable<ScalarValue>> getNonBlankValues, bool ignoreErrors)
    {
        return new TallyNumbers(getNonBlankValues, ignoreErrors: ignoreErrors);
    }

    private TallyNumbers(Func<CalcContext, Reference, IEnumerable<ScalarValue>>? getNonBlankValues = null, bool ignoreScalarBlank = false, bool ignoreErrors = false)
    {
        _ignoreScalarBlank = ignoreScalarBlank;
        _ignoreErrors = ignoreErrors;
        _getNonBlankValues = getNonBlankValues ?? (static (ctx, reference) => ctx.GetNonBlankValues(reference));
    }

    /// <summary>
    /// The method tries to convert scalar arguments to numbers, but ignores non-numbers in
    /// reference/array. If a value is an error, the result is this error. Excel reads the single values first, so their errors come first.
    /// </summary>
    public OneOf<T, XLError> Tally<T>(CalcContext ctx, Span<AnyValue> args, T initialState)
        where T : ITallyState<T>
    {
        var tally = initialState;
        for (var i = 0; i < args.Length; ++i)
        {
            if (args[i].TryPickScalar(out var scalar, out var collection))
            {
                ctx.ThrowIfCancelled();
                if (_ignoreScalarBlank && scalar.IsBlank)
                    continue;

                // Scalars are converted to number.
                if (!scalar.ToNumber(ctx).TryPickT0(out var number, out var error))
                {
                    if (_ignoreErrors)
                        continue;

                    return error;
                }

                tally = tally.Tally(number);
            }
            else
            {
                var valuesIterator = !collection.TryPickT0(out var array, out var reference)
                    ? _getNonBlankValues(ctx, reference)
                    : ctx.GetNonBlankValues(array);
                foreach (var value in valuesIterator)
                {
                    ctx.ThrowIfCancelled();
                    if (value.TryPickError(out var error))
                    {
                        if (_ignoreErrors)
                            continue;

                        return args[(i + 1)..].GetSingleNumberError(ctx) ?? error;
                    }

                    // For arrays and references, only the number type is used. Other types are ignored.
                    if (value.TryPickNumber(out var number))
                        tally = tally.Tally(number);
                }
            }
        }

        return tally;
    }
}
