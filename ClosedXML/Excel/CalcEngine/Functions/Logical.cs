using System;
using System.Linq;
using ClosedXML.Excel.CalcEngine.Functions;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine
{
    internal static class Logical
    {
        public static void Register(FunctionRegistry ce)
        {
            ce.RegisterFunction("AND", 1, 255, And, FunctionFlags.Range, AllowRange.All);
            ce.RegisterFunction("FALSE", 0, 0, Adapt(False), FunctionFlags.Scalar);
            ce.RegisterResultFunction("IF", 2, 3, AdaptLastOptional(If, false), FunctionFlags.Range, (1, 2), AllowRange.Only, 1, 2);
            ce.RegisterFunction("IFERROR", 2, 2, IfError, FunctionFlags.Scalar);
            ce.RegisterFunction("IFNA", 2, 2, IfNa, FunctionFlags.Scalar | FunctionFlags.Future);
            ce.RegisterResultFunction("IFS", 2, 254, Ifs, FunctionFlags.Range | FunctionFlags.Future, (1, 253), AllowRange.Only, Enumerable.Range(0, 127).Select(x => x * 2 + 1).ToArray());
            ce.RegisterFunction("LAMBDA", 1, 254, NotCalled, FunctionFlags.Scalar);
            ce.RegisterFunction("LET", 3, 253, NotCalled, FunctionFlags.Scalar);
            ce.RegisterFunction("NOT", 1, 1, AdaptCoerced(Not), FunctionFlags.Scalar);
            ce.RegisterFunction("OR", 1, 255, Or, FunctionFlags.Range, AllowRange.All);
            ce.RegisterDefaultResultFunction("SWITCH", 3, 254, Switch, FunctionFlags.Range | FunctionFlags.Future, (1, 253), AllowRange.Only, Enumerable.Range(1, 126).Select(x => x * 2).ToArray());
            ce.RegisterFunction("TRUE", 0, 0, Adapt(True), FunctionFlags.Scalar);
            ce.RegisterFunction("XOR", 1, 254, Xor, FunctionFlags.Range | FunctionFlags.Future, AllowRange.All);

            ce.UseOneResultForOperator("IF");
            ce.UseAllCellsForOperator("IFS", "SWITCH");
            ce.EvaluateOnlySelectedArgument("IF", static (_, condition) => !condition.TryCoerceLogicalOrBlankOrNumberOrText(out var isTrue, out XLError _) ? 0 : isTrue ? 1 : 2);
            ce.EvaluateOnlySelectedArgument("IFERROR", static (_, value) => value.IsError ? 1 : 0);
            ce.EvaluateOnlySelectedArgument("IFNA", static (_, value) => value.TryPickError(out var error) && error == XLError.NoValueAvailable ? 1 : 0);
        }

        private static AnyValue And(CalcContext ctx, Span<AnyValue> args)
        {
            return AggregateLogical(ctx, args, true, static (acc, val) => acc && val);
        }

        private static ScalarValue False()
        {
            return false;
        }

        private static AnyValue If(ScalarValue condition, AnyValue valueIfTrue, AnyValue valueIfFalse)
        {
            if (!condition.TryCoerceLogicalOrBlankOrNumberOrText(out var value, out var error))
                return error;

            return value ? valueIfTrue : valueIfFalse;
        }

        private static AnyValue IfError(CalcContext ctx, Span<AnyValue> args)
        {
            return ReplaceError(ctx, args, onlyNoValue: false);
        }

        private static AnyValue IfNa(CalcContext ctx, Span<AnyValue> args)
        {
            return ReplaceError(ctx, args, onlyNoValue: true);
        }

        private static AnyValue ReplaceError(CalcContext ctx, Span<AnyValue> args, bool onlyNoValue)
        {
            // A lambda is not an error, and a function with a lambda as an argument can use the result.
            if (args[0].IsLambda)
                return args[0];

            if (!ToScalarValue(args[0], ctx).TryPickT0(out var potentialError, out var conversionError))
                return conversionError;

            if (!potentialError.TryPickError(out var error) || (onlyNoValue && error != XLError.NoValueAvailable))
                return potentialError.ToAnyValue();

            if (args[1].IsLambda)
                return args[1];

            return ToScalarValue(args[1], ctx).TryPickT0(out var alternative, out conversionError)
                ? alternative.ToAnyValue()
                : conversionError;
        }

        private static AnyValue Ifs(CalcContext ctx, Span<AnyValue> args)
        {
            for (var i = 0; i < args.Length; i += 2)
            {
                if (!CoerceToLogical(args[i], ctx).TryPickT0(out var isTrue, out var error))
                    return error;

                // An omitted value, the blank result of a function and a blank item of an array become 0. A reference to a blank
                // cell stays a reference.
                if (isTrue)
                    return args[i + 1].IsBlank ? 0 : GetSelectedValue(args[i + 1]);
            }

            return XLError.NoValueAvailable;
        }

        /// <summary>
        /// The parser creates a <see cref="LetNode"/> or a <see cref="LambdaNode"/> for the function, and the visitor
        /// evaluates the node. The registration is for the number of the arguments.
        /// </summary>
        private static AnyValue NotCalled(CalcContext ctx, Span<AnyValue> args) => throw new InvalidOperationException("The visitor evaluates the function.");

        private static AnyValue Not(Boolean value)
        {
            return !value;
        }

        private static AnyValue Or(CalcContext ctx, Span<AnyValue> args)
        {
            return AggregateLogical(ctx, args, false, static (acc, val) => acc || val);
        }

        private static AnyValue Switch(CalcContext ctx, Span<AnyValue> args)
        {
            if (!ToScalarValue(args[0], ctx).TryPickT0(out var expression, out var error) || expression.TryPickError(out error))
                return error;

            for (var i = 1; i + 1 < args.Length; i += 2)
            {
                if (!ToScalarValue(args[i], ctx).TryPickT0(out var value, out error))
                    return error;

                // The comparison is the same as the one of the operator =.
                var isEqual = AnyValue.IsEqual(expression.ToAnyValue(), value.ToAnyValue(), ctx);
                if (!CoerceToLogical(isEqual, ctx).TryPickT0(out var isMatch, out error))
                    return error;

                if (isMatch)
                    return GetSelectedValue(args[i + 1]);
            }

            // Without a value for the last argument, it is the default result.
            return args.Length % 2 == 0 ? GetSelectedValue(args[^1]) : XLError.NoValueAvailable;
        }

        /// <summary>
        /// Get the result of <c>IFS</c> or <c>SWITCH</c>. Unlike <c>IF</c> and <c>CHOOSE</c>, they do not return a range of
        /// sheets.
        /// </summary>
        private static AnyValue GetSelectedValue(in AnyValue value)
        {
            return value.TryPickReference(out var reference, out _) && reference.IsThreeDimensional ? XLError.IncompatibleValue : value;
        }

        private static ScalarValue True()
        {
            return true;
        }

        /// <summary>
        /// Calculate <c>AND</c>, <c>OR</c> or <c>XOR</c>. They skip a text argument that is not <c>TRUE</c> or <c>FALSE</c>. In
        /// an array or a reference, they skip each text and each blank value.
        /// </summary>
        private static AnyValue AggregateLogical(CalcContext ctx, Span<AnyValue> args, bool initialValue, Func<bool, bool, bool> aggregate)
        {
            return args.Aggregate(
                ctx,
                initialValue,
                XLError.IncompatibleValue,
                aggregate,
                static (value, _) => value.TryCoerceLogicalOrBlankOrNumberOrText(out var logical, out var error) ? logical : error,
                static value => !value.IsText || value.TryCoerceLogicalOrBlankOrNumberOrText(out _, out _),
                static value => value.IsLogical || value.IsNumber || value.IsError).TryPickT0(out var result, out var error)
                ? result
                : error;
        }

        private static AnyValue Xor(CalcContext ctx, Span<AnyValue> args)
        {
            return AggregateLogical(ctx, args, false, static (acc, val) => acc ^ val);
        }
    }
}
