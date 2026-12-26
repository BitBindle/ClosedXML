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
        }

        private static AnyValue And(CalcContext ctx, Span<AnyValue> args)
        {
            var aggResult = args.Aggregate(
                ctx,
                true,
                XLError.IncompatibleValue,
                static (acc, val) => acc && val,
                static (v, _) => ToLogical(v),
                static v => v.IsLogical || v.IsNumber || v.IsError); // No text conversion for element of collection, blanks are ignored in references, errors are propagated

            if (!aggResult.TryPickT0(out var value, out var error))
                return error;

            return value;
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

                if (isTrue)
                    return GetSelectedValue(args[i + 1]);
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
            var aggResult = args.Aggregate(
                ctx,
                false,
                XLError.IncompatibleValue,
                static (acc, val) => acc || val,
                static (v, _) => ToLogical(v),
                static v => v.IsLogical || v.IsNumber || v.IsError); // No text conversion for element of collection, blanks are ignored in references, errors are propagated

            if (!aggResult.TryPickT0(out var value, out var error))
                return error;

            return value;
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
        /// Convert an argument of <c>AND</c>, <c>OR</c> or <c>XOR</c>. The functions ignore the spaces around <c>TRUE</c> and
        /// <c>FALSE</c>. <c>IF</c> does not ignore them.
        /// </summary>
        private static OneOf<bool, XLError> ToLogical(ScalarValue value)
        {
            if (value.IsText)
                value = value.GetText().Trim(' ');

            return value.TryCoerceLogicalOrBlankOrNumberOrText(out var logical, out var error) ? logical : error;
        }

        private static AnyValue Xor(CalcContext ctx, Span<AnyValue> args)
        {
            var aggResult = args.Aggregate(
                ctx,
                false,
                XLError.IncompatibleValue,
                static (acc, val) => acc ^ val,
                static (v, _) => ToLogical(v),
                static v => v.IsLogical || v.IsNumber || v.IsError); // No text conversion for element of collection, blanks are ignored in references, errors are propagated

            if (!aggResult.TryPickT0(out var value, out var error))
                return error;

            return value;
        }
    }
}
