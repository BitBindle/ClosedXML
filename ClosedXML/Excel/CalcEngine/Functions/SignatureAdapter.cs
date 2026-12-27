using System;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    /// <summary>
    /// A collection of adapter functions from a more a generic formula function to more specific ones.
    /// </summary>
    internal static class SignatureAdapter
    {
        #region Signature adapters
        // Each method converts a more specific signature of a function into a generic formula function type.
        // We have many functions with same signature and the adapters should be reusable. Convert parameters
        // through value converters below. We can hopefully generate them at a later date, so try to keep them similar.

        public static CalcEngineFunction Adapt(Func<ScalarValue> f)
        {
            return (_, _) => f().ToAnyValue();
        }

        /// <summary>
        /// Adapt a function that gives <c>#N/A</c> for an omitted argument. A blank cell is still 0. The function needs the
        /// flag <see cref="FunctionFlags.KeepsSingleValue"/>, because without it a blank cell can be the same value.
        /// </summary>
        /// <param name="function">The function.</param>
        /// <param name="count">The number of the first arguments that the formula can't omit.</param>
        public static CalcEngineFunction WithoutOmitted(CalcEngineFunction function, int count = 255)
        {
            return (ctx, args) =>
            {
                // The function decides which of two errors is the result.
                foreach (ref var arg in args[..Math.Min(count, args.Length)])
                {
                    if (arg.IsBlank)
                        arg = XLError.NoValueAvailable;
                }

                return function(ctx, args);
            };
        }

        /// <summary>
        /// Adapt a function that ignores an omitted argument after the first one, e.g. <c>LCM(6,,8)</c> is <c>LCM(6,8)</c>. An
        /// omitted first argument gives <c>#N/A</c>. As in <see cref="WithoutOmitted"/>, the function needs the flag
        /// <see cref="FunctionFlags.KeepsSingleValue"/>.
        /// </summary>
        public static CalcEngineFunction WithoutLaterOmitted(CalcEngineFunction function)
        {
            return WithoutOmitted((ctx, args) =>
            {
                var count = 0;
                foreach (var arg in args)
                {
                    if (!arg.IsBlank)
                        args[count++] = arg;
                }

                return function(ctx, args[..count]);
            }, 1);
        }

        /// <summary>
        /// Adapt a function that uses the default value for an omitted argument, e.g. in <c>FIXED(1.234,,TRUE)</c>. As in
        /// <see cref="WithoutOmitted"/>, the function needs the flag <see cref="FunctionFlags.KeepsSingleValue"/>.
        /// </summary>
        /// <param name="function">The function.</param>
        /// <param name="first">The index of the first argument that has a default value.</param>
        /// <param name="defaults">The default values of this argument and of the next arguments.</param>
        public static CalcEngineFunction WithDefaults(CalcEngineFunction function, int first, params AnyValue[] defaults)
        {
            return (ctx, args) =>
            {
                for (var i = 0; i < defaults.Length && first + i < args.Length; i++)
                {
                    ref var arg = ref args[first + i];
                    if (arg.IsBlank)
                        arg = defaults[i];
                }

                return function(ctx, args);
            };
        }

        /// <summary>
        /// Adapt a function that has a different calculation without its last argument. An omitted last argument, e.g. in
        /// <c>DEC2BIN(5,)</c>, is the same as no argument. As in <see cref="WithoutOmitted"/>, the function needs the flag
        /// <see cref="FunctionFlags.KeepsSingleValue"/>.
        /// </summary>
        public static CalcEngineFunction WithoutLastOmitted(CalcEngineFunction function, int minArgs)
        {
            return (ctx, args) => function(ctx, args.Length > minArgs && args[^1].IsBlank ? args[..^1] : args);
        }

        /// <summary>
        /// Adapt a function that does not convert a logical value of some of its arguments to a number.
        /// </summary>
        public static CalcEngineFunction WithoutLogical(CalcEngineFunction function, params int[] indexes)
        {
            return (ctx, args) =>
            {
                foreach (var index in indexes)
                {
                    if (index >= args.Length)
                        break;

                    // The first error is the result, also before a logical value.
                    if (!ToScalarValue(args[index], ctx).TryPickT0(out var value, out _) || value.IsError)
                        break;

                    if (value.IsLogical)
                        return XLError.IncompatibleValue;
                }

                return function(ctx, args);
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, ScalarValue> f)
        {
            return (ctx, _) => f(ctx).ToAnyValue();
        }

        public static CalcEngineFunction AdaptCoerced(Func<Boolean, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = CoerceToLogical(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                return f(arg0);
            };
        }

        public static CalcEngineFunction Adapt(Func<double, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                return f(arg0).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, double, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                return f(ctx, arg0).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, ScalarValue, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToScalarValue(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                return f(ctx, arg0).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, double, double, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(ctx, arg0, arg1).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptWithoutLogical(Func<CalcContext, double, double, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumberWithoutLogical(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumberWithoutLogical(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(ctx, arg0, arg1).ToAnyValue();
            };
        }

        /// <summary>
        /// A function with only numbers as arguments.
        /// </summary>
        internal delegate ScalarValue NumbersFunction(CalcContext ctx, ReadOnlySpan<double> args);

        /// <summary>
        /// Is a number valid? The function checks it before it reads the next argument. A number that is not valid gives
        /// <c>#NUM!</c>.
        /// </summary>
        /// <param name="ctx">The context of the calculation.</param>
        /// <param name="index">The index of the argument.</param>
        /// <param name="args">The arguments. An argument that the function did not read is 0.</param>
        internal delegate bool ArgumentCheck(CalcContext ctx, int index, ReadOnlySpan<double> args);

        /// <summary>
        /// Adapt a function that does not convert logical to number. An optional argument that is not in the formula is 0.
        /// </summary>
        /// <param name="maxArgs">The maximum number of arguments.</param>
        /// <param name="f">The function.</param>
        /// <param name="check">The check of each argument. The order of the checks decides which of two errors is the result.</param>
        /// <param name="readsLastFirst">Does the function read the last argument before the other ones?</param>
        public static CalcEngineFunction AdaptWithoutLogical(int maxArgs, NumbersFunction f, ArgumentCheck? check = null, bool readsLastFirst = false)
        {
            return (ctx, args) =>
            {
                Span<double> numbers = stackalloc double[maxArgs];
                numbers.Clear();
                var count = args.Length;
                if (readsLastFirst && count == maxArgs && TryRead(--count, args, numbers) is { } lastError)
                    return lastError;

                for (var i = 0; i < count; i++)
                {
                    if (TryRead(i, args, numbers) is { } error)
                        return error;
                }

                return f(ctx, numbers).ToAnyValue();

                XLError? TryRead(int index, Span<AnyValue> args, Span<double> numbers)
                {
                    if (!ToNumberWithoutLogical(args[index], ctx).TryPickT0(out numbers[index], out var error))
                        return error;

                    return check is null || check(ctx, index, numbers) ? null : XLError.NumberInvalid;
                }
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, double, double, double, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, double, double, double, double, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                var arg3Converted = ToNumber(args[3], ctx);
                if (!arg3Converted.TryPickT0(out var arg3, out var err3))
                    return err3;

                return f(ctx, arg0, arg1, arg2, arg3).ToAnyValue();
            };
        }

        /// <summary>
        /// Adapt FVSCHEDULE.
        /// </summary>
        public static CalcEngineFunction AdaptFvSchedule(Func<CalcContext, double, AnyValue, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                if (!ToNumberWithoutLogical(args[0], ctx).TryPickT0(out var arg0, out var error))
                    return error;

                return f(ctx, arg0, args[1]).ToAnyValue();
            };
        }

        /// <summary>
        /// An adapter for <c>CONVERT</c>. The number can't be a logical.
        /// </summary>
        public static CalcEngineFunction AdaptWithoutLogical(Func<CalcContext, double, string, string, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumberWithoutLogical(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToText(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToText(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, double, double, string, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToText(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, double, double, bool, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = CoerceToLogical(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, double, double, double, bool, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                var arg3Converted = CoerceToLogical(args[3], ctx);
                if (!arg3Converted.TryPickT0(out var arg3, out var err3))
                    return err3;

                return f(ctx, arg0, arg1, arg2, arg3);
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, string, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                return f(ctx, arg0).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptTexts(Func<CalcContext, string, string, AnyValue> f)
        {
            return (ctx, args) =>
            {
                if (!ToText(args[0], ctx).TryPickT0(out var arg0, out var error))
                    return error;

                if (!ToText(args[1], ctx).TryPickT0(out var arg1, out error))
                    return error;

                return f(ctx, arg0, arg1);
            };
        }

        public static CalcEngineFunction Adapt(Func<string, string, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToText(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(arg0, arg1).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, string, double, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(ctx, arg0, arg1).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, string, double, double, string, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                var arg3Converted = ToText(args[3], ctx);
                if (!arg3Converted.TryPickT0(out var arg3, out var err3))
                    return err3;

                return f(ctx, arg0, arg1, arg2, arg3).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, string, double, double, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, AnyValue, double, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0 = args[0];

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(ctx, arg0, arg1);
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, double, AnyValue, AnyValue, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                return f(ctx, arg0, args[1], args[2]);
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, AnyValue, double, double, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, args[0], arg1, arg2);
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, AnyValue, AnyValue, double, AnyValue> f, double lastDefault)
        {
            return (ctx, args) =>
            {
                var arg2Converted = args.Length > 2 ? ToNumber(args[2], ctx) : lastDefault;
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, args[0], args[1], arg2);
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, string, ScalarValue?, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1 = default(ScalarValue?);
                if (args.Length > 1)
                {
                    var arg1Converted = ToScalarValue(args[1], ctx);
                    if (!arg1Converted.TryPickT0(out var arg1Value, out var err1))
                        return err1;

                    arg1 = arg1Value;
                }


                return f(ctx, arg0, arg1);
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, List<string>, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var texts = new List<string>(args.Length);
                foreach (var arg in args)
                {
                    var argConverted = ToText(arg, ctx);
                    if (!argConverted.TryPickT0(out var text, out var error))
                        return error;

                    texts.Add(text);
                }

                return f(ctx, texts).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, AnyValue, AnyValue> f)
        {
            return (ctx, args) => f(ctx, args[0]);
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, ScalarValue, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToScalarValue(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                return f(ctx, arg0);
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, ScalarValue, string, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToScalarValue(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToText(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(ctx, arg0, arg1).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, AnyValue, ScalarValue, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0 = args[0];

                var arg1Converted = ToScalarValue(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(ctx, arg0, arg1);
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, List<Array>, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arrays = new List<Array>();
                foreach (var arg in args)
                {
                    if (arg.TryPickSingleOrMultiValue(out var scalar, out var array, ctx))
                        array = new ScalarArray(scalar, 1, 1);

                    arrays.Add(array);
                }

                return f(ctx, arrays).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, string, bool, List<AnyValue>, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = CoerceToLogical(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var remainingArgs = new List<AnyValue>();
                foreach (var arg in args[2..])
                    remainingArgs.Add(arg);

                return f(ctx, arg0, arg1, remainingArgs).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<ScalarValue, AnyValue, AnyValue, AnyValue> f, AnyValue lastDefault)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToScalarValue(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1 = args[1];
                var arg2 = args.Length > 2 ? args[2] : lastDefault;
                return f(arg0, arg1, arg2);
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, double, double, ScalarValue> f, double lastDefault)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args.Length > 1 ? args[1] : lastDefault, ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(ctx, arg0, arg1).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, double, double, double, ScalarValue> f, double lastDefault)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args.Length > 2 ? args[2] : lastDefault, ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, double, double, bool, ScalarValue> f, bool lastDefault)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = CoerceToLogical(args.Length > 2 ? args[2] : lastDefault, ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, string, double, ScalarValue> f, double lastDefault)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args.Length > 1 ? args[1] : lastDefault, ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(ctx, arg0, arg1).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, AnyValue, double, AnyValue> f, double lastDefault)
        {
            return (ctx, args) =>
            {
                var arg0 = args[0];

                var arg1 = lastDefault;
                if (args.Length >= 2)
                {
                    var arg1Converted = ToNumber(args[1], ctx);
                    if (!arg1Converted.TryPickT0(out arg1, out var err1))
                        return err1;
                }

                return f(ctx, arg0, arg1);
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<double, double, double, ScalarValue> f, double lastDefault)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args.Length > 2 ? args[2] : lastDefault, ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, double, AnyValue[], AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var argsLoop = args[1..].ToArray();
                return f(ctx, arg0, argsLoop);
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, string, string, OneOf<double, Blank>, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToText(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                OneOf<double, Blank> arg2Optional = Blank.Value;
                if (args.Length > 2)
                {
                    var arg2Converted = ToNumber(args[2], ctx);
                    if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                        return err2;

                    arg2Optional = arg2;
                }

                return f(ctx, arg0, arg1, arg2Optional);
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, ScalarValue, ScalarValue, ScalarValue> f, ScalarValue lastDefault)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToScalarValue(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = args.Length > 1 ? ToScalarValue(args[1], ctx) : lastDefault;
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(ctx, arg0, arg1).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, ScalarValue, ScalarValue, AnyValue, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToScalarValue(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToScalarValue(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2 = args.Length > 2 ? args[2] : AnyValue.Blank;

                return f(ctx, arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, AnyValue, ScalarValue, AnyValue, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0 = args[0];

                var arg1Converted = ToScalarValue(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2 = args.Length > 2 ? args[2] : AnyValue.Blank;

                return f(ctx, arg0, arg1, arg2);
            };
        }

        /// <summary>
        /// An adapter for <c>{SUM,AVERAGE,MAX,MIN}IFS</c> functions.
        /// </summary>
        public static CalcEngineFunction AdaptIfs(Func<CalcContext, AnyValue, List<(AnyValue Range, ScalarValue Criteria)>, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var tallyRange = args[0];
                if (!ToCriteria(ctx, args[1..]).TryPickT0(out var criteria, out var error))
                    return error;

                return f(ctx, tallyRange, criteria);
            };
        }

        /// <summary>
        /// An adapter for <c>COUNTIFS</c> function.
        /// </summary>
        public static CalcEngineFunction AdaptIfs(Func<CalcContext, List<(AnyValue Range, ScalarValue Criteria)>, AnyValue> f)
        {
            return (ctx, args) =>
            {
                if (!ToCriteria(ctx, args).TryPickT0(out var criteria, out var error))
                    return error;

                return f(ctx, criteria);
            };
        }

        public static CalcEngineFunction AdaptAddress(Func<CalcContext, double, double?, double, bool, string?, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var isColumnOmitted = args[1].IsBlank;
                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = args.Length > 2 ? ToNumber(args[2], ctx) : 1;
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                var arg3Converted = args.Length > 3 ? CoerceToLogical(args[3], ctx) : true;
                if (!arg3Converted.TryPickT0(out var arg3, out var err3))
                    return err3;

                string? arg4 = null;
                if (args.Length > 4)
                {
                    var arg4Converted = ToText(args[4], ctx);
                    if (!arg4Converted.TryPickT0(out arg4, out var err4))
                        return err4;
                }

                return f(ctx, arg0, isColumnOmitted ? null : arg1, arg2, arg3, arg4).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, string, bool, AnyValue> f, bool lastDefault)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = args.Length > 1 ? CoerceToLogical(args[1], ctx) : lastDefault;
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(ctx, arg0, arg1);
            };
        }

        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, ScalarValue, AnyValue, AnyValue?, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToScalarValue(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg2 = args.Length > 2 ? args[2] : default(AnyValue?);
                return f(ctx, arg0, args[1], arg2);
            };
        }

        /// <summary>
        /// An adapter for <c>RANK</c>. The last argument is a number, any number except 0 is <c>true</c>. It has no conversion
        /// from a text.
        /// </summary>
        public static CalcEngineFunction AdaptRank(Func<CalcContext, double, AnyValue, bool, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                if (args.Length > 2 && args[2].TryPickScalar(out var order, out _) && order.IsText)
                    return XLError.IncompatibleValue;

                var arg2Converted = args.Length > 2 ? ToNumber(args[2], ctx) : 0;
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, arg0, args[1], arg2 != 0);
            };
        }

        /// <summary>
        /// An adapter for <c>{NETWORKDAYS,WORKDAY}.INTL</c>. An omitted last argument is blank.
        /// </summary>
        public static CalcEngineFunction AdaptLastTwoOptional(Func<CalcContext, ScalarValue, ScalarValue, ScalarValue, AnyValue, ScalarValue> f, ScalarValue defaultValue)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToScalarValue(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToScalarValue(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = args.Length > 2 ? ToScalarValue(args[2], ctx) : defaultValue;
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                var arg3 = args.Length > 3 ? args[3] : AnyValue.Blank;

                return f(ctx, arg0, arg1, arg2, arg3).ToAnyValue();
            };
        }

        /// <summary>
        /// An adapter for functions that convert a number between two numeral systems. The number can be a number
        /// or a text.
        /// </summary>
        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, ScalarValue, double?, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToScalarValue(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                double? arg1 = null;
                if (args.Length > 1)
                {
                    if (!ToNumberWithoutLogical(args[1], ctx).TryPickT0(out var arg1Number, out var err1))
                        return err1;

                    arg1 = arg1Number;
                }

                return f(ctx, arg0, arg1).ToAnyValue();
            };
        }

        /// <summary>
        /// An adapter for <c>OFFSET</c>. A blank height or width is same as an omitted one.
        /// </summary>
        public static CalcEngineFunction AdaptOffset(Func<CalcContext, AnyValue, double, double, double?, double?, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                double? arg3 = null;
                if (args.Length > 3 && !args[3].IsBlank)
                {
                    if (!ToNumber(args[3], ctx).TryPickT0(out var arg3Number, out var err3))
                        return err3;

                    arg3 = arg3Number;
                }

                double? arg4 = null;
                if (args.Length > 4 && !args[4].IsBlank)
                {
                    if (!ToNumber(args[4], ctx).TryPickT0(out var arg4Number, out var err4))
                        return err4;

                    arg4 = arg4Number;
                }

                return f(ctx, args[0], arg1, arg2, arg3, arg4);
            };
        }

        public static CalcEngineFunction AdaptIndex(Func<CalcContext, AnyValue, List<int>, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg0 = args[0];
                var numbers = new List<int>(args.Length - 1);
                for (var i = 1; i < args.Length; ++i)
                {
                    if (!ToNumber(args[i], ctx).TryPickT0(out var number, out var error))
                        return error;

                    numbers.Add((int)XLMath.ToWholeNumber(number));
                }

                return f(ctx, arg0, numbers);
            };
        }

        public static CalcEngineFunction AdaptMatch(Func<CalcContext, ScalarValue, AnyValue, int, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToScalarValue(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                if (arg0.TryPickError(out var error))
                    return error;

                // An error value is the result, but an error in a cell is only an item of the array.
                var arg1 = args[1];
                if (arg1.IsError)
                    return arg1;

                var arg2 = 1.0;
                if (args.Length > 2 && !ToNumber(args[2], ctx).TryPickT0(out arg2, out var typeError))
                {
                    return IsCellWithError(args[2], ctx) ? XLError.CellReference : typeError;
                }

                // Only the sign has an effect, so 0.5 is an approximate match.
                return f(ctx, arg0, arg1, Math.Sign(arg2)).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptSeriesSum(Func<CalcContext, double, double, double, Array, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumberWithoutLogical(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumberWithoutLogical(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumberWithoutLogical(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                if (args[3].TryPickSingleOrMultiValue(out var scalar, out var arg3, ctx))
                {
                    if (scalar.IsLogical)
                        return XLError.IncompatibleValue;

                    if (!scalar.ToNumber(ctx).TryPickT0(out var number, out var error))
                        return error;

                    arg3 = new ScalarArray(number, 1, 1);
                }

                return f(ctx, arg0, arg1, arg2, arg3).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptNumberValue(Func<CalcContext, string, string, string, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var decimalSeparator = ctx.Culture.NumberFormat.NumberDecimalSeparator;
                var arg1Converted = ToText(args.Length > 1 ? args[1] : decimalSeparator, ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                // The other separator separates the groups, if the formula uses the group separator of the culture for the
                // decimals, e.g. in NUMBERVALUE("3,14",",").
                var groupSeparator = ctx.Culture.NumberFormat.NumberGroupSeparator;
                if (arg1.StartsWith(groupSeparator, StringComparison.Ordinal))
                    groupSeparator = decimalSeparator;

                var arg2Converted = ToText(args.Length > 2 ? args[2] : groupSeparator, ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                // A text without a digit, e.g. ",,", is 0 or an error. This depends on the separators of the culture. A text with a
                // letter is an error in each culture.
                if (args.Length < 3 && !string.IsNullOrWhiteSpace(arg0) && !arg0.Any(char.IsLetter))
                    CalculationRecorder.Current?.Locale();

                return f(ctx, arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptSubstitute(Func<CalcContext, string, string, string, double?, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToText(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToText(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToText(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                double? arg3 = null;
                if (args.Length > 3)
                {
                    // Excel doesn't accept logical, be more permissive.
                    var arg3Converted = ToNumber(args[3], ctx);
                    if (!arg3Converted.TryPickT0(out var arg3Number, out var err3))
                        return err3;

                    arg3 = arg3Number;
                }

                return f(ctx, arg0, arg1, arg2, arg3).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptMultinomial(Func<CalcContext, List<IEnumerable<ScalarValue>>, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                // This can skip blank values, because blank doesn't increase nominator
                // and doesn't change denominator due to 0! = 1
                var scalarCollections = new List<IEnumerable<ScalarValue>>(args.Length);
                var hasOnlyBlankCells = true;
                foreach (var arg in args)
                {
                    if (arg.IsUnion)
                        return XLError.IncompatibleValue;

                    hasOnlyBlankCells &= arg.TryPickSingleOrMultiValue(out var single, out _, ctx) && single.IsBlank;
                    scalarCollections.Add(GetNonBlankScalars(arg, ctx));
                }

                // A range can have only blank cells, but not each argument can be one blank cell.
                if (hasOnlyBlankCells)
                    return XLError.IncompatibleValue;

                return f(ctx, scalarCollections).ToAnyValue();
            };

            static IEnumerable<ScalarValue> GetNonBlankScalars(AnyValue value, CalcContext ctx)
            {
                if (value.TryPickScalar(out var scalar, out var collection))
                {
                    if (!scalar.IsBlank)
                        yield return scalar;
                }
                else if (collection.TryPickT0(out var array, out var reference))
                {
                    foreach (var element in ctx.GetNonBlankValues(array))
                        yield return element;
                }
                else
                {
                    foreach (var element in ctx.GetNonBlankValues(reference))
                    {
                        if (!element.IsBlank)
                            yield return element;
                    }
                }
            }
        }

        /// <summary>
        /// Adapt a function that accepts areas as arguments (e.g. SUMPRODUCT). The key benefit is
        /// that all <c>ReferenceArray</c> allocation is done once for a function. The method
        /// shouldn't be used for functions that accept 3D references (e.g. SUMSQ). It is still
        /// necessary to check all errors in the <paramref name="f"/>, adapt method doesn't do that
        /// on its own (potential performance problem). The signature uses an array instead of
        /// IReadOnlyList interface for performance reasons (can't JIT access props through interface).
        /// </summary>
        public static CalcEngineFunction Adapt(Func<CalcContext, Array[], AnyValue> f)
        {
            return (ctx, args) =>
            {
                var areas = new Array[args.Length];
                for (var i = 0; i < args.Length; ++i)
                {
                    areas[i] = args[i].TryPickSingleOrMultiValue(out var scalar, out var array, ctx)
                        ? new ScalarArray(scalar, 1, 1)
                        : array;
                }

                return f(ctx, areas);
            };
        }

        /// <summary>
        /// Adapt a function that looks for a value in a table. The third parameter of <paramref name="f"/> is <c>null</c>, if
        /// the number of the row or column of the result is a cell with an error.
        /// </summary>
        public static CalcEngineFunction AdaptLookupInTable(Func<CalcContext, ScalarValue, AnyValue, double?, bool, AnyValue> f)
        {
            return (ctx, args) =>
            {
                if (!ToScalarValue(args[0], ctx).TryPickT0(out var lookupValue, out var error) || lookupValue.TryPickError(out error))
                    return error;

                // An error value is the result, but an error in a cell is only an item of the table.
                if (args[1].IsError)
                    return args[1];

                var isNumber = ToNumber(args[2], ctx).TryPickT0(out var number, out error);
                if (!isNumber && !IsCellWithError(args[2], ctx))
                    return error;

                var isApproximate = true;
                if (args.Length >= 4 && !CoerceToLogical(args[3], ctx).TryPickT0(out isApproximate, out error))
                    return error;

                return f(ctx, lookupValue, args[1], isNumber ? number : null, isApproximate);
            };
        }

        /// <summary>
        /// Is the argument a cell with an error? Some functions change the error of a cell, but they return an error value, for
        /// example the <c>#N/A</c> of <c>MATCH</c> in <c>VLOOKUP("b",A1:C9,MATCH("x",A1:C1,0),FALSE)</c>.
        /// </summary>
        private static bool IsCellWithError(in AnyValue argument, CalcContext ctx) => !argument.IsError && argument.TryPickSingleError(ctx, out _);

        /// <summary>
        /// Adapt a function that returns the error of an argument before other errors, for example before the error of a
        /// text in another argument. A cell with an error is also such an argument.
        /// </summary>
        /// <param name="function">The function. Its result is an error, if one of its arguments is an error.</param>
        /// <param name="indexes">Indexes of the arguments in the order of their errors.</param>
        public static CalcEngineFunction WithErrorOrder(CalcEngineFunction function, params int[] indexes)
        {
            return (ctx, args) =>
            {
                var result = function(ctx, args);
                if (!result.IsError)
                    return result;

                foreach (var index in indexes)
                {
                    if (args[index].TryPickSingleError(ctx, out var error))
                        return error;
                }

                return result;
            };
        }

        /// <summary>
        /// Adapt a function of two numbers that converts the last argument first. Its error is the result, if both
        /// arguments are not numbers.
        /// </summary>
        /// <param name="function">A function that does not accept logical values.</param>
        public static CalcEngineFunction WithLastNumberFirst(CalcEngineFunction function)
        {
            return (ctx, args) =>
            {
                var result = function(ctx, args);
                return result.IsError && args.Length == 2 && !ToNumberWithoutLogical(args[1], ctx).TryPickT0(out _, out var error)
                    ? error
                    : result;
            };
        }

        public static CalcEngineFunction AdaptLastTwoOptional(Func<double, double, double, ScalarValue> f, double defaultValue1, double defaultValue2)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = args.Length > 1 ? ToNumber(args[1], ctx) : defaultValue1;
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = args.Length > 2 ? ToNumber(args[2], ctx) : defaultValue2;
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptLastTwoOptional(Func<CalcContext, double, double, bool, ScalarValue> f, double defaultValue1, bool defaultValue2)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = args.Length > 1 ? ToNumber(args[1], ctx) : defaultValue1;
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                // AnyValue to bool has different semantic than AnyValue to number, e.g. "0" is not valid for bool coercion
                var arg2Converted = args.Length > 2 ? args[2] : defaultValue2;
                if (!CoerceToLogical(arg2Converted, ctx).TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, arg0, arg1, arg2).ToAnyValue();
            };
        }

        public static CalcEngineFunction AdaptLastTwoOptional(Func<double, double, double, double, double, AnyValue> f, double defaultValue0, double defaultValue1)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                // An empty argument is an omitted one, but a blank cell is 0.
                var arg3Optional = defaultValue0;
                if (args.Length >= 4 && !args[3].IsBlank)
                {
                    var arg3Converted = ToNumber(args[3], ctx);
                    if (!arg3Converted.TryPickT0(out var arg3, out var err3))
                        return err3;

                    arg3Optional = arg3;
                }

                var arg4Optional = defaultValue1;
                if (args.Length >= 5 && !args[4].IsBlank)
                {
                    var arg4Converted = ToNumber(args[4], ctx);
                    if (!arg4Converted.TryPickT0(out var arg4, out var err4))
                        return err4;

                    arg4Optional = arg4;
                }

                return f(arg0, arg1, arg2, arg3Optional, arg4Optional);
            };
        }

        public static CalcEngineFunction AdaptLastTwoOptional(Func<double, double, double, double, double, double, AnyValue> f, double defaultValue0, double defaultValue1)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                var arg3Converted = ToNumber(args[3], ctx);
                if (!arg3Converted.TryPickT0(out var arg3, out var err3))
                    return err3;

                var arg4Optional = defaultValue0;
                if (args.Length >= 5)
                {
                    var arg4Converted = ToNumber(args[4], ctx);
                    if (!arg4Converted.TryPickT0(out var arg4, out var err4))
                        return err4;

                    arg4Optional = arg4;
                }

                var arg5Optional = defaultValue1;
                if (args.Length >= 6)
                {
                    var arg5Converted = ToNumber(args[5], ctx);
                    if (!arg5Converted.TryPickT0(out var arg5, out var err5))
                        return err5;

                    arg5Optional = arg5;
                }

                return f(arg0, arg1, arg2, arg3, arg4Optional, arg5Optional);
            };
        }

        public static CalcEngineFunction AdaptLastThreeOptional(Func<CalcContext, double, double, double, double, double, double, AnyValue> f, double defaultValue0, double defaultValue1, double defaultValue2)
        {
            return (ctx, args) =>
            {
                var values = new[] { 0, 0, 0, defaultValue0, defaultValue1, defaultValue2 };
                for (var i = 0; i < args.Length; i++)
                {
                    if (!ToNumber(args[i], ctx).TryPickT0(out values[i], out var error))
                        return error;
                }

                return f(ctx, values[0], values[1], values[2], values[3], values[4], values[5]);
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, double, bool, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = CoerceToLogical(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                return f(ctx, arg0, arg1).ToAnyValue();
            };
        }

        public static CalcEngineFunction Adapt(Func<CalcContext, double, double, double, double, bool, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                var arg3Converted = ToNumber(args[3], ctx);
                if (!arg3Converted.TryPickT0(out var arg3, out var err3))
                    return err3;

                var arg4Converted = CoerceToLogical(args[4], ctx);
                if (!arg4Converted.TryPickT0(out var arg4, out var err4))
                    return err4;

                return f(ctx, arg0, arg1, arg2, arg3, arg4).ToAnyValue();
            };
        }

        /// <summary>
        /// An adapter for <c>PERCENTRANK</c>. The default number of digits is 3.
        /// </summary>
        public static CalcEngineFunction AdaptPercentRank(Func<CalcContext, AnyValue, double, double, AnyValue> f)
        {
            return (ctx, args) =>
            {
                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = args.Length > 2 ? ToNumber(args[2], ctx) : 3;
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                return f(ctx, args[0], arg1, arg2);
            };
        }

        /// <summary>
        /// An adapter for <c>BINOM.DIST.RANGE</c>. The function finds an omitted last argument.
        /// </summary>
        public static CalcEngineFunction AdaptLastOptional(Func<CalcContext, double, double, double, double?, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                // An empty argument is an omitted one, but a blank cell is 0.
                double? arg3 = null;
                if (args.Length > 3 && !args[3].IsBlank)
                {
                    if (!ToNumber(args[3], ctx).TryPickT0(out var arg3Number, out var err3))
                        return err3;

                    arg3 = arg3Number;
                }

                return f(ctx, arg0, arg1, arg2, arg3).ToAnyValue();
            };
        }

        /// <summary>
        /// An adapter for <c>BETA.DIST</c>. The bounds of the interval are optional.
        /// </summary>
        public static CalcEngineFunction AdaptBetaDist(Func<double, double, double, bool, double, double, ScalarValue> f)
        {
            return (ctx, args) =>
            {
                var arg0Converted = ToNumber(args[0], ctx);
                if (!arg0Converted.TryPickT0(out var arg0, out var err0))
                    return err0;

                var arg1Converted = ToNumber(args[1], ctx);
                if (!arg1Converted.TryPickT0(out var arg1, out var err1))
                    return err1;

                var arg2Converted = ToNumber(args[2], ctx);
                if (!arg2Converted.TryPickT0(out var arg2, out var err2))
                    return err2;

                var arg3Converted = CoerceToLogical(args[3], ctx);
                if (!arg3Converted.TryPickT0(out var arg3, out var err3))
                    return err3;

                var arg4Converted = args.Length > 4 ? ToNumber(args[4], ctx) : 0;
                if (!arg4Converted.TryPickT0(out var arg4, out var err4))
                    return err4;

                // An empty argument is an omitted one, but a blank cell is 0.
                var arg5Converted = args.Length > 5 && !args[5].IsBlank ? ToNumber(args[5], ctx) : 1;
                if (!arg5Converted.TryPickT0(out var arg5, out var err5))
                    return err5;

                return f(arg0, arg1, arg2, arg3, arg4, arg5).ToAnyValue();
            };
        }

        /// <summary>
        /// Adapt VDB.
        /// </summary>
        public static CalcEngineFunction AdaptVdb(Func<CalcContext, double, double, double, double, double, double, bool, ScalarValue> f, double defaultFactor)
        {
            const int factorIndex = 5;
            const int noSwitchIndex = 6;
            return (ctx, args) =>
            {
                Span<double> numbers = stackalloc double[noSwitchIndex];
                numbers[factorIndex] = defaultFactor;
                for (var i = 0; i < Math.Min(args.Length, noSwitchIndex); i++)
                {
                    if (!ToNumber(args[i], ctx).TryPickT0(out numbers[i], out var numberError))
                        return numberError;
                }

                if (!CoerceToLogical(args.Length > noSwitchIndex ? args[noSwitchIndex] : false, ctx).TryPickT0(out var noSwitch, out var logicalError))
                    return logicalError;

                return f(ctx, numbers[0], numbers[1], numbers[2], numbers[3], numbers[4], numbers[5], noSwitch).ToAnyValue();
            };
        }

        /// <summary>
        /// Adapt ACCRINT.
        /// </summary>
        public static CalcEngineFunction AdaptAccruedInterest(Func<CalcContext, double, double, double, double, double, double, double, bool, ScalarValue> f, ArgumentCheck check)
        {
            const int calcMethodIndex = 7;
            var adapted = AdaptWithoutLogical(calcMethodIndex, (ctx, x) => f(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6], true), check);
            var adaptedWithoutIssue = AdaptWithoutLogical(calcMethodIndex, (ctx, x) => f(ctx, x[0], x[1], x[2], x[3], x[4], x[5], x[6], false), check);
            return (ctx, args) =>
            {
                // Only an omitted argument is blank. The argument for a blank cell is an array.
                if (args.Length <= calcMethodIndex || args[calcMethodIndex].IsBlank)
                    return adapted(ctx, args[..Math.Min(args.Length, calcMethodIndex)]);

                if (!CoerceToLogical(args[calcMethodIndex], ctx).TryPickT0(out var fromIssue, out var error))
                    return error;

                return (fromIssue ? adapted : adaptedWithoutIssue)(ctx, args[..calcMethodIndex]);
            };
        }

        #endregion

        #region Value converters
        // Each method is named ToSomething and it converts an argument into a desired type (e.g. for ToSomething it should be type Something).
        // Return value is always OneOf<Something, Error>, if there is an error, return it as an error.

        internal static OneOf<Boolean, XLError> CoerceToLogical(in AnyValue value, CalcContext ctx)
        {
            if (!ToScalarValue(in value, ctx).TryPickT0(out var scalar, out var scalarError))
                return scalarError;

            // LibreOffice does accept text, tries to parse it as a number and coerces the number
            // to bool. Excel does not accept number in text argument.
            if (!scalar.TryCoerceLogicalOrBlankOrNumberOrText(out var logical, out var coercionError))
                return coercionError;

            return logical;
        }

        internal static OneOf<double, XLError> ToNumber(in AnyValue value, CalcContext ctx)
        {
            if (value.TryPickScalar(out var scalar, out var collection))
                return scalar.ToNumber(ctx);

            // When user specifies array as an argument in an array formula for a scalar function, use [0,0]
            if (collection.TryPickT0(out var array, out var reference))
                return array[0, 0].ToNumber(ctx);

            if (reference.TryGetSingleCellValue(out var scalarValue, ctx))
                return scalarValue.ToNumber(ctx);

            throw new NotImplementedException("Array formulas not implemented.");
        }

        /// <summary>
        /// Excel does not move the serial date of a text argument of some functions (e.g. <c>EDATE</c>) to the 1904 date
        /// system. So the date is 1462 days before the date of the text, e.g. <c>EDATE("2024-03-15",0)</c> is 2020-03-14.
        /// A text without a date (e.g. <c>"43904"</c> or <c>"12:00"</c>) has the same number in each date system.
        /// </summary>
        /// <param name="function">The function.</param>
        /// <param name="count">The first arguments of the function are dates. This is their number.</param>
        internal static CalcEngineFunction WithUnmovedTextDates(CalcEngineFunction function, int count)
        {
            return (ctx, args) =>
            {
                for (var i = 0; ctx.Use1904DateSystem && i < count && i < args.Length; ++i)
                {
                    if (!ToScalarValue(args[i], ctx).TryPickT0(out var scalar, out _) || !scalar.TryPickText(out var text, out _))
                        continue;

                    // Only a date has a different number in the other date system.
                    if (ScalarValue.TextToNumber(text, ctx.Culture, ctx.TimeProvider, use1904DateSystem: true, isArgument: true).TryPickT0(out var serialDate, out _) &&
                        ScalarValue.TextToNumber(text, ctx.Culture, ctx.TimeProvider, use1904DateSystem: false, isArgument: true).TryPickT0(out var serialDate1900, out _) &&
                        !serialDate.Equals(serialDate1900))
                        args[i] = serialDate - XLHelper.Calendar1904Offset;
                }

                return function(ctx, args);
            };
        }

        /// <summary>
        /// Some functions (e.g. EDATE) don't convert logical to number, not even from a reference.
        /// </summary>
        internal static OneOf<double, XLError> ToNumberWithoutLogical(in AnyValue value, CalcContext ctx)
        {
            if (!ToScalarValue(value, ctx).TryPickT0(out var scalar, out var error))
                return error;

            if (scalar.IsLogical)
                return XLError.IncompatibleValue;

            return scalar.ToNumber(ctx);
        }

        internal static OneOf<string, XLError> ToText(in AnyValue value, CalcContext ctx)
        {
            if (value.TryPickScalar(out var scalar, out var collection))
                return scalar.ToText(ctx.Culture);

            // As for a number, a function that ignores the other items uses [0,0] of an array.
            if (collection.TryPickT0(out var array, out var reference))
                return array[0, 0].ToText(ctx.Culture);

            if (reference.TryGetSingleCellValue(out var scalarValue, ctx))
                return scalarValue.ToText(ctx.Culture);

            throw new NotImplementedException("Array formulas not implemented.");
        }

        internal static OneOf<ScalarValue, XLError> ToScalarValue(in AnyValue value, CalcContext ctx)
        {
            if (value.TryPickScalar(out var scalar, out var collection))
                return scalar;

            if (collection.TryPickT0(out var array, out var reference))
                return array[0, 0];

            if (reference.TryGetSingleCellValue(out var referenceScalar, ctx))
                return referenceScalar;

            return OneOf<ScalarValue, XLError>.FromT1(XLError.IncompatibleValue);
        }

        private static OneOf<List<(AnyValue Range, ScalarValue Criteria)>, XLError> ToCriteria(CalcContext ctx, ReadOnlySpan<AnyValue> args)
        {
            var allCriteria = new List<(AnyValue Range, ScalarValue Criteria)>();

            // The parser accepts only complete pairs.
            for (var i = 0; i < args.Length; i += 2)
            {
                if (!ToScalarValue(args[i + 1], ctx).TryPickT0(out var criteria, out var criteriaError))
                    return criteriaError;

                allCriteria.Add((args[i], criteria));
            }

            return allCriteria;
        }
        #endregion
    }
}
