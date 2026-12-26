using System;
using System.Numerics;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The discrete Fourier transform of a series with any length. The time grows with <c>n*log(n)</c>.
/// </summary>
internal static class FourierTransform
{
    /// <summary>
    /// Transform a series with the method of Bluestein. It changes the transform into a convolution, and that can have more items.
    /// </summary>
    internal static Complex[] Transform(CalcContext ctx, ReadOnlySpan<double> values)
    {
        var count = values.Length;
        var chirp = ctx.AllocateArray<Complex>(count);
        for (var i = 0; i < count; ++i)
            chirp[i] = Complex.FromPolarCoordinates(1, -Math.PI * ((long)i * i % (2L * count)) / count);

        var size = (int)BitOperations.RoundUpToPowerOf2((uint)(2 * count - 1));
        var signal = ctx.AllocateArray<Complex>(size);
        var filter = ctx.AllocateArray<Complex>(size);
        for (var i = 0; i < count; ++i)
        {
            signal[i] = values[i] * chirp[i];
            filter[i] = Complex.Conjugate(chirp[i]);
            filter[(size - i) % size] = filter[i];
        }

        TransformPowerOf2(ctx, signal);
        TransformPowerOf2(ctx, filter);

        // The transform of the conjugate gives the conjugate of the inverse transform.
        for (var i = 0; i < size; ++i)
            signal[i] = Complex.Conjugate(signal[i] * filter[i]);

        TransformPowerOf2(ctx, signal);
        for (var i = 0; i < count; ++i)
            chirp[i] *= Complex.Conjugate(signal[i]) / size;

        return chirp;
    }

    /// <summary>
    /// Get the sum of the products of all points with a distance of 0, 1, 2... points.
    /// </summary>
    internal static double[] AutoCorrelate(CalcContext ctx, ReadOnlySpan<double> values)
    {
        var size = (int)BitOperations.RoundUpToPowerOf2((uint)(2 * values.Length));
        var items = ctx.AllocateArray<Complex>(size);
        for (var i = 0; i < values.Length; ++i)
            items[i] = values[i];

        TransformPowerOf2(ctx, items);
        for (var i = 0; i < size; ++i)
            items[i] = items[i] * Complex.Conjugate(items[i]);

        TransformPowerOf2(ctx, items);
        var result = ctx.AllocateArray<double>(values.Length);
        for (var i = 0; i < result.Length; ++i)
            result[i] = items[i].Real / size;

        return result;
    }

    /// <summary>
    /// The method of Cooley and Tukey for a length that is a power of 2.
    /// </summary>
    private static void TransformPowerOf2(CalcContext ctx, Complex[] items)
    {
        for (int i = 1, reversed = 0; i < items.Length; ++i)
        {
            var bit = items.Length >> 1;
            for (; (reversed & bit) != 0; bit >>= 1)
                reversed ^= bit;

            reversed ^= bit;
            if (i < reversed)
                (items[i], items[reversed]) = (items[reversed], items[i]);
        }

        var factors = ctx.AllocateArray<Complex>(items.Length / 2);
        for (var i = 0; i < factors.Length; ++i)
            factors[i] = Complex.FromPolarCoordinates(1, -2 * Math.PI * i / items.Length);

        for (var half = 1; half < items.Length; half *= 2)
        {
            ctx.ThrowIfCancelled();
            var stride = items.Length / (2 * half);
            for (var start = 0; start < items.Length; start += 2 * half)
            {
                for (var i = 0; i < half; ++i)
                {
                    var odd = items[start + half + i] * factors[i * stride];
                    items[start + half + i] = items[start + i] - odd;
                    items[start + i] += odd;
                }
            }
        }
    }
}
