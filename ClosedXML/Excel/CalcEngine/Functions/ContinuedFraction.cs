using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A continued fraction <c>a0/(b0+a1/(b1+...))</c> with the steps of Excel. The method is from Lentz, with the change of
/// Thompson and Barnett for a zero.
/// </summary>
internal struct ContinuedFraction
{
    /// <summary>
    /// The method uses this value for a smaller number.
    /// </summary>
    private const double Tiny = 1E-30;

    private double _numerator;

    private double _denominator;

    /// <summary>
    /// The value of the steps until now.
    /// </summary>
    internal double Value { get; private set; }

    /// <summary>
    /// The quotient of the value and the previous value.
    /// </summary>
    internal double Factor { get; private set; }

    /// <summary>
    /// The last step did not change the value.
    /// </summary>
    internal readonly bool IsDone => Factor == 1;

    internal static ContinuedFraction Start()
    {
        return new ContinuedFraction { Value = Tiny, _numerator = Tiny };
    }

    internal void AddStep(double numerator, double denominator)
    {
        _denominator = GetNotZero(RegisterMath.Add(denominator, RegisterMath.Multiply(numerator, _denominator)));
        _numerator = GetNotZero(RegisterMath.Add(denominator, RegisterMath.Divide(numerator, _numerator)));
        _denominator = RegisterMath.Divide(1, _denominator);
        Factor = RegisterMath.Multiply(_numerator, _denominator);
        Value = RegisterMath.Multiply(Value, Factor);

        static double GetNotZero(double value) => Math.Abs(value) < Tiny ? Tiny : value;
    }
}
