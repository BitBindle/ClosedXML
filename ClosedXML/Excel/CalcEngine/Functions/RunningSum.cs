namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A sum that knows its last addition. The sum adds the numbers from the first to the last.
/// </summary>
/// <param name="Previous">The sum of the numbers before the last number.</param>
/// <param name="Last">The last number.</param>
/// <param name="Count">The count of the numbers.</param>
internal readonly record struct RunningSum(double Previous, double Last, int Count) : ITallyState<RunningSum>
{
    /// <summary>
    /// The result of the last addition without a correction. The functions with a criterion use it, e.g. <c>SUMIF</c> and <c>DSUM</c>.
    /// </summary>
    public double Total => RegisterMath.Add(Previous, Last);

    /// <summary>
    /// The result of the last addition, or zero if it is almost zero. The rule is the same as for the last addition of a
    /// formula. It agrees with the recorded results of <c>SUM</c>, <c>AVERAGE</c>, <c>SUBTOTAL</c> and <c>AGGREGATE</c>.
    /// </summary>
    public double Corrected => XLMath.ToZeroIfAlmostZero(Total, Previous);

    public RunningSum Tally(double number) => new(Total, number, Count + 1);
}
