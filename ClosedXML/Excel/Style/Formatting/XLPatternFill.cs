namespace ClosedXML.Excel.Formatting;

/// <summary>
/// A pattern fill format.
/// </summary>
internal record XLPatternFill
{
    /// <summary>
    /// Foreground color of the pattern (i.e., if pattern is a grid, this is the color to draw
    /// lines of the grid).
    /// </summary>
    internal required XLColor PatternColor { get; init; }

    /// <summary>
    /// Background color of the pattern.
    /// </summary>
    internal required XLColor BackgroundColor { get; init; }

    /// <summary>
    /// Shape of the pattern.
    /// </summary>
    internal required XLFillPatternValues PatternType { get; init; }

    /// <summary>
    /// Does a differential format set the pattern color to the automatic color? If not, a <see cref="PatternColor"/>
    /// without a value means that the format does not change the color. A cell format does not use this property.
    /// </summary>
    internal bool HasAutomaticPatternColor { get; init; }

    /// <summary>
    /// Does a differential format set the background color to the automatic color? See <see cref="HasAutomaticPatternColor"/>.
    /// </summary>
    internal bool HasAutomaticBackgroundColor { get; init; }

    internal XLPatternFill WithModifiedPattern(XLFillPatternValues patternType)
    {
        if (PatternType == XLFillPatternValues.None && patternType != XLFillPatternValues.None)
        {
            // Keep the original behavior. Just having a non-none pattern type doesn't actually
            // affects color of cells visually, it needs at least background color.
            return this with
            {
                BackgroundColor = XLColor.FromTheme(XLThemeColor.Text1),
                HasAutomaticBackgroundColor = false,
                PatternType = patternType
            };
        }

        return this with { PatternType = patternType };
    }

    internal XLPatternFill WithModifiedBgColor(XLColor newBgColor)
    {
        XLFillPatternValues newPattern;
        if (newBgColor.IsAuto && PatternType == XLFillPatternValues.Solid)
        {
            // Fill is single color, and that color will be is transparent -> there is no fill.
            newPattern = XLFillPatternValues.None;
        }
        else if (!newBgColor.IsAuto && PatternType == XLFillPatternValues.None)
        {
            // Color is not transparent, but fill is none -> make it solid
            newPattern = XLFillPatternValues.Solid;
        }
        else
        {
            newPattern = PatternType;
        }

        return this with
        {
            PatternType = newPattern,
            BackgroundColor = newBgColor,
            HasAutomaticBackgroundColor = false
        };
    }
}
