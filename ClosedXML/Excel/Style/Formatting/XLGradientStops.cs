using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;

namespace ClosedXML.Excel.Formatting;

/// <summary>
/// The color stops of a gradient fill, sorted by position. Two collections are equal when they have the same colors at the
/// same positions. The order of the stops in the file does not change the gradient. It is a custom class because that way
/// the gradient fills do not have to implement custom hash code and equality methods.
/// </summary>
internal sealed class XLGradientStops : IEnumerable<KeyValuePair<FractionOfOne, XLColor>>, IEquatable<XLGradientStops>
{
    private readonly KeyValuePair<FractionOfOne, XLColor>[] _stops;

    /// <param name="stops">
    /// The key is a position of color gradient from position 0 to 1. If stops are not available
    /// for values for 0 and 1, the gradient uses black color for them. The collection can be empty.
    /// </param>
    internal XLGradientStops(IReadOnlyDictionary<FractionOfOne, XLColor> stops)
    {
        _stops = stops.OrderBy(static stop => stop.Key.Value).ToArray();
    }

    public bool Equals(XLGradientStops? other)
    {
        if (other is null || other._stops.Length != _stops.Length)
            return false;

        for (var i = 0; i < _stops.Length; ++i)
        {
            if (!_stops[i].Key.Equals(other._stops[i].Key) || !_stops[i].Value.Equals(other._stops[i].Value))
                return false;
        }

        return true;
    }

    public override bool Equals(object? obj)
    {
        return Equals(obj as XLGradientStops);
    }

    public override int GetHashCode()
    {
        var hashCode = new HashCode();
        foreach (var (position, color) in _stops)
        {
            hashCode.Add(position);
            hashCode.Add(color);
        }

        return hashCode.ToHashCode();
    }

    public IEnumerator<KeyValuePair<FractionOfOne, XLColor>> GetEnumerator()
    {
        return _stops.AsEnumerable().GetEnumerator();
    }

    IEnumerator IEnumerable.GetEnumerator()
    {
        return GetEnumerator();
    }
}
