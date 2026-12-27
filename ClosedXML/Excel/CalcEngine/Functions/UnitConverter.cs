using System;
using System.Collections.Generic;
using System.Collections.Frozen;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The units and the prefixes of the <c>CONVERT</c> function. The names are case-sensitive. The sizes of the units and the
/// order of the operations are the ones of Excel, because both decide the last digits of the result.
/// </summary>
internal static class UnitConverter
{
    private enum Quantity
    {
        Mass, Distance, Time, Pressure, Force, Energy, Power, Magnetism, Volume, Area, Information, Speed,
    }

    private enum Scale
    {
        Celsius, Fahrenheit, Kelvin, Rankine, Reaumur,
    }

    private enum Prefixes
    {
        /// <summary>The unit has no prefix.</summary>
        None,

        /// <summary>The unit can have a decimal prefix, e.g. <c>k</c>.</summary>
        Decimal,

        /// <summary>The unit can have a decimal or a binary prefix, e.g. <c>k</c> or <c>ki</c>.</summary>
        DecimalAndBinary,
    }

    /// <param name="Quantity">Only units of the same quantity can be converted.</param>
    /// <param name="Factor">Size of the unit in the base unit of the quantity.</param>
    /// <param name="Prefixes">The prefixes that the unit can have.</param>
    /// <param name="Exponent">Exponent of the prefix, e.g. 2 for <c>km2</c>, because 1 km² is (1000 m)².</param>
    private readonly record struct Unit(Quantity Quantity, double Factor, Prefixes Prefixes = Prefixes.None, int Exponent = 1);

    /// <summary>
    /// The size of a prefix. One of the exponents is 0.
    /// </summary>
    private readonly record struct Prefix(int DecimalExponent, int BinaryExponent)
    {
        /// <summary>
        /// Get the factor between two prefixes. Two decimal prefixes give one power of 10.
        /// </summary>
        internal static double GetFactor(Prefix source, Prefix target)
        {
            return source.BinaryExponent == 0 && target.BinaryExponent == 0
                ? GetPowerOf10(source.DecimalExponent - target.DecimalExponent)
                : RegisterMath.Divide(source.GetSize(), target.GetSize());
        }

        private double GetSize() => Math.ScaleB(GetPowerOf10(DecimalExponent), BinaryExponent);
    }

    private static readonly FrozenDictionary<string, Scale> Scales = new Dictionary<string, Scale>
    {
        ["C"] = Scale.Celsius,
        ["cel"] = Scale.Celsius,
        ["F"] = Scale.Fahrenheit,
        ["fah"] = Scale.Fahrenheit,
        ["K"] = Scale.Kelvin,
        ["kel"] = Scale.Kelvin,
        ["Rank"] = Scale.Rankine,
        ["Reau"] = Scale.Reaumur,
    }.ToFrozenDictionary(StringComparer.Ordinal);

    private static readonly FrozenDictionary<string, Unit>.AlternateLookup<ReadOnlySpan<char>> Units =
        CreateUnits().GetAlternateLookup<ReadOnlySpan<char>>();

    /// <summary>
    /// The decimal prefixes. <c>da</c> is before <c>d</c>, because the first prefix that gives a unit is used.
    /// </summary>
    private static readonly (string Name, int Exponent)[] DecimalPrefixes =
    [
        ("da", 1), ("Y", 24), ("Z", 21), ("E", 18), ("P", 15), ("T", 12), ("G", 9), ("M", 6), ("k", 3), ("h", 2), ("e", 1),
        ("d", -1), ("c", -2), ("m", -3), ("u", -6), ("n", -9), ("p", -12), ("f", -15), ("a", -18), ("z", -21), ("y", -24),
    ];

    private static readonly (string Name, int Exponent)[] BinaryPrefixes =
    [
        ("Yi", 80), ("Zi", 70), ("Ei", 60), ("Pi", 50), ("Ti", 40), ("Gi", 30), ("Mi", 20), ("ki", 10),
    ];

    /// <summary>
    /// Convert a number from one unit to another.
    /// </summary>
    /// <returns>The converted number, or <c>null</c> if a unit doesn't exist or the units have a different quantity.</returns>
    internal static double? Convert(double number, string fromName, string toName)
    {
        if (TryGetScale(fromName, out var fromScale, out var fromExponent) &&
            TryGetScale(toName, out var toScale, out var toExponent))
            return ConvertTemperature(number, fromScale, fromExponent, toScale, toExponent);

        if (!TryGetUnit(fromName, out var source, out var sourcePrefix) ||
            !TryGetUnit(toName, out var target, out var targetPrefix))
            return null;

        // The name of the parsec is also the name of 1E-12 calories.
        const string parsecOrPicocalorie = "pc";
        const string calorie = "c";
        const int picoExponent = -12;
        if (fromName == parsecOrPicocalorie && target.Quantity == Quantity.Energy)
            (source, sourcePrefix) = (Units[calorie], new Prefix(picoExponent, 0));
        else if (toName == parsecOrPicocalorie && source.Quantity == Quantity.Energy)
            (target, targetPrefix) = (Units[calorie], new Prefix(picoExponent, 0));

        if (source.Quantity != target.Quantity)
            return null;

        // The division is the first step for a number that has a product outside the range of a double.
        var product = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(number, source.Factor));
        var converted = double.IsFinite(product)
            ? RegisterMath.Divide(product, target.Factor)
            : RegisterMath.Multiply(XLMath.ToZeroIfSubnormal(RegisterMath.Divide(number, target.Factor)), source.Factor);
        var prefixFactor = Prefix.GetFactor(sourcePrefix, targetPrefix);
        return XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(XLMath.ToZeroIfSubnormal(converted), prefixFactor));
    }

    private static double ConvertTemperature(double number, Scale from, int fromExponent, Scale to, int toExponent)
    {
        // Only the scale of kelvin has a calculation for the same scale.
        if (from == to && from != Scale.Kelvin)
            return number;

        // Excel ignores the prefix of a kelvin in a conversion to these two scales and from the last one. 1 kK is 1.8 Rank.
        if (to is Scale.Rankine or Scale.Reaumur)
            fromExponent = 0;

        if (from is Scale.Reaumur)
            toExponent = 0;

        if (fromExponent != 0)
            number = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(number, GetPowerOf10(fromExponent)));

        var converted = ConvertScale(number, from, to);
        if (toExponent != 0)
            converted = RegisterMath.Divide(converted, GetPowerOf10(toExponent));

        return XLMath.ToZeroIfSubnormal(converted);
    }

    /// <summary>
    /// Convert a temperature. Each operation rounds its result.
    /// </summary>
    private static double ConvertScale(double number, Scale from, Scale to)
    {
        const double degree = 1.8;
        const double reaumurDegree = 0.8;
        const double freezingFahrenheit = 32;
        const double freezingKelvin = 273.15;
        const double freezingRankine = 459.67;
        return (from, to) switch
        {
            (Scale.Celsius, Scale.Fahrenheit) => RegisterMath.Add(RegisterMath.Multiply(number, degree), freezingFahrenheit),
            (Scale.Celsius, Scale.Kelvin) => RegisterMath.Add(number, freezingKelvin),
            (Scale.Celsius, Scale.Rankine) => RegisterMath.Multiply(RegisterMath.Add(number, freezingKelvin), degree),
            (Scale.Celsius, Scale.Reaumur) => RegisterMath.Multiply(number, reaumurDegree),
            (Scale.Fahrenheit, Scale.Celsius) => RegisterMath.Divide(RegisterMath.Subtract(number, freezingFahrenheit), degree),
            (Scale.Fahrenheit, Scale.Kelvin) => RegisterMath.Add(RegisterMath.Divide(RegisterMath.Subtract(number, freezingFahrenheit), degree), freezingKelvin),
            (Scale.Fahrenheit, Scale.Rankine) => RegisterMath.Add(number, freezingRankine),
            (Scale.Fahrenheit, Scale.Reaumur) => RegisterMath.Divide(RegisterMath.Multiply(RegisterMath.Subtract(number, freezingFahrenheit), reaumurDegree), degree),
            (Scale.Kelvin, Scale.Celsius) => RegisterMath.Subtract(number, freezingKelvin),
            (Scale.Kelvin, Scale.Fahrenheit) => RegisterMath.Add(RegisterMath.Multiply(RegisterMath.Subtract(number, freezingKelvin), degree), freezingFahrenheit),
            (Scale.Kelvin, Scale.Rankine) => RegisterMath.Multiply(number, degree),
            (Scale.Kelvin, Scale.Reaumur) => RegisterMath.Multiply(RegisterMath.Subtract(number, freezingKelvin), reaumurDegree),
            (Scale.Rankine, Scale.Celsius) => RegisterMath.Subtract(RegisterMath.Divide(number, degree), freezingKelvin),
            (Scale.Rankine, Scale.Fahrenheit) => RegisterMath.Subtract(number, freezingRankine),
            (Scale.Rankine, Scale.Kelvin) => RegisterMath.Divide(number, degree),
            (Scale.Rankine, Scale.Reaumur) => RegisterMath.Multiply(RegisterMath.Subtract(RegisterMath.Divide(number, degree), freezingKelvin), reaumurDegree),
            (Scale.Reaumur, Scale.Celsius) => RegisterMath.Divide(number, reaumurDegree),
            (Scale.Reaumur, Scale.Fahrenheit) => RegisterMath.Add(RegisterMath.Divide(RegisterMath.Multiply(number, degree), reaumurDegree), freezingFahrenheit),
            (Scale.Reaumur, Scale.Kelvin) => RegisterMath.Add(RegisterMath.Divide(number, reaumurDegree), freezingKelvin),
            (Scale.Reaumur, Scale.Rankine) => RegisterMath.Multiply(RegisterMath.Add(RegisterMath.Divide(number, reaumurDegree), freezingKelvin), degree),
            _ => number,
        };
    }

    /// <summary>
    /// Get a power of 10 with the rounding of Excel. The number for 10^126 is not the nearest one.
    /// </summary>
    private static double GetPowerOf10(int exponent) => RegisterNumber.From(1UL).MultiplyByPowerOf10(exponent).ToDouble();

    private static bool TryGetScale(string name, out Scale scale, out int decimalExponent)
    {
        decimalExponent = 0;
        if (Scales.TryGetValue(name, out scale))
            return true;

        foreach (var (prefix, exponent) in DecimalPrefixes)
        {
            if (name.StartsWith(prefix, StringComparison.Ordinal) && name.AsSpan(prefix.Length) is "K" or "kel")
            {
                scale = Scale.Kelvin;
                decimalExponent = exponent;
                return true;
            }
        }

        return false;
    }

    private static bool TryGetUnit(string name, out Unit unit, out Prefix prefix)
    {
        // A name without a prefix has a priority, e.g. "cal" is a calorie and "ha" is a hectare.
        prefix = default;
        if (Units.TryGetValue(name, out unit))
            return true;

        if (TryGetPrefixedUnit(name, BinaryPrefixes, Prefixes.DecimalAndBinary, out unit, out var exponent))
        {
            prefix = new Prefix(0, exponent);
            return true;
        }

        if (TryGetPrefixedUnit(name, DecimalPrefixes, Prefixes.Decimal, out unit, out exponent))
        {
            prefix = new Prefix(exponent, 0);
            return true;
        }

        return false;
    }

    private static bool TryGetPrefixedUnit(string name, (string Name, int Exponent)[] prefixes, Prefixes requiredPrefixes, out Unit unit, out int exponent)
    {
        foreach (var (prefix, prefixExponent) in prefixes)
        {
            if (name.StartsWith(prefix, StringComparison.Ordinal) &&
                Units.TryGetValue(name.AsSpan(prefix.Length), out unit) &&
                unit.Prefixes >= requiredPrefixes)
            {
                exponent = prefixExponent * unit.Exponent;
                return true;
            }
        }

        unit = default;
        exponent = 0;
        return false;
    }

    private static FrozenDictionary<string, Unit> CreateUnits()
    {
        var units = new Dictionary<string, Unit>(StringComparer.Ordinal);

        // Mass in grams. The atomic mass unit and the electron volt are from CODATA 2006.
        Add(new Unit(Quantity.Mass, 1, Prefixes.Decimal), "g");
        Add(new Unit(Quantity.Mass, 14593.902937206363), "sg");
        Add(new Unit(Quantity.Mass, 453.59237), "lbm");
        Add(new Unit(Quantity.Mass, 1.660538782E-24, Prefixes.Decimal), "u");
        Add(new Unit(Quantity.Mass, 28.349523125), "ozm");
        Add(new Unit(Quantity.Mass, 0.06479891), "grain");
        Add(new Unit(Quantity.Mass, 45359.237), "cwt", "shweight");
        Add(new Unit(Quantity.Mass, 50802.34544), "uk_cwt", "lcwt", "hweight");
        Add(new Unit(Quantity.Mass, 6350.29318), "stone");
        Add(new Unit(Quantity.Mass, 907184.74), "ton");
        Add(new Unit(Quantity.Mass, 1016046.9088), "uk_ton", "LTON", "brton");

        // Distance in angstroms
        Add(new Unit(Quantity.Distance, 1E10, Prefixes.Decimal), "m");
        Add(new Unit(Quantity.Distance, 16093440000000), "mi");
        Add(new Unit(Quantity.Distance, 18520000000000), "Nmi");
        Add(new Unit(Quantity.Distance, 254000000), "in");
        Add(new Unit(Quantity.Distance, 3048000000), "ft");
        Add(new Unit(Quantity.Distance, 9144000000), "yd");
        Add(new Unit(Quantity.Distance, 1, Prefixes.Decimal), "ang");
        Add(new Unit(Quantity.Distance, 11430000000), "ell");
        Add(new Unit(Quantity.Distance, 9.4607304725808E25, Prefixes.Decimal), "ly");
        Add(new Unit(Quantity.Distance, 3.0856775812815533E26, Prefixes.Decimal), "parsec", "pc");
        Add(new Unit(Quantity.Distance, 3527777.777777778), "Picapt", "Pica");
        Add(new Unit(Quantity.Distance, 42333333.333333336), "pica");
        Add(new Unit(Quantity.Distance, 16093472186944.373), "survey_mi");

        // Time in seconds
        Add(new Unit(Quantity.Time, 31557600), "yr");
        Add(new Unit(Quantity.Time, 86400), "day", "d");
        Add(new Unit(Quantity.Time, 3600), "hr");
        Add(new Unit(Quantity.Time, 60), "mn", "min");
        Add(new Unit(Quantity.Time, 1, Prefixes.Decimal), "sec", "s");

        // Pressure in pascals
        Add(new Unit(Quantity.Pressure, 1, Prefixes.Decimal), "Pa", "p");
        Add(new Unit(Quantity.Pressure, 101325, Prefixes.Decimal), "atm", "at");

        // The technical atmosphere has 98066.5 Pa, but Excel uses this value.
        Add(new Unit(Quantity.Pressure, 98066.51), "SI_at");
        Add(new Unit(Quantity.Pressure, 133.322, Prefixes.Decimal), "mmHg");
        Add(new Unit(Quantity.Pressure, 6894.757293168362), "psi");
        Add(new Unit(Quantity.Pressure, 133.32236842105263), "Torr");

        // Force in dynes
        Add(new Unit(Quantity.Force, 100000, Prefixes.Decimal), "N");
        Add(new Unit(Quantity.Force, 1, Prefixes.Decimal), "dyn", "dy");
        Add(new Unit(Quantity.Force, 444822.16152605), "lbf");
        Add(new Unit(Quantity.Force, 980.665, Prefixes.Decimal), "pond");

        // Energy in ergs
        Add(new Unit(Quantity.Energy, 1E7, Prefixes.Decimal), "J");
        Add(new Unit(Quantity.Energy, 1, Prefixes.Decimal), "e");
        Add(new Unit(Quantity.Energy, 41840000, Prefixes.Decimal), "c");
        Add(new Unit(Quantity.Energy, 41868000, Prefixes.Decimal), "cal");
        Add(new Unit(Quantity.Energy, 1.602176487E-12, Prefixes.Decimal), "eV", "ev");
        Add(new Unit(Quantity.Energy, 26845195376961.73), "HPh", "hh");
        Add(new Unit(Quantity.Energy, 36000000000, Prefixes.Decimal), "Wh", "wh");
        Add(new Unit(Quantity.Energy, 13558179.483314004), "flb");
        Add(new Unit(Quantity.Energy, 10550558526.2), "BTU", "btu");

        // Power in watts
        Add(new Unit(Quantity.Power, 745.6998715822702), "HP", "h");
        Add(new Unit(Quantity.Power, 735.49875), "PS");
        Add(new Unit(Quantity.Power, 1, Prefixes.Decimal), "W", "w");

        // Magnetism in gauss
        Add(new Unit(Quantity.Magnetism, 10000, Prefixes.Decimal), "T");
        Add(new Unit(Quantity.Magnetism, 1, Prefixes.Decimal), "ga");

        // Volume in liters
        Add(new Unit(Quantity.Volume, 0.00492892159375), "tsp");
        Add(new Unit(Quantity.Volume, 0.005), "tspm");
        Add(new Unit(Quantity.Volume, 0.01478676478125), "tbs");
        Add(new Unit(Quantity.Volume, 0.0295735295625), "oz");
        Add(new Unit(Quantity.Volume, 0.2365882365), "cup");
        Add(new Unit(Quantity.Volume, 0.473176473), "pt", "us_pt");
        Add(new Unit(Quantity.Volume, 0.56826125, Prefixes.Decimal), "uk_pt");
        Add(new Unit(Quantity.Volume, 0.946352946), "qt");
        Add(new Unit(Quantity.Volume, 1.1365225), "uk_qt");
        Add(new Unit(Quantity.Volume, 3.785411784), "gal");
        Add(new Unit(Quantity.Volume, 4.54609), "uk_gal");
        Add(new Unit(Quantity.Volume, 1, Prefixes.Decimal), "l", "L", "lt");
        Add(new Unit(Quantity.Volume, 158.987294928), "barrel");
        Add(new Unit(Quantity.Volume, 35.23907016688), "bushel");
        Add(new Unit(Quantity.Volume, 2831.6846592), "GRT", "regton");
        Add(new Unit(Quantity.Volume, 1132.67386368), "MTON");
        Add(new Unit(Quantity.Volume, 1E-27, Prefixes.Decimal, 3), "ang3", "ang^3");
        Add(new Unit(Quantity.Volume, 28.316846592), "ft3", "ft^3");
        Add(new Unit(Quantity.Volume, 0.016387064), "in3", "in^3");
        Add(new Unit(Quantity.Volume, 8.467866646237152E50), "ly3", "ly^3");
        Add(new Unit(Quantity.Volume, 1000, Prefixes.Decimal, 3), "m3", "m^3");
        Add(new Unit(Quantity.Volume, 4168181825440.5796), "mi3", "mi^3");
        Add(new Unit(Quantity.Volume, 764.554857984), "yd3", "yd^3");
        Add(new Unit(Quantity.Volume, 6352182208000), "Nmi3", "Nmi^3");
        Add(new Unit(Quantity.Volume, 4.39039566186557E-08), "Picapt3", "Picapt^3", "Pica3", "Pica^3");

        // Area in square angstroms
        Add(new Unit(Quantity.Area, 4.0468564224E23), "uk_acre");
        Add(new Unit(Quantity.Area, 4.046872609874252E23), "us_acre");
        Add(new Unit(Quantity.Area, 1E22, Prefixes.Decimal), "ar");
        Add(new Unit(Quantity.Area, 1E24), "ha");
        Add(new Unit(Quantity.Area, 2.5E23), "Morgen");
        Add(new Unit(Quantity.Area, 1, Prefixes.Decimal, 2), "ang2", "ang^2");
        Add(new Unit(Quantity.Area, 9.290304E18), "ft2", "ft^2");
        Add(new Unit(Quantity.Area, 6.4516E16), "in2", "in^2");
        Add(new Unit(Quantity.Area, 8.95054210748189E51), "ly2", "ly^2");
        Add(new Unit(Quantity.Area, 1E20, Prefixes.Decimal, 2), "m2", "m^2");
        Add(new Unit(Quantity.Area, 2.589988110336E26), "mi2", "mi^2");
        Add(new Unit(Quantity.Area, 3.429904E26), "Nmi2", "Nmi^2");
        Add(new Unit(Quantity.Area, 12445216049382.715), "Picapt2", "Picapt^2", "Pica2", "Pica^2");
        Add(new Unit(Quantity.Area, 8.3612736E19), "yd2", "yd^2");

        // Information in bits
        Add(new Unit(Quantity.Information, 1, Prefixes.DecimalAndBinary), "bit");
        Add(new Unit(Quantity.Information, 8, Prefixes.DecimalAndBinary), "byte");

        // Speed in meters per second
        Add(new Unit(Quantity.Speed, 0.5147733333333333), "admkn");
        Add(new Unit(Quantity.Speed, 0.5144444444444445), "kn");
        Add(new Unit(Quantity.Speed, 0.0002777777777777778, Prefixes.Decimal), "m/h", "m/hr");
        Add(new Unit(Quantity.Speed, 1, Prefixes.Decimal), "m/s", "m/sec");
        Add(new Unit(Quantity.Speed, 0.44704, Prefixes.Decimal), "mph");

        return units.ToFrozenDictionary(StringComparer.Ordinal);

        void Add(Unit unit, params ReadOnlySpan<string> names)
        {
            foreach (var name in names)
                units.Add(name, unit);
        }
    }
}
