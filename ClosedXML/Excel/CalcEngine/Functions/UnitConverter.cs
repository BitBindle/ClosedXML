using System;
using System.Collections.Generic;
using System.Collections.Frozen;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The units and the prefixes of the <c>CONVERT</c> function. The names are case-sensitive.
/// </summary>
internal static class UnitConverter
{
    private const double Inch = 0.0254;
    private const double Foot = 0.3048;
    private const double Yard = 0.9144;
    private const double Mile = 1609.344;
    private const double NauticalMile = 1852;
    private const double SurveyMile = 6336000d / 3937;
    private const double LightYear = 9460730472580800;
    private const double Angstrom = 1e-10;
    private const double Pica = Inch / 72;
    private const double Pound = 453.59237;
    private const double PoundForce = 4.4482216152605;
    private const double Gallon = 0.003785411784;
    private const double ImperialGallon = 0.00454609;
    private const double Hour = 3600;
    private const double Atmosphere = 101325;
    private const double ThermochemicalCalorie = 4.184;
    private const double Horsepower = 550 * Foot * PoundForce;

    private enum Quantity
    {
        Mass, Distance, Time, Pressure, Force, Energy, Power, Magnetism, Temperature, Volume, Area, Information, Speed,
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
    /// <param name="Zero">The base unit value of 0 in this unit. It is not 0 only for a temperature.</param>
    private readonly record struct Unit(Quantity Quantity, double Factor, Prefixes Prefixes = Prefixes.None, int Exponent = 1, double Zero = 0);

    private static readonly FrozenDictionary<string, Unit> Units = CreateUnits();

    private static readonly Unit Picocalorie = new(Quantity.Energy, ThermochemicalCalorie * 1e-12);

    /// <summary>
    /// The decimal prefixes. <c>da</c> is before <c>d</c>, because the first prefix that gives a unit is used.
    /// </summary>
    private static readonly (string Name, double Factor)[] DecimalPrefixes =
    [
        ("da", 1e1), ("Y", 1e24), ("Z", 1e21), ("E", 1e18), ("P", 1e15), ("T", 1e12), ("G", 1e9), ("M", 1e6), ("k", 1e3),
        ("h", 1e2), ("e", 1e1), ("d", 1e-1), ("c", 1e-2), ("m", 1e-3), ("u", 1e-6), ("n", 1e-9), ("p", 1e-12),
        ("f", 1e-15), ("a", 1e-18), ("z", 1e-21), ("y", 1e-24),
    ];

    private static readonly (string Name, double Factor)[] BinaryPrefixes =
    [
        ("Yi", Math.Pow(2, 80)), ("Zi", Math.Pow(2, 70)), ("Ei", Math.Pow(2, 60)), ("Pi", Math.Pow(2, 50)),
        ("Ti", Math.Pow(2, 40)), ("Gi", Math.Pow(2, 30)), ("Mi", Math.Pow(2, 20)), ("ki", Math.Pow(2, 10)),
    ];

    /// <summary>
    /// Convert a number from one unit to another.
    /// </summary>
    /// <returns>The converted number, or <c>null</c> if a unit doesn't exist or the units have a different quantity.</returns>
    internal static double? Convert(double number, string fromName, string toName)
    {
        if (!TryGetUnit(fromName, out var source) || !TryGetUnit(toName, out var target))
            return null;

        // The name of the parsec is also the name of 1E-12 calories.
        const string parsecOrPicocalorie = "pc";
        if (fromName == parsecOrPicocalorie && target.Quantity == Quantity.Energy)
            source = Picocalorie;
        else if (toName == parsecOrPicocalorie && source.Quantity == Quantity.Energy)
            target = Picocalorie;

        if (source.Quantity != target.Quantity)
            return null;

        // Excel ignores the prefix of a kelvin in a conversion from or to these two units, e.g. 1 kK is 1.8 Rank.
        if (fromName is "Rank" or "Reau" && target.Prefixes != Prefixes.None)
            target = target with { Factor = 1 };
        else if (toName is "Rank" or "Reau" && source.Prefixes != Prefixes.None)
            source = source with { Factor = 1 };

        if (source == target)
            return number;

        return ((number * source.Factor) + (source.Zero - target.Zero)) / target.Factor;
    }

    private static bool TryGetUnit(string name, out Unit unit)
    {
        // A name without a prefix has a priority, e.g. "cal" is a calorie and "ha" is a hectare.
        if (Units.TryGetValue(name, out unit))
            return true;

        return TryGetPrefixedUnit(name, BinaryPrefixes, Prefixes.DecimalAndBinary, out unit) ||
               TryGetPrefixedUnit(name, DecimalPrefixes, Prefixes.Decimal, out unit);
    }

    private static bool TryGetPrefixedUnit(string name, (string Name, double Factor)[] prefixes, Prefixes requiredPrefixes, out Unit unit)
    {
        foreach (var (prefix, factor) in prefixes)
        {
            if (name.StartsWith(prefix, StringComparison.Ordinal) &&
                Units.TryGetValue(name[prefix.Length..], out var baseUnit) &&
                baseUnit.Prefixes >= requiredPrefixes)
            {
                unit = baseUnit with { Factor = baseUnit.Factor * Math.Pow(factor, baseUnit.Exponent) };
                return true;
            }
        }

        unit = default;
        return false;
    }

    private static FrozenDictionary<string, Unit> CreateUnits()
    {
        var units = new Dictionary<string, Unit>(StringComparer.Ordinal);

        // Mass in grams. The atomic mass unit and the electron volt are from CODATA 2006.
        Add(new Unit(Quantity.Mass, 1, Prefixes.Decimal), "g");
        Add(new Unit(Quantity.Mass, Pound * 9.80665 / Foot), "sg");
        Add(new Unit(Quantity.Mass, Pound), "lbm");
        Add(new Unit(Quantity.Mass, 1.660538782e-24, Prefixes.Decimal), "u");
        Add(new Unit(Quantity.Mass, Pound / 16), "ozm");
        Add(new Unit(Quantity.Mass, Pound / 7000), "grain");
        Add(new Unit(Quantity.Mass, 100 * Pound), "cwt", "shweight");
        Add(new Unit(Quantity.Mass, 112 * Pound), "uk_cwt", "lcwt", "hweight");
        Add(new Unit(Quantity.Mass, 14 * Pound), "stone");
        Add(new Unit(Quantity.Mass, 2000 * Pound), "ton");
        Add(new Unit(Quantity.Mass, 2240 * Pound), "uk_ton", "LTON", "brton");

        // Distance in meters
        Add(new Unit(Quantity.Distance, 1, Prefixes.Decimal), "m");
        Add(new Unit(Quantity.Distance, Mile), "mi");
        Add(new Unit(Quantity.Distance, NauticalMile), "Nmi");
        Add(new Unit(Quantity.Distance, Inch), "in");
        Add(new Unit(Quantity.Distance, Foot), "ft");
        Add(new Unit(Quantity.Distance, Yard), "yd");
        Add(new Unit(Quantity.Distance, Angstrom, Prefixes.Decimal), "ang");
        Add(new Unit(Quantity.Distance, 45 * Inch), "ell");
        Add(new Unit(Quantity.Distance, LightYear, Prefixes.Decimal), "ly");
        Add(new Unit(Quantity.Distance, 3.0856775812815532e16, Prefixes.Decimal), "parsec", "pc");
        Add(new Unit(Quantity.Distance, Pica), "Picapt", "Pica");
        Add(new Unit(Quantity.Distance, Inch / 6), "pica");
        Add(new Unit(Quantity.Distance, SurveyMile), "survey_mi");

        // Time in seconds
        Add(new Unit(Quantity.Time, 365.25 * 24 * Hour), "yr");
        Add(new Unit(Quantity.Time, 24 * Hour), "day", "d");
        Add(new Unit(Quantity.Time, Hour), "hr");
        Add(new Unit(Quantity.Time, 60), "mn", "min");
        Add(new Unit(Quantity.Time, 1, Prefixes.Decimal), "sec", "s");

        // Pressure in pascals
        Add(new Unit(Quantity.Pressure, 1, Prefixes.Decimal), "Pa", "p");
        Add(new Unit(Quantity.Pressure, Atmosphere, Prefixes.Decimal), "atm", "at");

        // The technical atmosphere has 98066.5 Pa, but Excel uses this value.
        Add(new Unit(Quantity.Pressure, 98066.51), "SI_at");
        Add(new Unit(Quantity.Pressure, 133.322, Prefixes.Decimal), "mmHg");
        Add(new Unit(Quantity.Pressure, PoundForce / (Inch * Inch)), "psi");
        Add(new Unit(Quantity.Pressure, Atmosphere / 760), "Torr");

        // Force in newtons
        Add(new Unit(Quantity.Force, 1, Prefixes.Decimal), "N");
        Add(new Unit(Quantity.Force, 1e-5, Prefixes.Decimal), "dyn", "dy");
        Add(new Unit(Quantity.Force, PoundForce), "lbf");

        // Energy in joules
        Add(new Unit(Quantity.Energy, 1, Prefixes.Decimal), "J");
        Add(new Unit(Quantity.Energy, 1e-7, Prefixes.Decimal), "e");
        Add(new Unit(Quantity.Energy, ThermochemicalCalorie, Prefixes.Decimal), "c");
        Add(new Unit(Quantity.Energy, 4.1868, Prefixes.Decimal), "cal");
        Add(new Unit(Quantity.Energy, 1.602176487e-19, Prefixes.Decimal), "eV", "ev");
        Add(new Unit(Quantity.Energy, Horsepower * Hour), "HPh", "hh");
        Add(new Unit(Quantity.Energy, Hour, Prefixes.Decimal), "Wh", "wh");
        Add(new Unit(Quantity.Energy, Foot * PoundForce), "flb");
        Add(new Unit(Quantity.Energy, 1055.05585262), "BTU", "btu");

        // Power in watts
        Add(new Unit(Quantity.Power, Horsepower), "HP", "h");
        Add(new Unit(Quantity.Power, 75 * 9.80665), "PS");
        Add(new Unit(Quantity.Power, 1, Prefixes.Decimal), "W", "w");

        // Magnetism in teslas
        Add(new Unit(Quantity.Magnetism, 1, Prefixes.Decimal), "T");
        Add(new Unit(Quantity.Magnetism, 1e-4, Prefixes.Decimal), "ga");

        // Temperature in degrees Celsius
        Add(new Unit(Quantity.Temperature, 1), "C", "cel");
        Add(new Unit(Quantity.Temperature, 1 / 1.8, Zero: -32 / 1.8), "F", "fah");
        Add(new Unit(Quantity.Temperature, 1, Prefixes.Decimal, Zero: -273.15), "K", "kel");
        Add(new Unit(Quantity.Temperature, 1 / 1.8, Zero: -273.15), "Rank");
        Add(new Unit(Quantity.Temperature, 1.25), "Reau");

        // Volume in cubic meters
        Add(new Unit(Quantity.Volume, Gallon / 768), "tsp");
        Add(new Unit(Quantity.Volume, 5e-6), "tspm");
        Add(new Unit(Quantity.Volume, Gallon / 256), "tbs");
        Add(new Unit(Quantity.Volume, Gallon / 128), "oz");
        Add(new Unit(Quantity.Volume, Gallon / 16), "cup");
        Add(new Unit(Quantity.Volume, Gallon / 8), "pt", "us_pt");
        Add(new Unit(Quantity.Volume, ImperialGallon / 8), "uk_pt");
        Add(new Unit(Quantity.Volume, Gallon / 4), "qt");
        Add(new Unit(Quantity.Volume, ImperialGallon / 4), "uk_qt");
        Add(new Unit(Quantity.Volume, Gallon), "gal");
        Add(new Unit(Quantity.Volume, ImperialGallon), "uk_gal");
        Add(new Unit(Quantity.Volume, 1e-3, Prefixes.Decimal), "l", "L", "lt");
        Add(new Unit(Quantity.Volume, 42 * Gallon), "barrel");
        Add(new Unit(Quantity.Volume, 2150.42 * Inch * Inch * Inch), "bushel");
        Add(new Unit(Quantity.Volume, 100 * Foot * Foot * Foot), "GRT", "regton");
        Add(new Unit(Quantity.Volume, 40 * Foot * Foot * Foot), "MTON");
        AddPower(Quantity.Volume, 3, Angstrom, Prefixes.Decimal, "ang");
        AddPower(Quantity.Volume, 3, Foot, Prefixes.None, "ft");
        AddPower(Quantity.Volume, 3, Inch, Prefixes.None, "in");
        AddPower(Quantity.Volume, 3, LightYear, Prefixes.None, "ly");
        AddPower(Quantity.Volume, 3, 1, Prefixes.Decimal, "m");
        AddPower(Quantity.Volume, 3, Mile, Prefixes.None, "mi");
        AddPower(Quantity.Volume, 3, Yard, Prefixes.None, "yd");
        AddPower(Quantity.Volume, 3, NauticalMile, Prefixes.None, "Nmi");
        AddPower(Quantity.Volume, 3, Pica, Prefixes.None, "Picapt", "Pica");

        // Area in square meters
        Add(new Unit(Quantity.Area, 4840 * Yard * Yard), "uk_acre");
        Add(new Unit(Quantity.Area, SurveyMile * SurveyMile / 640), "us_acre");
        Add(new Unit(Quantity.Area, 100, Prefixes.Decimal), "ar");
        Add(new Unit(Quantity.Area, 10000), "ha");
        Add(new Unit(Quantity.Area, 2500), "Morgen");
        AddPower(Quantity.Area, 2, Angstrom, Prefixes.Decimal, "ang");
        AddPower(Quantity.Area, 2, Foot, Prefixes.None, "ft");
        AddPower(Quantity.Area, 2, Inch, Prefixes.None, "in");
        AddPower(Quantity.Area, 2, LightYear, Prefixes.None, "ly");
        AddPower(Quantity.Area, 2, 1, Prefixes.Decimal, "m");
        AddPower(Quantity.Area, 2, Mile, Prefixes.None, "mi");
        AddPower(Quantity.Area, 2, NauticalMile, Prefixes.None, "Nmi");
        AddPower(Quantity.Area, 2, Pica, Prefixes.None, "Picapt", "Pica");
        AddPower(Quantity.Area, 2, Yard, Prefixes.None, "yd");

        // Information in bits
        Add(new Unit(Quantity.Information, 1, Prefixes.DecimalAndBinary), "bit");
        Add(new Unit(Quantity.Information, 8, Prefixes.DecimalAndBinary), "byte");

        // Speed in meters per second
        Add(new Unit(Quantity.Speed, 6080 * Foot / Hour), "admkn");
        Add(new Unit(Quantity.Speed, NauticalMile / Hour), "kn");
        Add(new Unit(Quantity.Speed, 1 / Hour, Prefixes.Decimal), "m/h", "m/hr");
        Add(new Unit(Quantity.Speed, 1, Prefixes.Decimal), "m/s", "m/sec");
        Add(new Unit(Quantity.Speed, Mile / Hour), "mph");

        return units.ToFrozenDictionary(StringComparer.Ordinal);

        void Add(Unit unit, params ReadOnlySpan<string> names)
        {
            foreach (var name in names)
                units.Add(name, unit);
        }

        // The name of an area or of a volume has two forms, e.g. m2 and m^2.
        void AddPower(Quantity quantity, int exponent, double length, Prefixes prefixes, params ReadOnlySpan<string> lengthNames)
        {
            var unit = new Unit(quantity, Math.Pow(length, exponent), prefixes, exponent);
            foreach (var lengthName in lengthNames)
                Add(unit, $"{lengthName}{exponent}", $"{lengthName}^{exponent}");
        }
    }
}
