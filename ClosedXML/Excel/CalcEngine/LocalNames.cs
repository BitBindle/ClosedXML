using System;
using System.Diagnostics.CodeAnalysis;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The names of <c>LET</c> and the parameters of <c>LAMBDA</c> that a part of a formula can use. It is a linked list.
/// The first item is the innermost name, and it hides an outer name with the same text.
/// </summary>
/// <typeparam name="TValue">The type of the value that a name has.</typeparam>
internal sealed class LocalNames<TValue>
{
    private readonly LocalNames<TValue>? _outer;
    private readonly string _name;
    private readonly TValue _value;

    /// <param name="outer">The names outside of the scope of this name.</param>
    /// <param name="name">The name without the prefix.</param>
    /// <param name="value">The value of the name.</param>
    internal LocalNames(LocalNames<TValue>? outer, string name, TValue value)
    {
        _outer = outer;
        _name = name;
        _value = value;
    }

    /// <summary>
    /// Find the value of a name. The <paramref name="name"/> can have the prefix.
    /// </summary>
    internal static bool TryGetValue(LocalNames<TValue>? names, string name, [MaybeNullWhen(false)] out TValue value)
    {
        if (names is not null)
        {
            var text = LocalName.RemovePrefix(name);
            for (var current = names; current is not null; current = current._outer)
            {
                if (XLHelper.NameComparer.Equals(current._name, text))
                {
                    value = current._value;
                    return true;
                }
            }
        }

        value = default;
        return false;
    }
}

/// <summary>
/// A name of <c>LET</c> or a parameter of <c>LAMBDA</c>. It has a prefix in a file, e.g. <c>_xlfn.LET(_xlpm.x,1,_xlpm.x+1)</c>.
/// </summary>
internal static class LocalName
{
    internal const string Prefix = "_xlpm.";

    /// <summary>
    /// The prefix of an optional parameter in the list of the parameters. The result of the lambda uses <see cref="Prefix"/>
    /// for the parameter, e.g. <c>_xlfn.LAMBDA(_xlpm.x,_xlop.y,_xlpm.x+_xlpm.y)</c>. Both prefixes have the same length.
    /// </summary>
    internal const string OptionalPrefix = "_xlop.";

    internal static bool HasPrefix(string name) => name.StartsWith(Prefix, StringComparison.OrdinalIgnoreCase);

    internal static bool HasOptionalPrefix(string name) => name.StartsWith(OptionalPrefix, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Can a text in brackets be the name of an optional parameter? If not, it is a column of a table. The text can't have
    /// characters that are not in a name, and it can't be a cell or a logical value.
    /// </summary>
    internal static bool IsValid(ReadOnlySpan<char> name)
    {
        if (name.IsEmpty || !(char.IsLetter(name[0]) || name[0] is '_' or '\\'))
            return false;

        foreach (var character in name)
        {
            if (!char.IsLetterOrDigit(character) && character is not ('_' or '.' or '?' or '\\'))
                return false;
        }

        return !name.Equals("TRUE", StringComparison.OrdinalIgnoreCase) && !name.Equals("FALSE", StringComparison.OrdinalIgnoreCase) &&
               !XLHelper.IsValidA1Address(name);
    }

    internal static string RemovePrefix(string name) => HasPrefix(name) || HasOptionalPrefix(name) ? name[Prefix.Length..] : name;
}
