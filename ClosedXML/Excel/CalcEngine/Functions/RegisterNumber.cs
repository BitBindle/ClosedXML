using System;
using System.Numerics;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A positive number in a register with 64 significant bits. Excel uses such numbers to convert between binary numbers and
/// decimal digits. The number is <c>Bits * 2^Exponent</c>, and the first bit of <c>Bits</c> is always 1.
/// </summary>
/// <remarks>
/// <see cref="RegisterMath"/> has the operations that also round the result to a <see cref="double"/>.
/// </remarks>
internal readonly record struct RegisterNumber(ulong Bits, int Exponent)
{
    /// <summary>
    /// The nearest numbers to the powers 1 to 15, 16 to 240 in steps of 16, and 256 of 10.
    /// </summary>
    private static readonly RegisterNumber[] PowersOf10 =
    [
        new(0xA000000000000000, -60), new(0xC800000000000000, -57), new(0xFA00000000000000, -54),
        new(0x9C40000000000000, -50), new(0xC350000000000000, -47), new(0xF424000000000000, -44),
        new(0x9896800000000000, -40), new(0xBEBC200000000000, -37), new(0xEE6B280000000000, -34),
        new(0x9502F90000000000, -30), new(0xBA43B74000000000, -27), new(0xE8D4A51000000000, -24),
        new(0x9184E72A00000000, -20), new(0xB5E620F480000000, -17), new(0xE35FA931A0000000, -14),
        new(0x8E1BC9BF04000000, -10), new(0x9DC5ADA82B70B59E, 43), new(0xAF298D050E4395D7, 96),
        new(0xC2781F49FFCFA6D5, 149), new(0xD7E77A8F87DAF7FC, 202), new(0xEFB3AB16C59B14A3, 255),
        new(0x850FADC09923329E, 309), new(0x93BA47C980E98CE0, 362), new(0xA402B9C5A8D3A6E7, 415),
        new(0xB616A12B7FE617AA, 468), new(0xCA28A291859BBF93, 521), new(0xE070F78D3927556B, 574),
        new(0xF92E0C3537826146, 627), new(0x8A5296FFE33CC930, 681), new(0x9991A6F3D6BF1766, 734),
        new(0xAA7EEBFB9DF9DE8E, 787)
    ];

    /// <summary>
    /// The nearest numbers to the reciprocals of <see cref="PowersOf10"/>.
    /// </summary>
    private static readonly RegisterNumber[] Reciprocals =
    [
        new(0xCCCCCCCCCCCCCCCD, -67), new(0xA3D70A3D70A3D70A, -70), new(0x83126E978D4FDF3B, -73),
        new(0xD1B71758E219652C, -77), new(0xA7C5AC471B478423, -80), new(0x8637BD05AF6C69B6, -83),
        new(0xD6BF94D5E57A42BC, -87), new(0xABCC77118461CEFD, -90), new(0x89705F4136B4A597, -93),
        new(0xDBE6FECEBDEDD5BF, -97), new(0xAFEBFF0BCB24AAFF, -100), new(0x8CBCCC096F5088CC, -103),
        new(0xE12E13424BB40E13, -107), new(0xB424DC35095CD80F, -110), new(0x901D7CF73AB0ACD9, -113),
        new(0xE69594BEC44DE15B, -117), new(0xCFB11EAD453994BA, -170), new(0xBB127C53B17EC159, -223),
        new(0xA87FEA27A539E9A5, -276), new(0x97C560BA6B0919A6, -329), new(0x88B402F7FD75539B, -382),
        new(0xF64335BCF065D37D, -436), new(0xDDD0467C64BCE4A1, -489), new(0xC7CABA6E7C5382C9, -542),
        new(0xB3F4E093DB73A093, -595), new(0xA21727DB38CB0030, -648), new(0x91FF83775423CC06, -701),
        new(0x8380DEA93DA4BC60, -754), new(0xECE53CEC4A314EBE, -808), new(0xD5605FCDCF32E1D7, -861),
        new(0xC0314325637A193A, -914)
    ];

    /// <summary>
    /// Get the exact number for a whole number that is not zero.
    /// </summary>
    internal static RegisterNumber From(ulong number)
    {
        var shift = BitOperations.LeadingZeroCount(number);
        return new RegisterNumber(number << shift, -shift);
    }

    /// <summary>
    /// Get the exact number for a positive normal number.
    /// </summary>
    internal static RegisterNumber From(double number)
    {
        const int fractionBits = 52;
        const int exponentBias = 1023;
        const ulong firstBit = 1UL << fractionBits;
        var bits = BitConverter.DoubleToUInt64Bits(number);
        var fraction = (bits & (firstBit - 1)) | firstBit;
        return new RegisterNumber(fraction << (63 - fractionBits), (int)(bits >> fractionBits) - exponentBias - 63);
    }

    /// <summary>
    /// Multiply by a power of 10. Excel uses one factor for each hexadecimal digit of the exponent and rounds each product.
    /// </summary>
    /// <param name="exponent">The exponent of the power, from -511 to 511.</param>
    internal RegisterNumber MultiplyByPowerOf10(int exponent)
    {
        const int digitCount = 15;
        var powers = exponent < 0 ? Reciprocals : PowersOf10;
        var size = Math.Abs(exponent);
        var result = this;
        if ((size & 15) is var units and > 0)
            result = result.Multiply(powers[units - 1]);

        if (((size >> 4) & 15) is var sixteens and > 0)
            result = result.Multiply(powers[digitCount + sixteens - 1]);

        return size >> 8 == 0 ? result : result.Multiply(powers[^1]);
    }

    /// <summary>
    /// Get the nearest whole number. A half goes up. The number must be less than <c>2^64</c>.
    /// </summary>
    internal ulong RoundToWholeNumber()
    {
        var half = Exponent < 0 && -Exponent <= 64 ? (Bits >> (-Exponent - 1)) & 1 : 0;
        return Truncate() + half;
    }

    /// <summary>
    /// Get the whole part. The number must be less than <c>2^64</c>.
    /// </summary>
    internal ulong Truncate() => Exponent > -64 ? Bits >> -Exponent : 0;

    /// <summary>
    /// Get the nearest double. It is infinite for a number that is too large.
    /// </summary>
    internal double ToDouble() => Math.ScaleB((double)Bits, Exponent);

    /// <summary>
    /// Multiply two numbers and round the product to the nearest number. A half goes to the even number.
    /// </summary>
    private RegisterNumber Multiply(RegisterNumber other)
    {
        var high = Math.BigMul(Bits, other.Bits, out var low);
        var exponent = Exponent + other.Exponent + 64;
        if (high >> 63 == 0)
        {
            high = (high << 1) | (low >> 63);
            low <<= 1;
            exponent--;
        }

        const ulong half = 1UL << 63;
        if (low > half || (low == half && (high & 1) == 1))
        {
            // All bits of the number can be 1.
            if (++high == 0)
                return new RegisterNumber(half, exponent + 1);
        }

        return new RegisterNumber(high, exponent);
    }
}
