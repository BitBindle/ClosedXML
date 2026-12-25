using System;
using System.IO;

namespace ClosedXML.Tests.Utils;

/// <summary>
/// A stream that throws in the middle of a write, for example as a file on a full disk.
/// </summary>
internal sealed class FailingStream : MemoryStream
{
    /// <summary>
    /// The number of failures after which the stream works again.
    /// </summary>
    public int Failures { get; set; }

    /// <summary>
    /// The number of bytes that a failing write writes.
    /// </summary>
    public int WrittenBytes { get; init; } = 100;

    public override void Write(byte[] buffer, int offset, int count)
    {
        if (Failures == 0)
        {
            base.Write(buffer, offset, count);
            return;
        }

        Failures--;
        base.Write(buffer, offset, Math.Min(count, WrittenBytes));
        throw new IOException("The stream has no space.");
    }
}
