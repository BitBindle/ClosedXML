using ClosedXML.Excel.Drawings;
using ClosedXML.Utils;
using System;
using System.Drawing;
using System.IO;

namespace ClosedXML.Graphics
{
    /// <summary>
    /// Reader of Windows Meta File.
    /// https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-wmf/4813e7fd-52d0-4f42-965f-228c8b7488d2
    /// http://formats.kaitai.io/wmf/index.html
    /// </summary>
    internal class WmfInfoReader : ImageInfoReader
    {
        protected override bool CheckHeader(Stream stream)
        {
            Span<byte> header = stackalloc byte[22];
            if (stream.ReadAtLeast(header, header.Length, throwOnEndOfStream: false) != header.Length)
                return false;

            var hasPlaceableHeader = header[0] == 0xD7 &&
                                     header[1] == 0xCD &&
                                     header[2] == 0xC6 &&
                                     header[3] == 0x9A;
            if (hasPlaceableHeader)
                return true;

            // File might not contain the placeable header (2.3.2.3), the header was added in a later revision.
            var type = GetU16LE(header, 0);
            var headerSize = GetU16LE(header, 2);
            var version = GetU16LE(header, 4);

            var hasWmfHeader =
                (type == MetafileType.MemoryMetaFile || type == MetafileType.DiskMetaFile) &&
                headerSize == 0x9 &&
                (version == 0x100 || version == 0x300);
            return hasWmfHeader;
        }

        protected override XLPictureInfo ReadInfo(Stream stream)
        {
            const int placeableHeaderSize = 22;
            const int headerSize = 18;
            Span<byte> header = stackalloc byte[placeableHeaderSize];
            stream.ReadExactly(header);
            var hasPlaceableHeader = header[0] == 0xD7;
            if (hasPlaceableHeader)
            {
                // Some programs write a wrong checksum, so the reader does not check it.
                var placeable = new PlaceableHeader(header);
                if (placeable is { Inch: > 0, BoundingBox: { Width: not 0, Height: not 0 } })
                {
                    // Excel ignores inch field of placeable header, but we don't
                    var widthHiMetric = ToHiMetric(Math.Abs(placeable.BoundingBox.Width), placeable.Inch);
                    var heightHiMetric = ToHiMetric(Math.Abs(placeable.BoundingBox.Height), placeable.Inch);
                    return new XLPictureInfo(XLPictureFormat.Wmf, Size.Empty, new Size(widthHiMetric, heightHiMetric));
                }
            }

            // There is no placeable header, or it has no size.
            stream.Position = hasPlaceableHeader ? placeableHeaderSize + headerSize : headerSize;
            var complete = false;
            var windowExtent = Size.Empty;
            while (!complete)
            {
                var recordSizeInWords = stream.ReadU32LE();
                var recordType = stream.ReadU16LE();
                switch (recordType)
                {
                    case RecordType.Eof:
                        complete = true;
                        break;

                    case RecordType.SetWindowExtent:
                        // The record has the width and the height, not a corner. A negative value reverses the axis.
                        var windowHeight = Math.Abs((int)stream.ReadS16LE());
                        var windowWidth = Math.Abs((int)stream.ReadS16LE());
                        windowExtent = new Size(windowWidth, windowHeight);
                        break;

                    default:
                        stream.Position += (recordSizeInWords - 3) * 2;
                        break;
                }
            }

            if (windowExtent.IsEmpty)
                throw new ArgumentException("Window extent is empty.");

            // Excel uses 96 logical units per inch
            var physSize = new Size(ToHiMetric(windowExtent.Width, 96), ToHiMetric(windowExtent.Height, 96));
            return new XLPictureInfo(XLPictureFormat.Wmf, Size.Empty, physSize);
        }

        private static ushort GetU16LE(Span<byte> s, int i)
            => (ushort)(s[i + 0] | (s[i + 1] << 8));

        private static short GetS16LE(Span<byte> s, int i)
            => (short)(s[i + 0] | (s[i + 1] << 8));

        /// <summary>
        /// Convert logical units to the unit 0.01 mm.
        /// </summary>
        private static int ToHiMetric(int size, double unitsPerInch) =>
            (int)Math.Round(size / unitsPerInch * 2540d, MidpointRounding.AwayFromZero);

        private sealed class PlaceableHeader
        {
            public PlaceableHeader(Span<byte> s)
            {
                var bboxLeft = GetS16LE(s, 6);
                var bboxTop = GetS16LE(s, 8);
                var bboxRight = GetS16LE(s, 10);
                var bboxBottom = GetS16LE(s, 12);
                BoundingBox = new Rectangle(bboxLeft, bboxTop, bboxRight - bboxLeft, bboxBottom - bboxTop);
                Inch = GetU16LE(s, 14);
            }

            public Rectangle BoundingBox { get; }

            /// <summary>
            /// The number of logical units per inch.
            /// </summary>
            public ushort Inch { get; }
        }

        private static class MetafileType
        {
            public const ushort MemoryMetaFile = 0x001;
            public const ushort DiskMetaFile = 0x002;
        }

        private static class RecordType
        {
            public const ushort Eof = 0x0000;
            public const ushort SetWindowExtent = 0x020C;
        }
    }
}
