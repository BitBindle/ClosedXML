using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using DocumentFormat.OpenXml;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace ClosedXML.Excel.IO
{
    /// <summary>
    /// The ids of the shapes in one drawing. The class reads the ids of the drawing one time, at the first new id.
    /// </summary>
    internal sealed class DrawingShapeIds
    {
        private HashSet<UInt32>? _usedIds;
        private UInt32 _nextId;

        /// <summary>
        /// Get an id that no shape of the drawing has.
        /// </summary>
        internal UInt32 GetNewId(Xdr.WorksheetDrawing worksheetDrawing)
        {
            if (_usedIds is null)
            {
                _usedIds = GetUsedIds(worksheetDrawing);
                _nextId = _usedIds.DefaultIfEmpty().Max();
            }

            do
            {
                _nextId = _nextId < Int32.MaxValue ? _nextId + 1 : 1;
            }
            while (!_usedIds.Add(_nextId));

            return _nextId;
        }

        /// <summary>
        /// Give a new id to each shape that has no valid id or has the id of a different shape. The other shapes keep their ids,
        /// because a connector refers to the ids of its shapes.
        /// </summary>
        internal void SetUniqueIds(Xdr.WorksheetDrawing worksheetDrawing)
        {
            // The second form of a shape in an alternate content can have the same id.
            var ids = new HashSet<UInt32>();
            var shapesWithoutId = worksheetDrawing.Descendants<Xdr.NonVisualDrawingProperties>()
                .Where(properties => !properties.Ancestors<AlternateContentFallback>().Any())
                .Where(properties => properties.Id is not { HasValue: true } id || !ids.Add(id.Value))
                .ToList();
            foreach (var properties in shapesWithoutId)
            {
                var fallback = GetFallback(properties);
                var newId = GetNewId(worksheetDrawing);
                properties.Id = newId;
                if (fallback is not null)
                    fallback.Id = newId;
            }
        }

        /// <summary>
        /// Get the second form of a shape. An application shows it if the application does not support the first form.
        /// </summary>
        private static Xdr.NonVisualDrawingProperties? GetFallback(Xdr.NonVisualDrawingProperties properties)
        {
            // Compare the text, because an id that is not a number has no value.
            if (properties.Id?.InnerText is not { } id || properties.Ancestors<AlternateContentChoice>().FirstOrDefault() is not { } choice)
                return null;

            // A shape before this shape can have the same id. The first shape in the fallback is then its second form.
            var index = choice.Descendants<Xdr.NonVisualDrawingProperties>()
                .TakeWhile(other => other != properties)
                .Count(other => other.Id?.InnerText == id);
            return choice.Parent?.GetFirstChild<AlternateContentFallback>()?
                .Descendants<Xdr.NonVisualDrawingProperties>()
                .Where(other => other.Id?.InnerText == id)
                .ElementAtOrDefault(index);
        }

        private static HashSet<UInt32> GetUsedIds(Xdr.WorksheetDrawing worksheetDrawing)
        {
            // A shape can have a different namespace, for example an ink shape.
            return worksheetDrawing.Descendants()
                .Where(element => element.LocalName == "cNvPr")
                .Select(element => UInt32.TryParse(element.GetAttributes().FirstOrDefault(a => a.LocalName == "id").Value, CultureInfo.InvariantCulture, out var id) ? id : 0)
                .ToHashSet();
        }
    }
}
