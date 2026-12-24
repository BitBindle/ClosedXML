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
        /// Give a new id to each shape that has no valid id or has the id of a different shape. The other shapes keep their
        /// ids, because a connector refers to the ids of its shapes.
        /// </summary>
        internal void SetUniqueIds(Xdr.WorksheetDrawing worksheetDrawing)
        {
            // The forms of a shape in an alternate content have one id.
            var firstForms = worksheetDrawing.Descendants<Xdr.NonVisualDrawingProperties>().ToLookup(IsInFirstForm);
            var ids = new HashSet<UInt32>();
            var shapesWithoutId = firstForms[true]
                .Where(properties => properties.Id is not { HasValue: true } id || !ids.Add(id.Value))
                .ToList();
            foreach (var properties in shapesWithoutId)
            {
                var otherForms = GetOtherForms(properties);
                var newId = GetNewId(worksheetDrawing);
                properties.Id = newId;
                otherForms.ForEach(other => other.Id = newId);
            }

            foreach (var properties in firstForms[false].Where(properties => properties.Id is not { HasValue: true }))
                properties.Id = GetNewId(worksheetDrawing);
        }

        private static bool IsForm(OpenXmlElement element) => element is AlternateContentChoice or AlternateContentFallback;

        /// <summary>
        /// Is the shape not in an alternate content, or in its first form?
        /// </summary>
        private static bool IsInFirstForm(Xdr.NonVisualDrawingProperties properties)
        {
            return properties.Ancestors().Where(IsForm).All(form => !form.ElementsBefore().Any(IsForm));
        }

        /// <summary>
        /// Get the other forms of a shape in an alternate content. An application shows the first form that it supports.
        /// </summary>
        private static List<Xdr.NonVisualDrawingProperties> GetOtherForms(Xdr.NonVisualDrawingProperties properties)
        {
            if (properties.Ancestors().FirstOrDefault(IsForm) is not { Parent: { } alternateContent } form)
                return [];

            // A shape before this shape can have the same id. The first shape in the other form is then its second form.
            // Compare the text, because an id that is not a number has no value.
            var id = properties.Id?.InnerText;
            var index = GetShapesWithId(form).TakeWhile(other => other != properties).Count();
            return alternateContent.ChildElements
                .Where(other => other != form && IsForm(other))
                .Select(other => GetShapesWithId(other).ElementAtOrDefault(index))
                .OfType<Xdr.NonVisualDrawingProperties>()
                .ToList();

            IEnumerable<Xdr.NonVisualDrawingProperties> GetShapesWithId(OpenXmlElement element)
            {
                return element.Descendants<Xdr.NonVisualDrawingProperties>().Where(other => other.Id?.InnerText == id);
            }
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
