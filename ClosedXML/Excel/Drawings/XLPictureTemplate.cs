using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace ClosedXML.Excel.Drawings
{
    /// <summary>
    /// The elements of a loaded picture. They have the properties that ClosedXML does not load, for example a crop, a
    /// rotation, an alternative text or a link. The save uses them for a picture that has no anchor in the drawing part,
    /// for example for a copy of the loaded picture.
    /// </summary>
    internal sealed class XLPictureTemplate
    {
        private readonly Xdr.Picture _picture;
        private readonly Xdr.ClientData? _clientData;

        /// <summary>
        /// The methods that add the relationships of the picture to a drawing part. The key is the id in the loaded part.
        /// </summary>
        private readonly Dictionary<String, Action<DrawingsPart, String>> _relationships;

        private XLPictureTemplate(Xdr.Picture picture, Xdr.ClientData? clientData, Int32 width, Int32 height, Dictionary<String, Action<DrawingsPart, String>> relationships)
        {
            _picture = picture;
            _clientData = clientData;
            Width = width;
            Height = height;
            _relationships = relationships;
            HasLink = DrawingReferenceWriter.HasLink(picture);
        }

        /// <summary>
        /// Does the picture have a link to cells? An example is a picture of the camera tool.
        /// </summary>
        internal Boolean HasLink { get; }

        /// <summary>
        /// The width of the loaded picture in pixels.
        /// </summary>
        internal Int32 Width { get; }

        /// <summary>
        /// The height of the loaded picture in pixels.
        /// </summary>
        internal Int32 Height { get; }

        /// <summary>
        /// Load the elements of a picture.
        /// </summary>
        /// <param name="drawingsPart">The drawing part of the picture.</param>
        /// <param name="picture">The element of the picture.</param>
        /// <param name="width">The width of the picture in pixels.</param>
        /// <param name="height">The height of the picture in pixels.</param>
        /// <param name="partData">The data of the related parts that the pictures of the drawing part share.</param>
        internal static XLPictureTemplate Load(DrawingsPart drawingsPart, Xdr.Picture picture, Int32 width, Int32 height, Dictionary<OpenXmlPart, Byte[]> partData)
        {
            // A clone does not keep the other elements of the drawing in memory.
            var clone = (Xdr.Picture)picture.CloneNode(true);
            var clientData = (Xdr.ClientData?)picture.Parent?.GetFirstChild<Xdr.ClientData>()?.CloneNode(true);
            var imageRelId = clone.BlipFill?.Blip?.Embed?.Value;
            var relationships = new Dictionary<String, Action<DrawingsPart, String>>();
            foreach (var relId in GetRelationshipAttributes(clone).Select(x => x.Attribute.Value).OfType<String>().Distinct())
            {
                // The picture has the data of its image.
                if (relId != imageRelId && CreateAddMethod(drawingsPart, relId, partData) is { } addMethod)
                    relationships.Add(relId, addMethod);
            }

            return new XLPictureTemplate(clone, clientData, width, height, relationships);
        }

        /// <summary>
        /// Get the template for a different workbook. That workbook does not have the macro of the picture.
        /// </summary>
        internal XLPictureTemplate WithoutMacro()
        {
            if (_picture.Macro is null)
                return this;

            var picture = (Xdr.Picture)_picture.CloneNode(true);
            picture.Macro = null;
            return new XLPictureTemplate(picture, _clientData, Width, Height, _relationships);
        }

        /// <summary>
        /// Get the template after changes of the workbook. The other template stays, because pictures of a different workbook can use it.
        /// </summary>
        internal XLPictureTemplate WithNewLinks(XLDrawingReferences.FormulaUpdater updater)
        {
            var picture = (Xdr.Picture)_picture.CloneNode(true);
            return DrawingReferenceWriter.UpdateLinks(picture, updater)
                ? new XLPictureTemplate(picture, _clientData, Width, Height, _relationships)
                : this;
        }

        /// <summary>
        /// Create the picture element for a drawing part. The method adds the necessary relationships to the part.
        /// </summary>
        /// <param name="drawingsPart">The drawing part of the new picture.</param>
        /// <param name="imageRelId">The id of the image in the drawing part.</param>
        /// <param name="getNextRelId">A method that gives a new relationship id.</param>
        internal Xdr.Picture CreatePicture(DrawingsPart drawingsPart, String imageRelId, Func<String> getNextRelId)
        {
            var picture = (Xdr.Picture)_picture.CloneNode(true);
            var newRelIds = new Dictionary<String, String> { [_picture.BlipFill!.Blip!.Embed!.Value!] = imageRelId };
            foreach (var (relId, addMethod) in _relationships)
            {
                var newRelId = getNextRelId();
                addMethod(drawingsPart, newRelId);
                newRelIds.Add(relId, newRelId);
            }

            foreach (var (element, attribute) in GetRelationshipAttributes(picture))
            {
                // An empty id is a reference to nothing. The loaded file does not have a relationship for an unknown id.
                var newRelId = newRelIds.GetValueOrDefault(attribute.Value ?? String.Empty, String.Empty);
                element.SetAttribute(new OpenXmlAttribute(attribute.Prefix, attribute.LocalName, attribute.NamespaceUri, newRelId));
            }

            return picture;
        }

        internal Xdr.ClientData? CreateClientData()
        {
            return (Xdr.ClientData?)_clientData?.CloneNode(true);
        }

        internal static List<(OpenXmlElement Element, OpenXmlAttribute Attribute)> GetRelationshipAttributes(OpenXmlElement picture)
        {
            return picture.Descendants()
                .SelectMany(element => element.GetAttributes()
                    .Where(attribute => attribute.NamespaceUri == OpenXmlConst.RelationshipsNs)
                    .Select(attribute => (element, attribute)))
                .ToList();
        }

        private static Action<DrawingsPart, String>? CreateAddMethod(DrawingsPart drawingsPart, String relId, Dictionary<OpenXmlPart, Byte[]> partData)
        {
            if (drawingsPart.HyperlinkRelationships.FirstOrDefault(r => r.Id == relId) is { } link)
            {
                var (uri, isExternal) = (link.Uri, link.IsExternal);
                return (part, newRelId) => part.AddHyperlinkRelationship(uri, isExternal, newRelId);
            }

            // The file can have a link to an image in place of the image.
            if (drawingsPart.ExternalRelationships.FirstOrDefault(r => r.Id == relId) is { } external)
            {
                var (type, uri) = (external.RelationshipType, external.Uri);
                return (part, newRelId) => part.AddExternalRelationship(type, uri, newRelId);
            }

            // A picture can have more than one image, for example an SVG image or the original image of an artistic effect.
            if (drawingsPart.TryGetPartById(relId, out var relatedPart))
            {
                if (!partData.TryGetValue(relatedPart, out var data))
                {
                    using var stream = relatedPart.GetStream(FileMode.Open, FileAccess.Read);
                    using var copy = new MemoryStream();
                    stream.CopyTo(copy);
                    data = copy.ToArray();
                    partData.Add(relatedPart, data);
                }

                var (type, contentType, extension) = (relatedPart.RelationshipType, relatedPart.ContentType, Path.GetExtension(relatedPart.Uri.OriginalString));
                var isImage = relatedPart is ImagePart;
                return (part, newRelId) =>
                {
                    OpenXmlPart newPart = isImage
                        ? part.AddImagePart(new PartTypeInfo(contentType, extension), newRelId)
                        : part.AddExtendedPart(type, contentType, extension, newRelId);

                    // The copies share the data, and two threads can save two workbooks. So each save has its own stream.
                    using var dataStream = new MemoryStream(data, writable: false);
                    newPart.FeedData(dataStream);
                };
            }

            return null;
        }
    }
}
