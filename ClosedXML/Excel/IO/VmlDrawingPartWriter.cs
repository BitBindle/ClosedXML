using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Vml.Office;
using DocumentFormat.OpenXml.Vml.Spreadsheet;
using DocumentFormat.OpenXml;
using Anchor = DocumentFormat.OpenXml.Vml.Spreadsheet.Anchor;
using Locked = DocumentFormat.OpenXml.Vml.Spreadsheet.Locked;
using Vml = DocumentFormat.OpenXml.Vml;
using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml;

namespace ClosedXML.Excel.IO
{
    internal class VmlDrawingPartWriter
    {
        // Generates content of vmlDrawingPart1.
        internal static bool GenerateContent(VmlDrawingPart vmlDrawingPart, XLWorksheet xlWorksheet)
        {
            using (var ms = new MemoryStream())
            using (var stream = vmlDrawingPart.GetStream(FileMode.OpenOrCreate))
            {
                stream.CopyTo(ms);
                ms.Position = 0;
                var oldRoot = ms.Length > 0 ? XDocumentExtensions.Load(ms)?.Root : null;
                if (ms.Length > 0 && oldRoot is null)
                {
                    // The old content is not valid XML, for example the text of a button with <br>. Keep its text.
                    ms.Position = 0;
                    var oldText = VmlDrawingText.Read(ms);
                    var newText = VmlDrawingText.AddElements(oldText, (writer, keptText) =>
                    {
                        if (!VmlDrawingText.HasShapeType(keptText, XLConstants.Comment.ShapeTypeId))
                            WriteShapeType(writer);

                        WriteComments(writer, xlWorksheet);
                    });
                    if (newText is not null)
                    {
                        VmlDrawingText.Write(stream, newText);
                        return true;
                    }
                }

                // The new content can be shorter than the old content.
                stream.SetLength(0);
                var writer = new XmlTextWriter(stream, Encoding.UTF8);

                writer.WriteStartElement("xml");
                WriteShapeType(writer);
                var hasAnyVmlElements = WriteComments(writer, xlWorksheet);
                if (oldRoot is not null)
                {
                    // The load reads only the second root of a part with two roots, so the new part has only one root.
                    // A text box can use the shape type of the comments. The root element must have the shape type only one time.
                    oldRoot.Elements()
                        .SelectMany(e => e.Name == "xml" ? e.Elements() : [e])
                        .Where(e => e.Name.LocalName != "shapetype" || e.Attribute("id")?.Value != XLConstants.Comment.ShapeTypeId)
                        .ForEach(e => writer.WriteRaw(e.ToStringCrLf()));
                    hasAnyVmlElements |= oldRoot.HasElements;
                }

                writer.WriteEndElement();
                writer.Flush();
                writer.Close();

                return hasAnyVmlElements;
            }
        }

        private static void WriteShapeType(XmlWriter writer)
        {
            // https://docs.microsoft.com/en-us/dotnet/api/documentformat.openxml.vml.shapetype?view=openxml-2.8.1#remarks
            // This element defines a shape template that can be used to create other shapes.
            // Shapetype is identical to the shape element(§14.1.2.19) except it cannot reference another shapetype element.
            // The type attribute shall not be used with shapetype.
            // Attributes defined in the shape override any that appear in the shapetype positioning attributes
            // (such as top, width, z-index, rotation, flip) are not passed to a shape from a shapetype.
            // To use this element, create a shapetype with a specific id attribute.
            // Then create a shape and reference the shapetype's id using the type attribute.
            new Vml.Shapetype(
                new Vml.Stroke { JoinStyle = Vml.StrokeJoinStyleValues.Miter },
                new Vml.Path { AllowGradientShape = true, ConnectionPointType = ConnectValues.Rectangle }
                )
            {
                Id = XLConstants.Comment.ShapeTypeId,
                CoordinateSize = "21600,21600",
                OptionalNumber = 202,
                EdgePath = "m,l,21600r21600,l21600,xe",
            }
                .WriteTo(writer);
        }

        private static bool WriteComments(XmlWriter writer, XLWorksheet xlWorksheet)
        {
            var cellWithComments = xlWorksheet.Internals.CellsCollection.GetCells(c => c.HasComment);

            var hasAnyVmlElements = false;

            foreach (var c in cellWithComments)
            {
                GenerateCommentShape(c).WriteTo(writer);
                hasAnyVmlElements |= true;
            }

            return hasAnyVmlElements;
        }

        // VML Shape for Comment
        private static Vml.Shape GenerateCommentShape(XLCell c)
        {
            var rowNumber = c.Address.RowNumber;
            var columnNumber = c.Address.ColumnNumber;

            var comment = c.GetComment();
            var shapeId = String.Concat("_x0000_s", comment.ShapeId);
            // Unique per cell (workbook?), e.g.: "_x0000_s1026"
            var anchor = GetAnchor(c);
            var textBox = GetTextBox(comment.Style);
            var fill = new Vml.Fill { Color2 = "#" + comment.Style.ColorsAndLines.FillColor.Color.ToHex().Substring(2) };
            if (comment.Style.ColorsAndLines.FillTransparency < 1)
                fill.Opacity =
                    Math.Round(Convert.ToDouble(comment.Style.ColorsAndLines.FillTransparency), 2).ToInvariantString();
            var stroke = GetStroke(c);
            var shape = new Vml.Shape(
                fill,
                stroke,
                new Vml.Shadow { Color = "black", Obscured = true },
                new Vml.Path { ConnectionPointType = ConnectValues.None },
                textBox,
                new ClientData(
                    new MoveWithCells(comment.Style.Properties.Positioning == XLDrawingAnchor.Absolute
                        ? "True"
                        : "False"), // Counterintuitive
                    new ResizeWithCells(comment.Style.Properties.Positioning == XLDrawingAnchor.MoveAndSizeWithCells
                        ? "False"
                        : "True"), // Counterintuitive
                    anchor,
                    new HorizontalTextAlignment(comment.Style.Alignment.Horizontal.ToString().ToCamel()),
                    new Vml.Spreadsheet.VerticalTextAlignment(comment.Style.Alignment.Vertical.ToString().ToCamel()),
                    new AutoFill("False"),
                    new CommentRowTarget { Text = (rowNumber - 1).ToInvariantString() },
                    new CommentColumnTarget { Text = (columnNumber - 1).ToInvariantString() },
                    new Locked(comment.Style.Protection.Locked ? "True" : "False"),
                    new LockText(comment.Style.Protection.LockText ? "True" : "False"),
                    new Visible(comment.Visible ? "True" : "False")
                    )
                { ObjectType = ObjectValues.Note }
                )
            {
                Id = shapeId,
                Type = "#" + XLConstants.Comment.ShapeTypeId,
                Style = GetCommentStyle(c),
                FillColor = "#" + comment.Style.ColorsAndLines.FillColor.Color.ToHex().Substring(2),
                StrokeColor = "#" + comment.Style.ColorsAndLines.LineColor.Color.ToHex().Substring(2),
                StrokeWeight = String.Concat(comment.Style.ColorsAndLines.LineWeight.ToInvariantString(), "pt"),
                InsetMode = comment.Style.Margins.Automatic ? InsetMarginValues.Auto : InsetMarginValues.Custom
            };
            if (!String.IsNullOrWhiteSpace(comment.Style.Web.AlternateText))
                shape.Alternate = comment.Style.Web.AlternateText;

            return shape;
        }

        private static Vml.Stroke GetStroke(XLCell c)
        {
            var lineDash = c.GetComment().Style.ColorsAndLines.LineDash;
            var stroke = new Vml.Stroke
            {
                LineStyle = c.GetComment().Style.ColorsAndLines.LineStyle.ToOpenXml(),
                DashStyle =
                    lineDash == XLDashStyle.RoundDot || lineDash == XLDashStyle.SquareDot
                        ? "shortDot"
                        : lineDash.ToString().ToCamel()
            };
            if (lineDash == XLDashStyle.RoundDot)
                stroke.EndCap = Vml.StrokeEndCapValues.Round;
            if (c.GetComment().Style.ColorsAndLines.LineTransparency < 1)
                stroke.Opacity =
                    Math.Round(Convert.ToDouble(c.GetComment().Style.ColorsAndLines.LineTransparency), 2).ToInvariantString();
            return stroke;
        }

        private static Vml.TextBox GetTextBox(IXLDrawingStyle ds)
        {
            var sb = new StringBuilder();
            var a = ds.Alignment;

            if (a.Direction == XLDrawingTextDirection.Context)
                sb.Append("mso-direction-alt:auto;");
            else if (a.Direction == XLDrawingTextDirection.RightToLeft)
                sb.Append("direction:RTL;");

            if (a.Orientation != XLDrawingTextOrientation.LeftToRight)
            {
                sb.Append("layout-flow:vertical;");
                if (a.Orientation == XLDrawingTextOrientation.BottomToTop)
                    sb.Append("mso-layout-flow-alt:bottom-to-top;");
                else if (a.Orientation == XLDrawingTextOrientation.Vertical)
                    sb.Append("mso-layout-flow-alt:top-to-bottom;");
            }
            if (a.AutomaticSize)
                sb.Append("mso-fit-shape-to-text:t;");

            var tb = new Vml.TextBox();

            if (sb.Length > 0)
                tb.Style = sb.ToString();

            var dm = ds.Margins;
            if (!dm.Automatic)
                tb.Inset = String.Concat(
                    dm.Left.ToInvariantString(), "in,",
                    dm.Top.ToInvariantString(), "in,",
                    dm.Right.ToInvariantString(), "in,",
                    dm.Bottom.ToInvariantString(), "in");

            return tb;
        }

        private static Anchor GetAnchor(XLCell cell)
        {
            var c = cell.GetComment();
            var cWidth = c.Style.Size.Width;
            var column = Math.Min(c.Position.Column, XLHelper.MaxColumnNumber);
            var fcNumber = column - 1;
            var columnWidth = GetVisibleWidth(cell.Worksheet, column);

            // The shape starts in its first column and row, also if they are smaller than the offsets.
            var columnOffset = Math.Min(c.Position.ColumnOffset, columnWidth);
            var fcOffset = Convert.ToInt32(columnOffset * 7.5);
            var widthFromColumns = columnWidth - columnOffset;
            while (widthFromColumns <= cWidth && column < XLHelper.MaxColumnNumber)
            {
                columnWidth = GetVisibleWidth(cell.Worksheet, ++column);
                widthFromColumns += columnWidth;
            }

            // The shape stops at the end of the last column of the sheet.
            var lcNumber = column - 1;
            var lcOffset = Convert.ToInt32((columnWidth - Math.Max(0, widthFromColumns - cWidth)) * 7.5);

            var cHeight = c.Style.Size.Height; //c.Style.Size.Height * 72.0;
            var row = Math.Min(c.Position.Row, XLHelper.MaxRowNumber);
            var frNumber = row - 1;
            var rowHeight = cell.Worksheet.Row(row).Height;
            var rowOffset = Math.Min(c.Position.RowOffset, rowHeight);
            var frOffset = Convert.ToInt32(rowOffset);
            var heightFromRows = rowHeight - rowOffset;
            while (heightFromRows <= cHeight && row < XLHelper.MaxRowNumber)
            {
                rowHeight = cell.Worksheet.Row(++row).Height;
                heightFromRows += rowHeight;
            }

            // The shape stops at the end of the last row of the sheet.
            var lrNumber = row - 1;
            var lrOffset = Convert.ToInt32(rowHeight - Math.Max(0, heightFromRows - cHeight));
            return new Anchor
            {
                Text = string.Concat(
                    fcNumber, ", ", fcOffset, ", ",
                    frNumber, ", ", frOffset, ", ",
                    lcNumber, ", ", lcOffset, ", ",
                    lrNumber, ", ", lrOffset
                    )
            };
        }

        /// <summary>
        /// Get the width that a column has on the screen. A hidden column has no width.
        /// </summary>
        private static Double GetVisibleWidth(XLWorksheet worksheet, Int32 columnNumber)
        {
            // Do not create a column for each column of the tail, because the tail can have most columns of the sheet.
            var columns = worksheet.Internals.ColumnsCollection;
            if (columns.Tail is { } tail && tail.Contains(columnNumber) && !columns.ContainsKey(columnNumber))
                return tail.IsHidden ? 0 : Math.Max(0, tail.Width);

            var column = worksheet.Column(columnNumber);
            return column.IsHidden ? 0 : Math.Max(0, column.Width);
        }

        private static StringValue GetCommentStyle(XLCell cell)
        {
            var c = cell.GetComment();
            var sb = new StringBuilder("position:absolute; ");

            sb.Append("visibility:");
            sb.Append(c.Visible ? "visible" : "hidden");
            sb.Append(";");

            sb.Append("width:");
            sb.Append(Math.Round(c.Style.Size.Width * 7.5, 2).ToInvariantString());
            sb.Append("pt;");
            sb.Append("height:");
            sb.Append(Math.Round(c.Style.Size.Height, 2).ToInvariantString());
            sb.Append("pt;");

            sb.Append("z-index:");
            sb.Append(c.ZOrder.ToInvariantString());

            return sb.ToString();
        }

    }
}
