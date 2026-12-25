using System.IO;
using System.Linq;
using System.Xml;
using ClosedXML.Utils;
using ClosedXML.Extensions;
using DocumentFormat.OpenXml.Packaging;
using static ClosedXML.Excel.XLWorkbook;
using static ClosedXML.Excel.IO.OpenXmlConst;

namespace ClosedXML.Excel.IO
{
    internal class SharedStringTableWriter
    {
        internal static void GenerateSharedStringTablePartContent(XLWorkbook workbook, SharedStringTablePart sharedStringTablePart,
            SaveContext context)
        {
            // Call all table headers to make sure their names are filled
            workbook.Worksheets.ForEach(w => w.Tables.ForEach(t => _ = ((XLTable)t).FieldNames.Count));

            ShareTotalsRowLabels(workbook);

            // The cell of a formula does not have a reference to the shared string of the name.
            var headerCells = workbook.WorksheetsInternal
                .SelectMany<XLWorksheet, XLTable>(sheet => sheet.Tables)
                .SelectMany(table => table.GetHeaderCellsWithFormula())
                .Select(header => (Point: new SheetPoint(header.Cell.Worksheet.Name, header.Cell.Point), StringId: workbook.SharedStringTable.IncreaseRef(header.Name, inline: false)))
                .ToList();
            try
            {
                WriteSharedStrings(workbook, sharedStringTablePart, context);
            }
            finally
            {
                headerCells.ForEach(header => workbook.SharedStringTable.DecreaseRef(header.StringId));
            }

            foreach (var (point, stringId) in headerCells)
                context.HeaderCellsWithFormula.Add(point, context.SstMap[stringId]);
        }

        private static void WriteSharedStrings(XLWorkbook workbook, SharedStringTablePart sharedStringTablePart, SaveContext context)
        {
            var settings = new XmlWriterSettings
            {
                CloseOutput = true,
                Encoding = XLHelper.NoBomUTF8
            };
            var partStream = sharedStringTablePart.GetStream(FileMode.Create);
            using var xml = XmlWriter.Create(partStream, settings);

            xml.WriteStartDocument();

            // Due to streaming and XLWorkbook structure, we don't know count before strings are written.
            // Attributes count and uniqueCount are optional thus are omitted.
            xml.WriteStartElement("x", "sst", Main2006SsNs);

            var sst = workbook.SharedStringTable;
            var map = sst.GetConsecutiveMap();
            context.SstMap = map;
            for (var sharedStringId = 0; sharedStringId < map.Count; ++sharedStringId)
            {
                var continuousId = map[sharedStringId];
                if (continuousId < 0)
                    continue;

                var richText = sst.GetRichText(sharedStringId);
                if (richText is not null)
                {
                    xml.WriteStartElement("si", Main2006SsNs);
                    TextSerializer.WriteRichTextElements(xml, richText, context);
                    xml.WriteEndElement(); // si
                }
                else
                {
                    xml.WriteStartElement("si", Main2006SsNs);
                    xml.WriteStartElement("t", Main2006SsNs);
                    var sharedString = sst[sharedStringId];
                    if (sharedString.Length > 0 && (char.IsWhiteSpace(sharedString[0]) || char.IsWhiteSpace(sharedString[^1])))
                        xml.WritePreserveSpaceAttr();

                    xml.WriteString(XmlEncoder.EncodeString(sharedString));
                    xml.WriteEndElement(); // t
                    xml.WriteEndElement(); // si
                }
            }

            xml.WriteEndElement(); // SharedStringTable
            xml.Close();
        }

        /// <summary>
        /// Excel compares the label of the table part with the shared string of the totals cell. So a label can't be an
        /// inline text.
        /// </summary>
        private static void ShareTotalsRowLabels(XLWorkbook workbook)
        {
            foreach (var worksheet in workbook.Worksheets)
            {
                foreach (var table in worksheet.Tables)
                {
                    foreach (var field in table.Fields.Cast<XLTableField>())
                    {
                        if (field.GetLabelOfTotalsCell() is not null)
                            field.TotalsCell!.ShareString = true;
                    }
                }
            }
        }
    }
}
