// Keep this file CodeMaid organised and cleaned
using DocumentFormat.OpenXml.Packaging;
using System;
using System.Linq;

namespace ClosedXML.Extensions
{
    internal static class OpenXmlPartContainerExtensions
    {
        public static Boolean HasPartWithId(this OpenXmlPartContainer container, String relId)
        {
            return container.Parts.Any(p => p.RelationshipId.Equals(relId));
        }

        /// <summary>
        /// Does the container have a part of the type with the id? After a failed save, an object can have the id of a part that
        /// the source does not have. A different part can then have the id.
        /// </summary>
        public static Boolean HasPartWithId<T>(this OpenXmlPartContainer container, String? relId)
            where T : OpenXmlPart
        {
            return !String.IsNullOrEmpty(relId) && container.TryGetPartById(relId, out var part) && part is T;
        }
    }
}
