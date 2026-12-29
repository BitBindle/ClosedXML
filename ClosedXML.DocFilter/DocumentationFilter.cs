using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Reflection.Metadata;
using System.Reflection.PortableExecutable;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;

namespace ClosedXML.DocFilter;

/// <summary>
/// Removes the members that are not visible outside of the assembly from the XML documentation file of the assembly.
/// </summary>
public static class DocumentationFilter
{
    /// <summary>
    /// Change the documentation file, so it has only the members that a user of the assembly can use.
    /// </summary>
    /// <param name="assemblyPath">The path of the compiled assembly.</param>
    /// <param name="documentationPath">The path of the documentation file of the assembly.</param>
    /// <param name="cancellationToken">The token that stops the change.</param>
    public static async Task RemoveInternalMembersAsync(string assemblyPath, string documentationPath, CancellationToken cancellationToken)
    {
        var assembly = await File.ReadAllBytesAsync(assemblyPath, cancellationToken);
        using var peReader = new PEReader(ImmutableCollectionsMarshal.AsImmutableArray(assembly));
        var visibleNames = GetVisibleNames(peReader.GetMetadataReader());

        XDocument documentation;
        await using (var input = OpenFile(documentationPath, FileMode.Open, FileAccess.Read))
            documentation = await XDocument.LoadAsync(input, LoadOptions.PreserveWhitespace, cancellationToken);

        RemoveInternalMembers(documentation, visibleNames);

        // If the build stops during the write, the documentation file stays valid.
        var temporaryPath = documentationPath + ".tmp";
        await using (var output = OpenFile(temporaryPath, FileMode.Create, FileAccess.Write))
            await documentation.SaveAsync(output, SaveOptions.DisableFormatting, cancellationToken);

        File.Move(temporaryPath, documentationPath, overwrite: true);
    }

    private static FileStream OpenFile(string path, FileMode mode, FileAccess access)
    {
        return new FileStream(path, mode, access, FileShare.None, bufferSize: 81920, useAsync: true);
    }

    private static void RemoveInternalMembers(XDocument documentation, HashSet<string> visibleNames)
    {
        var members = documentation.Descendants("member").ToDictionary(GetId);
        var kept = new HashSet<string>(members.Keys.Where(id => visibleNames.Contains(GetName(id))));

        // The documentation of a visible member can come from an internal member.
        var pending = new Queue<string>(kept);
        while (pending.TryDequeue(out var id))
        {
            foreach (var source in members[id].Descendants("inheritdoc").Select(e => (string?)e.Attribute("cref")))
            {
                if (source is not null && members.ContainsKey(source) && kept.Add(source))
                    pending.Enqueue(source);
            }
        }

        foreach (var (id, member) in members)
        {
            if (kept.Contains(id))
                continue;

            // Without the line break before the member, the file has no empty lines.
            if (member.PreviousNode is XText lineBreak)
                lineBreak.Remove();

            member.Remove();
        }
    }

    private static string GetId(XElement member) => (string)member.Attribute("name")!;

    /// <summary>
    /// Get the name of a member without its generic parameters and its parameters. Overloads have the same name, so if one
    /// overload is visible, the file keeps the documentation of each overload.
    /// </summary>
    private static string GetName(string id)
    {
        var parameters = id.IndexOf('(');
        var name = parameters < 0 ? id : id[..parameters];
        var genericParameters = name.IndexOf("``", StringComparison.Ordinal);
        return genericParameters < 0 ? name : name[..genericParameters];
    }

    /// <summary>
    /// Get the names of the types and the members that are visible outside of the assembly. The names have the format of the
    /// documentation file, see <see cref="GetName"/>.
    /// </summary>
    private static HashSet<string> GetVisibleNames(MetadataReader reader)
    {
        var names = new HashSet<string>();
        foreach (var typeHandle in reader.TypeDefinitions)
        {
            var type = reader.GetTypeDefinition(typeHandle);
            if (!IsVisible(reader, type))
                continue;

            var typeName = GetTypeName(reader, type);
            names.Add($"T:{typeName}");

            foreach (var method in type.GetMethods().Select(reader.GetMethodDefinition))
            {
                if (IsVisible(method.Attributes))
                    names.Add($"M:{typeName}.{reader.GetString(method.Name).Replace('.', '#')}");
            }

            foreach (var field in type.GetFields().Select(reader.GetFieldDefinition))
            {
                if (IsVisible((MethodAttributes)field.Attributes))
                    names.Add($"F:{typeName}.{reader.GetString(field.Name)}");
            }

            foreach (var property in type.GetProperties().Select(reader.GetPropertyDefinition))
            {
                var accessors = property.GetAccessors();
                if (IsVisibleAccessor(reader, accessors.Getter) || IsVisibleAccessor(reader, accessors.Setter))
                    names.Add($"P:{typeName}.{reader.GetString(property.Name)}");
            }

            foreach (var item in type.GetEvents().Select(reader.GetEventDefinition))
            {
                if (IsVisibleAccessor(reader, item.GetAccessors().Adder))
                    names.Add($"E:{typeName}.{reader.GetString(item.Name)}");
            }
        }

        return names;
    }

    private static string GetTypeName(MetadataReader reader, TypeDefinition type)
    {
        var name = reader.GetString(type.Name);
        if (type.IsNested)
            return $"{GetTypeName(reader, reader.GetTypeDefinition(type.GetDeclaringType()))}.{name}";

        return type.Namespace.IsNil ? name : $"{reader.GetString(type.Namespace)}.{name}";
    }

    private static bool IsVisible(MetadataReader reader, TypeDefinition type)
    {
        return (type.Attributes & TypeAttributes.VisibilityMask) switch
        {
            TypeAttributes.Public => true,
            TypeAttributes.NestedPublic or TypeAttributes.NestedFamily or TypeAttributes.NestedFamORAssem =>
                IsVisible(reader, reader.GetTypeDefinition(type.GetDeclaringType())),
            _ => false
        };
    }

    private static bool IsVisibleAccessor(MetadataReader reader, MethodDefinitionHandle accessor)
    {
        return !accessor.IsNil && IsVisible(reader.GetMethodDefinition(accessor).Attributes);
    }

    // The access flags of a field have the same values as the access flags of a method.
    private static bool IsVisible(MethodAttributes attributes)
    {
        return (attributes & MethodAttributes.MemberAccessMask) is MethodAttributes.Public or MethodAttributes.Family or MethodAttributes.FamORAssem;
    }
}
