using System;
using ClosedXML.DocFilter;

if (args.Length != 2)
{
    await Console.Error.WriteLineAsync("Usage: ClosedXML.DocFilter <assembly> <documentation file>");
    return 1;
}

await DocumentationFilter.RemoveInternalMembersAsync(args[0], args[1]);
return 0;
