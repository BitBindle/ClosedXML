using System;
using System.Threading;
using ClosedXML.DocFilter;

if (args.Length != 2)
{
    await Console.Error.WriteLineAsync("Usage: ClosedXML.DocFilter <assembly> <documentation file>");
    return 1;
}

using var cancellation = new CancellationTokenSource();
Console.CancelKeyPress += (_, e) =>
{
    e.Cancel = true;
    cancellation.Cancel();
};

await DocumentationFilter.RemoveInternalMembersAsync(args[0], args[1], cancellation.Token);
return 0;
