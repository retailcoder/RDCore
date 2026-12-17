using RDCore.SDK.Runtime; using RDCore.SDK.Runtime.Libraries; using RDCore.SDK.Runtime.Abstract.Execution; using RDCore.SDK.Platform.Protocol; using RDCore.Tests.Runtime.Libraries; using System.Diagnostics; using static RDCore.Tests.Cli.ModuleWorkspace;
namespace RDCore.Tests.Cli;
[TestClass] public sealed class ZzPerf
{
    [TestMethod] public async Task Loops()
    {
        var lib = LibraryJson.Read(File.ReadAllText(@"C:\Dev\RDCore-libtypes\Symbols\Scripting.json")); var lines = new List<string>();
        foreach (var (name, decl) in new[] { ("Variant key", "Dim k As Variant"), ("Long key", "Dim k As Long"), ("literal", "") })
        foreach (var engine in new[] { VBExecutionEngine.Compiled, VBExecutionEngine.Interpreter })
        {
            async Task<(double, long)> Go(int n)
            {
                var a = GC.GetTotalAllocatedBytes(true); var w = Stopwatch.StartNew();
                var o = await RunAsync([], $"Attribute VB_Name = \"Program\"\r\nPrivate Function Go(ByVal n As Long) As Long\r\nDim d As Scripting.Dictionary\r\nSet d = New Scripting.Dictionary\r\n{decl}\r\n{(decl == "" ? "" : "k = 5")}\r\nd.Add 5, 1\r\nDim i As Long, c As Long\r\nFor i = 1 To n\r\nIf d.Exists({(decl == "" ? "5" : "k")}) Then c = c + 1\r\nNext\r\nGo = c\r\nEnd Function\r\nPublic Sub Main()\r\nDebug.Print Go({n})\r\nEnd Sub\r\n", new WorkspaceLibraries(["Scripting"], new InMemoryLibrarySource(lib), null!, true), engine);
                Assert.AreEqual(n.ToString(), string.Join(",", o).Trim()); return (w.Elapsed.TotalMilliseconds, GC.GetTotalAllocatedBytes(true) - a);
            }
            await Go(1000); const int N = 100000; var r = new List<double>(); long al = 0;
            for (var i = 0; i < 5; i++) { var z = await Go(1); var x = await Go(N); r.Add((x.Item1 - z.Item1) * 1e6 / N); al = (x.Item2 - z.Item2) / N; }
            r.Sort(); lines.Add($"{name,-12} {engine,-12} {r[2]:F0} ns/call (min {r[0]:F0} max {r[4]:F0}), {al} bytes/call");
        }
        File.WriteAllLines(Path.Combine(Environment.GetEnvironmentVariable("ZZDIR")!, $"perf-{Environment.GetEnvironmentVariable("ZZTAG")}.txt"), lines);
    }
}
