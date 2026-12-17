using RDCore.External.Automation;
using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Runtime;
using RDCore.SDK.Runtime.Libraries;
using RDCore.Tests.Runtime.Libraries;
using System.Globalization;
using System.Reflection;
using static RDCore.Tests.Cli.ModuleWorkspace;

namespace RDCore.Tests.Cli;

[TestClass]
public sealed class ZzProbe
{
    private static string Dir => Environment.GetEnvironmentVariable("ZZDIR")!;

    private static readonly (string N, string E, string S)[] Vals =
    [
        ("e5","5",""),("eStr","\"x\"",""),("eEmpty","Empty",""),("eNull","Null",""),("eNothing","Nothing",""),("eVarFive","VarFive()",""),("eVarWid","VarWid()",""),
        ("eNewWid","New Widget",""),("eNewOth","New Other",""),("eNewVal","New Valued",""),("vLong5","v","Dim v As Long: v = 5"),("vVar5","v","Dim v As Variant: v = 5"),
        ("vVarStr","v","Dim v As Variant: v = \"x\""),("vVarEmpty","v","Dim v As Variant"),("vVarNull","v","Dim v As Variant: v = Null"),("vWidNothing","v","Dim v As Widget"),
        ("vOthNothing","v","Dim v As Other"),("vObjNothing","v","Dim v As Object"),("vVarNothing","v","Dim v As Variant: Set v = Nothing"),("vWidWid","v","Dim v As Widget: Set v = New Widget"),
        ("vObjWid","v","Dim v As Object: Set v = New Widget"),("vVarWid","v","Dim v As Variant: Set v = New Widget"),("vOthOth","v","Dim v As Other: Set v = New Other"),
        ("vObjOth","v","Dim v As Object: Set v = New Other"),("vVarOth","v","Dim v As Variant: Set v = New Other"),("vValVal","v","Dim v As Valued: Set v = New Valued"),
        ("vObjVal","v","Dim v As Object: Set v = New Valued"),("vVarVal","v","Dim v As Variant: Set v = New Valued"),
    ];

    private static readonly (string Name, string Source)[] Classes =
    [
        ("Widget", ClassModule("Widget", "Option Explicit", "Public Tag As String")),
        ("Other", ClassModule("Other", "Option Explicit", "Public Tag As String")),
        ("Valued", ClassModule("Valued", "Option Explicit", "Public Property Get Value() As Long", "Attribute Value.VB_UserMemId = 0", "    Value = 7", "End Property")),
        ("Host", ClassModule("Host", "Option Explicit", "Public VW As Widget", "Public VO As Object",
            "Public Sub M(ByVal w As Widget)", "    Trail = \"e\"", "End Sub", "Public Sub R(ByRef w As Widget)", "    Trail = \"e\"", "End Sub",
            "Public Sub O(ByVal x As Object)", "    Trail = \"e\"", "End Sub", "Public Sub RO(ByRef x As Object)", "    Trail = \"e\"", "End Sub",
            "Public Sub P(Optional ByVal w As Widget)", "    Trail = \"e\"", "End Sub", "Public Property Set S(ByVal w As Widget)", "    Trail = \"e\"", "End Property",
            "Public Property Let L(ByVal w As Widget)", "    Trail = \"e\"", "End Property",
            "Public Sub Bump(ByRef n As Long)", "    n = n + 1", "End Sub", "Public Sub Fill(ByRef a() As Long)", "    a(0) = 99", "End Sub",
            "Public Sub Opt(Optional ByVal x As Object, Optional ByVal n As Long)", "    If x Is Nothing Then Debug.Print \"Nothing\", n Else Debug.Print TypeName(x), n", "End Sub")),
    ];

    private static readonly string[] Keys = ["M", "R", "O", "RO", "P", "S:Set", "S:Let", "L:Let", "L:Set", "VW:Set", "VW:Let", "VO:Set", "VO:Let"];

    private static string Stmt(string way, string key, string v)
    {
        var parts = key.Split(':');
        if (way == "CallByName")
        {
            return $"CallByName h, \"{parts[0]}\", {(parts.Length == 1 ? "VbMethod" : "Vb" + parts[1])}, {v}";
        }

        var r = way.StartsWith("late") ? "o" : "h";
        return parts.Length == 1 ? $"{r}.{key} {v}" : $"{(parts[1] == "Set" ? "Set " : "")}{r}.{parts[0]} = {v}";
    }

    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter)]
    [DataRow(VBExecutionEngine.Compiled)]
    public async Task Grid(VBExecutionEngine engine)
    {
        var expected = new Dictionary<(string, string, string), string>();
        string way = "", path = @"C:\Dev\Claude\oracle\callbyname-class-check\results-2026-12-16.md";
        foreach (var line in File.ReadAllLines(path))
        {
            if (line.StartsWith("## ")) way = line.Contains("Let into") ? "" : line[3..].Split(' ')[0];
            var cells = line.Split('|');
            if (way is "CallByName" or "late-bound" or "early-bound" && cells.Length > 28 && Keys.Contains(cells[1].Trim()))
            {
                for (var i = 0; i < Vals.Length; i++) expected[(way, cells[1].Trim(), Vals[i].N)] = cells[i + 2].Trim();
            }
        }

        var lines = new List<string>();
        foreach (var w in new[] { "CallByName", "late-bound", "early-bound" })
        {
            var subs = new System.Text.StringBuilder();
            var main = new System.Text.StringBuilder();
            var n = 0;
            foreach (var k in Keys) foreach (var v in Vals)
            {
                if (expected[(w, k, v.N)] == "CE" || w == "early-bound" && v.N is "eEmpty" or "eNull" && w == "early-bound" || w != "CallByName" && k.EndsWith(":Set") && v.N is "e5" or "eStr" or "eEmpty" or "eNull" or "vLong5" && w != "CallByName" && k.EndsWith(":Set")) continue;
                n++;
                subs.Append($"Private Sub T{n}()\r\nDim h As Host: Set h = New Host\r\nDim o As Object: Set o = h\r\n{v.S}\r\nTrail = \"\"\r\nOn Error Resume Next\r\n{Stmt(w, k, v.E)}\r\nDebug.Print \"{k};{v.N};\" & Err.Number & Trail\r\nEnd Sub\r\n");
                main.Append($"T{n}\r\n");
            }

            string[] output; try { output = await RunAsync(Classes, $"Attribute VB_Name = \"Program\"\r\nPublic Trail As String\r\nPublic Function VarFive() As Variant\r\nVarFive = 5\r\nEnd Function\r\nPublic Function VarWid() As Variant\r\nSet VarWid = New Widget\r\nEnd Function\r\n{subs}Public Sub Main()\r\n{main}End Sub\r\n", engine); } catch (Exception e) { lines.Add(w + " " + e.Message.Replace("\r\n", " ")); continue; }
            lines.Add($"{w}: {n} cells, {output.Length} lines");
            if (output.Length != n) lines.AddRange(output.Take(3).Concat(output.TakeLast(3)));
            foreach (var g in output.Select(x => x.Split(';')).Where(x => x.Length == 3).Select(x => (K: x[0], V: x[1], A: x[2], E: expected[(w, x[0], x[1])])).Where(x => x.A != x.E).GroupBy(x => (x.K, x.A, x.E)))
            {
                lines.Add($"  {w} {g.Key.K}: ours {g.Key.A}, Excel {g.Key.E}: {string.Join(" ", g.Select(x => x.V))}");
            }
        }

        var more = new (string, string)[]
        {
            ("Fill CBN", "Dim a(2) As Long: CallByName h, \"Fill\", VbMethod, a: Debug.Print a(0)"), ("Fill late", "Dim a(2) As Long: o.Fill a: Debug.Print a(0)"),
            ("Fill early", "Dim a(2) As Long: h.Fill a: Debug.Print a(0)"),
            ("FillDyn CBN", "Dim a() As Long: ReDim a(2): CallByName h, \"Fill\", VbMethod, a: Debug.Print a(0)"), ("FillDyn late", "Dim a() As Long: ReDim a(2): o.Fill a: Debug.Print a(0)"),
            ("Bump CBN", "Dim i As Long: i = 5: CallByName h, \"Bump\", VbMethod, i: Debug.Print i"), ("Bump late", "Dim i As Long: i = 5: o.Bump i: Debug.Print i"),
            ("BumpEl CBN", "Dim a(2) As Long: a(1) = 5: CallByName h, \"Bump\", VbMethod, a(1): Debug.Print a(1)"), ("BumpEl late", "Dim a(2) As Long: a(1) = 5: o.Bump a(1): Debug.Print a(1)"),
            ("BumpVar CBN", "Dim v As Variant: v = 5&: CallByName h, \"Bump\", VbMethod, v: Debug.Print v"), ("BumpVar late", "Dim v As Variant: v = 5&: o.Bump v: Debug.Print v"),
            ("Skip CBN", "CallByName h, \"Opt\", VbMethod, , 4"), ("Both CBN", "CallByName h, \"Opt\", VbMethod"), ("Skip late", "o.Opt , 4"), ("Skip early", "h.Opt , 4"),
        };
        foreach (var (name, s) in more)
        {
            lines.Add(name + ": " + string.Join(",", await RunAsync(Classes, $"Attribute VB_Name = \"Program\"\r\nPublic Trail As String\r\nPublic Sub Main()\r\nDim h As Host: Set h = New Host\r\nDim o As Object: Set o = h\r\nOn Error Resume Next\r\n{s.Replace(": ", "\r\n")}\r\nDebug.Print \"e\" & Err.Number\r\nEnd Sub\r\n", engine)));
        }

        File.WriteAllLines(Path.Combine(Dir, $"grid-{Environment.GetEnvironmentVariable("ZZTAG")}-{engine}.txt"), lines);
    }

    private static MemberDescription Sub(string name, string type, bool byVal = false, bool optional = false)
        => new() { Name = name, Kind = MemberKind.Method, Parameters = [new ParameterDescription { Name = "x", Type = type, IsByVal = byVal, IsOptional = optional }] };

    private static readonly LibraryDescription Srv = new()
    {
        Name = "Srv",
        Classes =
        [
            new ClassDescription
            {
                Name = "Node", ProgId = "Srv.Node", IsCreatable = true,
                Members =
                [
                    Sub("BumpL", "Long"), Sub("BumpV", "Variant"), Sub("BumpS", "String"), Sub("BumpK", "Node"), Sub("LinkV", "Node", true), Sub("Lost", "Gone"), Sub("Obj", "Object", true), Sub("Arr", "Long()"),
                ],
            },
            new ClassDescription { Name = "Leaf", ProgId = "Srv.Leaf", IsCreatable = true, Members = [] },
        ],
    };

    private sealed class Thing(string name) { public override string ToString() => name; }

    private sealed class Server : IAutomationServer
    {
        public List<string> Got = [];
        public bool IsAvailable => true;
        public object CreateObject(string progId) => new Thing(progId);
        public object GetObject(ExternalObjectRequest request) => new Thing("got");
        public object? Invoke(object target, string member, AutomationInvocation invocation, object?[] arguments, bool[] byReference, CultureInfo culture)
        {
            Got.Add($"{member}({string.Join(",", arguments.Select((a, i) => $"{(byReference[i] ? "&" : "")}{a?.GetType().Name ?? "null"}={a}"))})");
            for (var i = 0; i < arguments.Length; i++)
            {
                if (byReference[i]) arguments[i] = arguments[i] switch { int n => n + 10, short n => (short)(n + 10), string s => s + "!", _ => arguments[i] };
            }

            return null;
        }

        public string? ClassNameOf(object target) => target is Thing t ? t.ToString() : null;
        public bool? IsInstanceOf(object target, string library, string className) => target is Thing t && t.ToString() == library + "." + className;
        public void Release(object handle) { }
        public bool MoveNext(object enumerator, out object? current) { current = null; return false; }
        public void Reset(object enumerator) { }
        public void Advise(object source, IAutomationEventSink sink) { }
        public void Unadvise(object source) { }
    }

    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter)]
    [DataRow(VBExecutionEngine.Compiled)]
    public async Task Library(VBExecutionEngine engine)
    {
        var lines = new List<string>();
        foreach (var (member, setup, arg) in new[]
        {
            ("BumpL", "Dim i As Long: i = 1", "i"), ("BumpL", "Dim i As Integer: i = 1", "i"), ("BumpL", "Dim i As Variant: i = 1", "i"), ("BumpL", "Dim a(1) As Long, i: a(1) = 1", "a(1)"),
            ("BumpV", "Dim i As Long: i = 1", "i"), ("BumpV", "Dim i As Variant: i = 1", "i"), ("BumpS", "Dim i As String: i = \"a\"", "i"), ("BumpV", "Dim i As String: i = \"a\"", "i"),
            ("BumpK", "Dim i As Long: i = 1", "i"), ("BumpK", "Dim i", "5"), ("BumpK", "Dim i", "\"x\""), ("BumpK", "Dim i", "Nothing"), ("BumpK", "Dim i", "Empty"), ("BumpK", "Dim i", "Null"), ("BumpK", "Dim i", "New Srv.Leaf"), ("BumpK", "Dim i", "New Srv.Node"),
            ("BumpK", "Dim i, k As Srv.Node: Set k = n", "k"), ("BumpK", "Dim i, k As Object: Set k = n", "k"), ("BumpK", "Dim i, k As Variant: Set k = n", "k"), ("BumpK", "Dim i, k As Srv.Leaf: Set k = New Srv.Leaf", "k"), ("BumpK", "Dim i, k As Variant: k = 5", "k"),
            ("LinkV", "Dim i", "5"), ("LinkV", "Dim i", "Nothing"), ("LinkV", "Dim i", "New Srv.Leaf"), ("LinkV", "Dim i, k As Variant: k = 5", "k"), ("LinkV", "Dim i", "n"),
            ("Lost", "Dim i", "5"), ("Lost", "Dim i", "n"), ("Lost", "Dim i, k As Object: Set k = n", "k"), ("Lost", "Dim i, k As Srv.Node: Set k = n", "k"), ("Lost", "Dim i", "Nothing"), ("Lost", "Dim i As Long: i = 1", "i"),
            ("Obj", "Dim i", "5"), ("Obj", "Dim i", "Nothing"), ("Obj", "Dim i", "n"),
        })
        {
            foreach (var (way, call) in new[] { ("early", $"n.{member} {arg}"), ("late", $"o.{member} {arg}"), ("cbn", $"CallByName n, \"{member}\", VbMethod, {arg}"), ("got", $"g.{member} {arg}"), ("gcbn", $"CallByName g, \"{member}\", VbMethod, {arg}") })
            {
                var server = new Server();
                string result;
                try
                {
                    var output = await RunAsync([], $"Attribute VB_Name = \"Program\"\r\nPublic Sub Main()\r\nDim n As Srv.Node, o As Object, g As Object\r\nSet n = New Srv.Node\r\nSet o = n\r\nSet g = GetObject(\"C:\\a.b\")\r\n{setup.Replace(": ", "\r\n")}\r\nOn Error Resume Next\r\n{call}\r\nDebug.Print \"e\" & Err.Number & \" i=\" & {(arg == "a(1)" ? "a(1)" : "i")}\r\nEnd Sub\r\n",
                        new WorkspaceLibraries(["Srv"], new InMemoryLibrarySource(Srv), server, true), engine);
                    result = string.Join(",", output);
                }
                catch (Exception e)
                {
                    result = e.GetType().Name + " " + e.Message.Replace("\r\n", " ")[..Math.Min(160, e.Message.Length - 1)];
                }

                lines.Add($"{member,-6} {setup,-42} {arg,-14} {way,-6} {result} | {string.Join(" ", server.Got)}");
            }
        }

        File.WriteAllLines(Path.Combine(Dir, $"lib-{Environment.GetEnvironmentVariable("ZZTAG")}-{engine}.txt"), lines);
    }
}
