using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Runtime.Abstract.Execution;
using static RDCore.Tests.Cli.ModuleWorkspace;
using Template = RDCore.Tests.Oracle.OracleRowProgram;

namespace RDCore.Tests.Oracle;

/// <summary>
/// The program of a grid of measured rows: the <c>Program</c> module every row of the grid runs in, and the classes and modules beside it. A row's body is
/// <c>[class lines &amp;&amp; ][module-level lines || ]statements</c>, the lines of each part separated by <c> ;; </c>: the statements take the place of
/// <c>{BODY}</c>, indented; the module-level lines that of <c>{DECLARATIONS}</c>; the class lines are added to the class <c>Box</c>; <c>{FILE}</c> is
/// the path of a file of the row's own.
/// </summary>
internal sealed record OracleRowProgram(string Program, (string Name, string Source)[]? Classes = null, (string Name, string Source)[]? Modules = null)
{
    private static readonly VBExecutionEngine[] Engines = [VBExecutionEngine.Interpreter, VBExecutionEngine.Compiled];

    private (IReadOnlyList<(string Name, string Source)> Classes, IReadOnlyList<(string Name, string Source)> Modules, string Source) Build(
        string body, string? file = null)
    {
        var classLines = string.Empty;
        var rest = body;
        if (rest.Split("&&") is [var forTheClass, var afterTheClass])
        {
            classLines = forTheClass.Trim();
            rest = afterTheClass;
        }

        var declarations = string.Empty;
        if (rest.Split("||") is [var forTheModule, var statements])
        {
            declarations = forTheModule.Trim();
            rest = statements;
        }

        static string Lines(string part, string indent)
            => part.Length == 0 ? string.Empty : string.Join("\r\n", part.Split(" ;; ").Select(line => indent + line));

        Assert.IsTrue(declarations.Length == 0 || Program.Contains("{DECLARATIONS}", StringComparison.Ordinal),
            "the row has module-level lines the program has no place for");
        var source = Program.ReplaceLineEndings("\r\n")
            .Replace("{DECLARATIONS}", Lines(declarations, string.Empty), StringComparison.Ordinal)
            .Replace("{BODY}", Lines(rest.Trim(), "    "), StringComparison.Ordinal)
            .Replace("{FILE}", file ?? string.Empty, StringComparison.Ordinal);
        (string Name, string Source)[] classes = [.. (Classes ?? []).Select(module
            => classLines.Length > 0 && module.Name == "Box" ? (module.Name, module.Source + Lines(classLines, string.Empty) + "\r\n") : module)];
        return (classes, Modules ?? [], source);
    }

    /// <summary>
    /// Runs the row in each engine and compares what it printed with what MS-VBA printed. A row MS-VBA refuses to compile (<c>COMPILE &lt;message&gt;</c>)
    /// is refused with that message.
    /// </summary>
    public async Task AssertRowAsync(string id, string body, string expected, WorkspaceLibraries? libraries = null, bool file = false)
    {
        if (expected.StartsWith("COMPILE", StringComparison.Ordinal))
        {
            var (classes, modules, source) = Build(body);
            StringAssert.Contains(
                string.Join(" / ", await LoadErrorsAsync(classes, modules, source)), expected["COMPILE".Length..].TrimStart(':', ' '), id);
            return;
        }

        foreach (var engine in Engines)
        {
            // a file row writes a file of its own, in the temporary folder, and removes it, as RecordFileBytesTests does.
            var path = file ? Path.Combine(Path.GetTempPath(), $"rdcore-oracle-row-{Guid.NewGuid():N}.bin") : null;
            try
            {
                var (classes, modules, source) = Build(body, path);
                var output = libraries is null ? await RunAsync(classes, modules, source, engine) : await RunAsync(classes, source, libraries, engine);
                Assert.AreEqual(expected, string.Join("\n", output), $"{id}, {engine}");
            }
            finally
            {
                if (path is not null)
                {
                    try
                    {
                        File.Delete(path);
                    }
                    catch (IOException)
                    {
                    }
                }
            }
        }
    }

    /// <summary>
    /// Loads and runs a row whose module may have a syntax error, which is found before either engine runs: a row MS-VBA refuses
    /// (<c>COMPILE: &lt;message&gt;</c>) does not run, and an error says what MS-VBA said; any other row prints what MS-VBA printed.
    /// </summary>
    public async Task AssertSyntaxRowAsync(string id, string body, string expected)
    {
        var (_, _, source) = Build(body);
        var result = await RunWithSyntaxErrorsAsync(source);
        var diagnostics = result.Diagnostics;
        var said = $"{id}: {result.ErrorMessage} {(diagnostics is null ? string.Empty : string.Join("; ", diagnostics))}";
        if (expected.StartsWith("COMPILE: ", StringComparison.Ordinal))
        {
            var message = expected["COMPILE: ".Length..];
            Assert.AreNotEqual(ExecutionOutcome.Completed, result.Outcome, said);
            Assert.IsTrue(diagnostics is not null && diagnostics.Any(error => error.StartsWith(message, StringComparison.Ordinal)), said);
            return;
        }

        Assert.AreEqual(ExecutionOutcome.Completed, result.Outcome, said);
        Assert.AreEqual(expected, string.Join("\n", result.Output.Select(line => line.Trim())), id);
    }
}

/// <summary>
/// Rows MS-VBA answered (Excel 16.0, 64-bit; the grids are under <c>oracle\</c> in the notes repository) that no other test pins and that reading the
/// code did not settle: each row is the grid's program and the line MS-VBA printed, run in both engines. Written from the grids on 2026-12-23 and not
/// run then: a row that fails is either a difference from MS-VBA to report, or a row whose program this class built wrongly.
/// </summary>
/// <remarks>
/// A row's first argument is its grid and its id in it. The comparison of every row of these grids, with the rows other tests pin and the rows that
/// differ by reading, is the report <c>oracle-rows-compared.md</c> of the language core audit of 2026-12-23.
/// </remarks>
[TestClass]
public sealed class UnpinnedOracleRowsTests
{
    private static Task AssertRowAsync(Template program, string id, string body, string expected) => program.AssertRowAsync(id, body, expected);

    private static Task AssertSyntaxRowAsync(Template program, string id, string body, string expected) => program.AssertSyntaxRowAsync(id, body, expected);

    // ====================================================================================================
    // callbyname-class-check
    // ====================================================================================================

    // oracle\callbyname-class-check: the rows that reading could not settle.
    // Excel 16.0 build 20625, 64-bit. The oracle's support modules (oracle\callbyname-class-check\support): Log.bas's variables and functions are in
    // Program,
    // which the classes see as they saw Log's. Each row's body is the oracle's probe: its setup, the statement under On Error Resume Next, then the line
    // the probe returned - Err.Number, and what the probe printed after it. Err.Description and Err.Source are left out of the line (wording and the
    // project's name are not what a row is about): "13|Type mismatch|not entered" is "13|not entered" here.
    internal static readonly Template CallByNameClassCheck = new(
        Program: """
            Attribute VB_Name = "Program"
            Option Explicit
            Public Trail As String
            Public OptX As String
            Public OptN As Long
            Public Function VarFive() As Variant
                VarFive = 5
            End Function
            Public Function VarWid() As Variant
                Set VarWid = New Widget
            End Function
            Public Function Show(ByRef v As Variant) As String
                If IsArray(v) Then
                    Show = "array(" & v(0) & ")"
                Else
                    Show = TypeName(v) & "=" & v
                End If
            End Function
            Private Function Probe() As String
                Dim h As Host: Set h = New Host
                Dim o As Object: Set o = h
            {BODY}
            End Function
            Public Sub Main()
                Debug.Print Probe()
            End Sub
            """,
        Classes:
        [
            ("Widget", ClassModule("Widget", "Option Explicit", "Public Tag As String")),
            ("Other", ClassModule("Other", "Option Explicit", "Public Tag As String")),
            ("Valued", ClassModule("Valued", "Option Explicit",
                "Public Property Get Value() As Long", "Attribute Value.VB_UserMemId = 0", "    Value = 7", "End Property")),
            ("Host", ClassModule("Host", "Option Explicit",
                "Public VW As Widget", "Public VO As Object",
                "Public Sub M(ByVal w As Widget)", "    Trail = Trail & \"M \"", "End Sub",
                "Public Sub R(ByRef w As Widget)", "    Trail = Trail & \"R \"", "End Sub",
                "Public Sub O(ByVal x As Object)", "    Trail = Trail & \"O \"", "End Sub",
                "Public Sub RO(ByRef x As Object)", "    Trail = Trail & \"RO \"", "End Sub",
                "Public Sub P(Optional ByVal w As Widget)", "    Trail = Trail & \"P \"", "End Sub",
                "Public Property Set S(ByVal w As Widget)", "    Trail = Trail & \"S \"", "End Property",
                "Public Property Let L(ByVal w As Widget)", "    Trail = Trail & \"L \"", "End Property",
                "Public Sub Bump(ByRef n As Long)", "    Trail = Trail & \"Bump \"", "    n = n + 1", "End Sub",
                "Public Sub Fill(ByRef a() As Long)", "    Trail = Trail & \"Fill \"", "    a(0) = 99", "End Sub",
                "Public Sub Opt(Optional ByVal x As Object, Optional ByVal n As Long)", "    Trail = Trail & \"Opt \"",
                "    If x Is Nothing Then OptX = \"Nothing\" Else OptX = TypeName(x)", "    OptN = n", "End Sub",
                "Public Sub PA(ParamArray a() As Variant)", "    Trail = Trail & \"PA \"", "    a(0) = 99", "End Sub",
                "Public Sub PB(ParamArray a() As Variant)", "    Trail = Trail & \"PB \"", "    If IsArray(a(0)) Then a(0)(0) = 88", "End Sub")),
        ]);

    // rows no reading settled (oracle-rows-compared.md, "can't tell"). Scripting.Dictionary is the platform's own; the early-bound Dictionary rows
    // (K235-K243, K262-K270)
    // need the Scripting library referenced by the workspace and are not here; the FileSystemObject and TextStream rows read the machine's files and
    // are not here.
    [TestMethod]
    [DataRow("ABF/A013", "Dim a(2) As Long: a(0) = 5 ;; Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"Fill\", VbMethod, a ;; Probe = "
        + "Err.Number & \"|a0=\" & a(0) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|a0=99|entered",
        DisplayName = "CallByName, Fill(a() As Long), given fixed Long()")]
    [DataRow("ABF/A016", "Dim a() As Long: ReDim a(2): a(0) = 5 ;; Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"Fill\", VbMethod, a ;; "
        + "Probe = Err.Number & \"|a0=\" & a(0) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|a0=99|entered",
        DisplayName = "CallByName, Fill(a() As Long), given dynamic Long()")]
    [DataRow("ABF/B022", "OptX = \"(not entered)\": OptN = -1 ;; Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"Opt\", VbMethod, , 4 ;; "
        + "Probe = Err.Number & \"|x=\" & OptX & \"|n=\" & OptN", "0|x=Nothing|n=4",
        DisplayName = "CallByName, Opt(Optional x As Object, Optional n As Long), given skip x, n = 4")]
    [DataRow("KN/K217", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, 5, \"item\" ;; Dim r1 As String ;; r1 = "
        + "Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add(Key = V, 'item'), given n5")]
    [DataRow("KN/K218", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, \"x\", \"item\" ;; Dim r1 As String ;; r1 = "
        + "Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add(Key = V, 'item'), given nStr")]
    [DataRow("KN/K219", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, Empty, \"item\" ;; Dim r1 As String ;; r1 = "
        + "Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add(Key = V, 'item'), given nEmpty")]
    [DataRow("KN/K220", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, Null, \"item\" ;; Dim r1 As String ;; r1 = "
        + "Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add(Key = V, 'item'), given nNull")]
    [DataRow("KN/K221", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, Nothing, \"item\" ;; Dim r1 As String ;; r1 = "
        + "Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add(Key = V, 'item'), given nNothing")]
    [DataRow("KN/K222", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, New Widget, \"item\" ;; Dim r1 As String ;; r1 "
        + "= Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add(Key = V, 'item'), given nWidget (project class)")]
    [DataRow("KN/K223", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, vd, \"item\" ;; Dim r1 As String ;; r1 = "
        + "Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add(Key = V, 'item'), given nOtherCom (Dictionary)")]
    [DataRow("KN/K224", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, rt, \"item\" ;; Dim r1 As String ;; r1 = "
        + "Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add(Key = V, 'item'), given nRight")]
    [DataRow("KN/K225", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, rv, \"item\" ;; Dim r1 As String ;; r1 = "
        + "Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add(Key = V, 'item'), given nVarRight")]
    [DataRow("KN/K226", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; d.Add 5, \"item\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe "
        + "= r1 & \"|count=\" & d.Count", "0|count=1", DisplayName = "late-bound, Scripting.Dictionary.Add(Key = V, 'item'), given n5")]
    [DataRow("KN/K227", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; d.Add \"x\", \"item\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; "
        + "Probe = r1 & \"|count=\" & d.Count", "0|count=1", DisplayName = "late-bound, Scripting.Dictionary.Add(Key = V, 'item'), given nStr")]
    [DataRow("KN/K228", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; d.Add Empty, \"item\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; "
        + "Probe = r1 & \"|count=\" & d.Count", "0|count=1", DisplayName = "late-bound, Scripting.Dictionary.Add(Key = V, 'item'), given nEmpty")]
    [DataRow("KN/K229", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; d.Add Null, \"item\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; "
        + "Probe = r1 & \"|count=\" & d.Count", "0|count=1", DisplayName = "late-bound, Scripting.Dictionary.Add(Key = V, 'item'), given nNull")]
    [DataRow("KN/K230", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; d.Add Nothing, \"item\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; "
        + "Probe = r1 & \"|count=\" & d.Count", "0|count=1", DisplayName = "late-bound, Scripting.Dictionary.Add(Key = V, 'item'), given nNothing")]
    [DataRow("KN/K231", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; d.Add New Widget, \"item\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear "
        + ";; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "late-bound, Scripting.Dictionary.Add(Key = V, 'item'), given nWidget (project class)")]
    [DataRow("KN/K232", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; d.Add vd, \"item\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe "
        + "= r1 & \"|count=\" & d.Count", "0|count=1", DisplayName = "late-bound, Scripting.Dictionary.Add(Key = V, 'item'), given nOtherCom (Dictionary)")]
    [DataRow("KN/K233", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; d.Add rt, \"item\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe "
        + "= r1 & \"|count=\" & d.Count", "0|count=1", DisplayName = "late-bound, Scripting.Dictionary.Add(Key = V, 'item'), given nRight")]
    [DataRow("KN/K234", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Variant: rt = \"k\" ;; Dim rv As Variant: "
        + "If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = CreateObject(\"Scripting.Dictionary\") ;; "
        + "Trail = \"\" ;; On Error Resume Next ;; d.Add rv, \"item\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe "
        + "= r1 & \"|count=\" & d.Count", "0|count=1", DisplayName = "late-bound, Scripting.Dictionary.Add(Key = V, 'item'), given nVarRight")]
    [DataRow("KN/K244", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, "
        + "\"k\", 5 ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add('k', Item = V), given n5")]
    [DataRow("KN/K245", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, "
        + "\"k\", \"x\" ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add('k', Item = V), given nStr")]
    [DataRow("KN/K246", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, "
        + "\"k\", Empty ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add('k', Item = V), given nEmpty")]
    [DataRow("KN/K247", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, "
        + "\"k\", Null ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add('k', Item = V), given nNull")]
    [DataRow("KN/K248", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, "
        + "\"k\", Nothing ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add('k', Item = V), given nNothing")]
    [DataRow("KN/K249", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, "
        + "\"k\", New Widget ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add('k', Item = V), given nWidget (project class)")]
    [DataRow("KN/K250", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, "
        + "\"k\", vd ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add('k', Item = V), given nOtherCom (Dictionary)")]
    [DataRow("KN/K251", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, "
        + "\"k\", rt ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add('k', Item = V), given nRight")]
    [DataRow("KN/K252", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; CallByName d, \"Add\", VbMethod, "
        + "\"k\", rv ;; Dim r1 As String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "CallByName, Scripting.Dictionary.Add('k', Item = V), given nVarRight")]
    [DataRow("KN/K253", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; d.Add \"k\", 5 ;; Dim r1 As String ;; "
        + "r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "late-bound, Scripting.Dictionary.Add('k', Item = V), given n5")]
    [DataRow("KN/K254", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; d.Add \"k\", \"x\" ;; Dim r1 As "
        + "String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "late-bound, Scripting.Dictionary.Add('k', Item = V), given nStr")]
    [DataRow("KN/K255", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; d.Add \"k\", Empty ;; Dim r1 As "
        + "String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "late-bound, Scripting.Dictionary.Add('k', Item = V), given nEmpty")]
    [DataRow("KN/K256", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; d.Add \"k\", Null ;; Dim r1 As String "
        + ";; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "late-bound, Scripting.Dictionary.Add('k', Item = V), given nNull")]
    [DataRow("KN/K257", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; d.Add \"k\", Nothing ;; Dim r1 As "
        + "String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "late-bound, Scripting.Dictionary.Add('k', Item = V), given nNothing")]
    [DataRow("KN/K258", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; d.Add \"k\", New Widget ;; Dim r1 As "
        + "String ;; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "late-bound, Scripting.Dictionary.Add('k', Item = V), given nWidget (project class)")]
    [DataRow("KN/K259", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; d.Add \"k\", vd ;; Dim r1 As String "
        + ";; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "late-bound, Scripting.Dictionary.Add('k', Item = V), given nOtherCom (Dictionary)")]
    [DataRow("KN/K260", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; d.Add \"k\", rt ;; Dim r1 As String "
        + ";; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "late-bound, Scripting.Dictionary.Add('k', Item = V), given nRight")]
    [DataRow("KN/K261", "Dim d As Object: Set d = CreateObject(\"Scripting.Dictionary\") ;; Dim rt As Object: Set rt = New Widget ;; Dim rv As "
        + "Variant: If IsObject(rt) Then Set rv = rt Else rv = rt ;; Dim vd As Object: Set vd = "
        + "CreateObject(\"Scripting.Dictionary\") ;; Trail = \"\" ;; On Error Resume Next ;; d.Add \"k\", rv ;; Dim r1 As String "
        + ";; r1 = Err.Number ;; Err.Clear ;; Probe = r1 & \"|count=\" & d.Count", "0|count=1",
        DisplayName = "late-bound, Scripting.Dictionary.Add('k', Item = V), given nVarRight")]
    [DataRow("P/P013", "Dim v As Variant: v = Array(5, 6) ;; Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"PA\", VbMethod, v ;; Probe "
        + "= Err.Number & \"|v=\" & Show(v) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|v=Integer=99|entered",
        DisplayName = "CallByName, PA(ParamArray a() As Variant), given Variant holding an array")]
    [DataRow("P/P014", "Dim v As Variant: v = Array(5, 6) ;; Trail = \"\" ;; On Error Resume Next ;; h.PA v ;; Probe = Err.Number & \"|v=\" & "
        + "Show(v) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|v=Integer=99|entered",
        DisplayName = "early-bound, PA(ParamArray a() As Variant), given Variant holding an array")]
    [DataRow("P/P015", "Dim v As Variant: v = Array(5, 6) ;; Trail = \"\" ;; On Error Resume Next ;; o.PA v ;; Probe = Err.Number & \"|v=\" & "
        + "Show(v) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|v=Integer=99|entered",
        DisplayName = "late-bound, PA(ParamArray a() As Variant), given Variant holding an array")]
    [DataRow("P/P028", "Dim a(1) As Long: a(0) = 5 ;; Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"PB\", VbMethod, a ;; Probe = "
        + "Err.Number & \"|a0=\" & a(0) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|a0=88|entered",
        DisplayName = "CallByName, PB(ParamArray a() As Variant), given fixed Long array")]
    [DataRow("P/P029", "Dim a(1) As Long: a(0) = 5 ;; Trail = \"\" ;; On Error Resume Next ;; h.PB a ;; Probe = Err.Number & \"|a0=\" & a(0) & "
        + "\"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|a0=88|entered",
        DisplayName = "early-bound, PB(ParamArray a() As Variant), given fixed Long array")]
    [DataRow("P/P030", "Dim a(1) As Long: a(0) = 5 ;; Trail = \"\" ;; On Error Resume Next ;; o.PB a ;; Probe = Err.Number & \"|a0=\" & a(0) & "
        + "\"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|a0=88|entered",
        DisplayName = "late-bound, PB(ParamArray a() As Variant), given fixed Long array")]
    [DataRow("P/P031", "Dim a() As Long: ReDim a(1): a(0) = 5 ;; Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"PB\", VbMethod, a ;; "
        + "Probe = Err.Number & \"|a0=\" & a(0) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|a0=88|entered",
        DisplayName = "CallByName, PB(ParamArray a() As Variant), given dynamic Long array")]
    [DataRow("P/P032", "Dim a() As Long: ReDim a(1): a(0) = 5 ;; Trail = \"\" ;; On Error Resume Next ;; h.PB a ;; Probe = Err.Number & \"|"
        + "a0=\" & a(0) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|a0=88|entered",
        DisplayName = "early-bound, PB(ParamArray a() As Variant), given dynamic Long array")]
    [DataRow("P/P033", "Dim a() As Long: ReDim a(1): a(0) = 5 ;; Trail = \"\" ;; On Error Resume Next ;; o.PB a ;; Probe = Err.Number & \"|"
        + "a0=\" & a(0) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|a0=88|entered",
        DisplayName = "late-bound, PB(ParamArray a() As Variant), given dynamic Long array")]
    [DataRow("P/P034", "Dim v As Variant: v = Array(5, 6) ;; Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"PB\", VbMethod, v ;; Probe "
        + "= Err.Number & \"|v=\" & Show(v) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|v=array(88)|entered",
        DisplayName = "CallByName, PB(ParamArray a() As Variant), given Variant holding an array")]
    [DataRow("P/P035", "Dim v As Variant: v = Array(5, 6) ;; Trail = \"\" ;; On Error Resume Next ;; h.PB v ;; Probe = Err.Number & \"|v=\" & "
        + "Show(v) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|v=array(88)|entered",
        DisplayName = "early-bound, PB(ParamArray a() As Variant), given Variant holding an array")]
    [DataRow("P/P036", "Dim v As Variant: v = Array(5, 6) ;; Trail = \"\" ;; On Error Resume Next ;; o.PB v ;; Probe = Err.Number & \"|v=\" & "
        + "Show(v) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|v=array(88)|entered",
        DisplayName = "late-bound, PB(ParamArray a() As Variant), given Variant holding an array")]
    [DataRow("P/P037", "Dim a(1) As Long: a(0) = 5 ;; Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"PB\", VbMethod, a(0) ;; Probe = "
        + "Err.Number & \"|a0=\" & a(0) & \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|a0=5|entered",
        DisplayName = "CallByName, PB(ParamArray a() As Variant), given array element")]
    [DataRow("P/P038", "Dim a(1) As Long: a(0) = 5 ;; Trail = \"\" ;; On Error Resume Next ;; h.PB a(0) ;; Probe = Err.Number & \"|a0=\" & a(0) "
        + "& \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|a0=5|entered",
        DisplayName = "early-bound, PB(ParamArray a() As Variant), given array element")]
    [DataRow("P/P039", "Dim a(1) As Long: a(0) = 5 ;; Trail = \"\" ;; On Error Resume Next ;; o.PB a(0) ;; Probe = Err.Number & \"|a0=\" & a(0) "
        + "& \"|\" & IIf(Trail = \"\", \"not entered\", \"entered\")", "0|a0=5|entered",
        DisplayName = "late-bound, PB(ParamArray a() As Variant), given array element")]
    [DataRow("full/C003", "Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"M\", VbMethod, Empty ;; Probe = Err.Number & \"|\" & IIf(Trail "
        + "= \"\", \"not entered\", \"entered\")", "0|entered", DisplayName = "CallByName, M, given eEmpty")]
    [DataRow("full/C031", "Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"R\", VbMethod, Empty ;; Probe = Err.Number & \"|\" & IIf(Trail "
        + "= \"\", \"not entered\", \"entered\")", "0|entered", DisplayName = "CallByName, R, given eEmpty")]
    [DataRow("full/C059", "Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"O\", VbMethod, Empty ;; Probe = Err.Number & \"|\" & IIf(Trail "
        + "= \"\", \"not entered\", \"entered\")", "0|entered", DisplayName = "CallByName, O, given eEmpty")]
    [DataRow("full/C087", "Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"RO\", VbMethod, Empty ;; Probe = Err.Number & \"|\" & IIf(Trail "
        + "= \"\", \"not entered\", \"entered\")", "0|entered", DisplayName = "CallByName, RO, given eEmpty")]
    [DataRow("full/C115", "Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"P\", VbMethod, Empty ;; Probe = Err.Number & \"|\" & IIf(Trail "
        + "= \"\", \"not entered\", \"entered\")", "0|entered", DisplayName = "CallByName, P, given eEmpty")]
    [DataRow("full/C143", "Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"S\", VbSet, Empty ;; Probe = Err.Number & \"|\" & IIf(Trail = "
        + "\"\", \"not entered\", \"entered\")", "0|entered", DisplayName = "CallByName, S:Set, given eEmpty")]
    [DataRow("full/C199", "Trail = \"\" ;; On Error Resume Next ;; CallByName h, \"L\", VbLet, Empty ;; Probe = Err.Number & \"|\" & IIf(Trail = "
        + "\"\", \"not entered\", \"entered\")", "0|entered", DisplayName = "CallByName, L:Let, given eEmpty")]
    public async Task CallByNameClassCheck_Rows(string id, string body, string expected) => await AssertRowAsync(CallByNameClassCheck, id, body, expected);

    // ====================================================================================================
    // paramarray-element-lock, s82-record-io, s85-record-gaps
    // ====================================================================================================

    // oracle\paramarray-element-lock\results-2026-12-11.md, row Lock, results 4 to 6 (1 to 3 are pinned by ReDimArrayLockTests.cs:102-112).
    // The module is the oracle's Program-Lock.bas with the three procedures the rows call; Main prints `r`, the text the callee collected.
    // Normalised: the grid's result ends with " ; "; RunAsync trims the line, so the expected text ends with " ;".
    private static readonly Template ParamArrayElementLock = new(Program: """
    Attribute VB_Name = "Program"
    Option Explicit
    Private a() As Long
    Private r As String
    Private Function UB() As String
        On Error Resume Next
        Dim u As Long
        u = UBound(a)
        If Err.Number <> 0 Then UB = "none" Else UB = CStr(u)
        Err.Clear
    End Function
    Private Sub Fill()
        ReDim a(1): a(0) = 7: a(1) = 8
    End Sub
    Private Sub SecondIn(ParamArray p() As Variant)
        On Error Resume Next
        Dim e As Long, before As String
        before = p(1)
        ReDim a(5): e = Err.Number: Err.Clear
        r = r & "paramarray second argument, redim a: err " & e & " ubound " & UB() & " p(1) before " & before & " ; "
    End Sub
    Private Sub ByRefControl(ByRef v As Variant)
        On Error Resume Next
        Dim e As Long
        ReDim a(5): e = Err.Number: Err.Clear
        r = r & "control byref variant, redim a: err " & e & " ubound " & UB() & " ; "
    End Sub
    Private Sub ExpressionControl(ParamArray p() As Variant)
        On Error Resume Next
        Dim e As Long
        ReDim a(5): e = Err.Number: Err.Clear
        r = r & "control expression, redim a: err " & e & " ubound " & UB() & " p(0) " & p(0) & " ; "
    End Sub
    Public Sub Main()
        r = ""
    {BODY}
        Debug.Print r
    End Sub
    """, Classes: []);

    [TestMethod]
    [TestCategory("MS-VBAL 5.4.3.3 ReDim Statement")]
    [DataRow("paramarray-element-lock/Lock.4", "Fill ;; SecondIn 1, a(1)", "paramarray second argument, redim a: err 0 ubound 5 p(1) before 8 ;",
        DisplayName = "an element given as the second argument of a ParamArray does not lock its array")]
    [DataRow("paramarray-element-lock/Lock.5", "Fill ;; ByRefControl a(0)", "control byref variant, redim a: err 10 ubound 1 ;",
        DisplayName = "a Long element given to a ByRef Variant parameter locks its array: ReDim is error 10")]
    [DataRow("paramarray-element-lock/Lock.6", "Fill ;; ExpressionControl (a(0))", "control expression, redim a: err 0 ubound 5 p(0) 7 ;",
        DisplayName = "an element in parentheses given to a ParamArray is a value: the array is not locked")]
    public async Task ParamArrayElementLock_Rows(string id, string body, string expected) => await AssertRowAsync(ParamArrayElementLock, id, body, expected);

    // oracle\s82-record-io\xl-grid.txt, groups DateMaxValid, DateNaN, DateInf: what reads a Date whose bytes an LSet made.
    // The module is the oracle's Program.bas (types TD, TT, TL and DateOps), changed as follows, so that the row is one line and does not depend on the
    // regional date format of the machine Excel ran on (its short date was yyyy-MM-dd):
    //   - each result is joined with "|" instead of being a line of its own;
    //   - "amp" and "cstr" give "ok" or "err N", not the text ("9999-12-31 23:59:59" in the grid);
    //   - "print" (Debug.Print Y.T) is left out: it would be a second line of output;
    //   - "put" is left out: it needs a file (it is RecordDataFormat.cs:420 by reading, the eight bytes as they are).
    // Everything else is the grid's text, "cdbl nan" and "cdbl inf" included (Excel's own text for those Doubles).
    internal const string S82DateOps = """
    Attribute VB_Name = "Program"
    Option Explicit
    Private Type TD
        D As Double
    End Type
    Private Type TT
        T As Date
    End Type
    Private Type TL
        Lo As Long
        Hi As Long
    End Type
    Private acc As String
    Private Sub Out(ByVal s As String)
        If Len(acc) > 0 Then acc = acc & "|"
        acc = acc & s
    End Sub
    Private Sub DateOps(ByRef Y As TT)
        Dim d2 As Date, v As Variant, s As String
        On Error Resume Next
        s = "at " & Y.T
        If Err.Number <> 0 Then Out "amp err " & Err.Number: Err.Clear Else Out "amp ok"
        s = CStr(Y.T)
        If Err.Number <> 0 Then Out "cstr err " & Err.Number: Err.Clear Else Out "cstr ok"
        Out "cdbl " & CDbl(Y.T)
        If Err.Number <> 0 Then Out "cdbl err " & Err.Number: Err.Clear
        d2 = Y.T
        If Err.Number <> 0 Then Out "copy err " & Err.Number: Err.Clear Else Out "copy " & CDbl(d2)
        If Err.Number <> 0 Then Out "copy read err " & Err.Number: Err.Clear
        v = Y.T
        If Err.Number <> 0 Then Out "variant err " & Err.Number: Err.Clear Else Out "vt " & VarType(v)
        Out "year " & Year(Y.T)
        If Err.Number <> 0 Then Out "year err " & Err.Number: Err.Clear
        Out "fmt " & Format$(Y.T, "yyyy-mm-dd")
        If Err.Number <> 0 Then Out "fmt err " & Err.Number: Err.Clear
        Out "isdate " & IsDate(Y.T)
        If Err.Number <> 0 Then Out "isdate err " & Err.Number: Err.Clear
        Out "plus " & CDbl(Y.T + 1)
        If Err.Number <> 0 Then Out "plus err " & Err.Number: Err.Clear
        Out "cmp " & (Y.T > #1/1/2000#)
        If Err.Number <> 0 Then Out "cmp err " & Err.Number: Err.Clear
        Out "typename " & TypeName(Y.T)
        If Err.Number <> 0 Then Out "typename err " & Err.Number: Err.Clear
    End Sub

    """;

    private static readonly Template S82UnrepresentableDate = new(Program: S82DateOps + """
    Public Sub Main()
        Dim X As TD, L As TL, Y As TT
    {BODY}
        DateOps Y
        Debug.Print acc
    End Sub
    """, Classes: []);

    [TestMethod]
    [TestCategory("MS-VBAL 2.1 Data Values")]
    [DataRow("s82-record-io/DateMaxValid", "X.D = 2958465.99998843 ;; LSet Y = X",
        "amp ok|cstr ok|cdbl 2958465.99998843|copy 2958465.99998843|vt 7|year 9999|fmt 9999-12-31|isdate True|plus err 6|cmp " + "True|typename Date",
        DisplayName = "the last second of December 31, 9999 is a day, and a day more is an overflow")]
    // By reading, RDCore raises error 5 where this row has "amp ok", "cstr ok", "year 0" and "fmt 0000-01-01" (ValueConversions.Date.cs:31-35,
    // ValueConversions.Text.cs:44-45, StdDateTime.cs:598-599, FormatExpression.cs:200-201): those four items are a reported difference, not an unknown.
    [DataRow("s82-record-io/DateNaN", "L.Hi = &H7FF80000 ;; LSet Y = L",
        "amp ok|cstr ok|cdbl nan|copy nan|vt 7|year 0|fmt 0000-01-01|isdate True|plus err 6|cmp err 6|typename Date",
        DisplayName = "a Date whose bytes are a NaN: read as text with no error, compared and added to with error 6")]
    [DataRow("s82-record-io/DateInf", "L.Hi = &H7FF00000 ;; LSet Y = L",
        "amp err 5|cstr err 5|cdbl inf|copy inf|vt 7|year err 5|fmt err 5|isdate True|plus err 6|cmp True|typename Date",
        DisplayName = "a Date whose bytes are an infinity: error 5 where it is read as a day")]
    public async Task S82UnrepresentableDate_Rows(string id, string body, string expected)
        => await AssertRowAsync(S82UnrepresentableDate, id, body, expected);

    // oracle\s85-record-gaps\xl-grid.txt and xl-grid-r2.txt, group UnlockedRecordArrayLet (the same row in both grids).
    // The module is the oracle's Program.bas declarations; the body prints the grid's line itself.
    private static readonly Template S85RecordGaps = new(Program: """
    Attribute VB_Name = "Program"
    Option Explicit
    Private Type TX
        X As Long
    End Type
    Private Q() As TX
    Private O() As TX
    Public Sub Main()
    {BODY}
    End Sub
    """, Classes: []);

    [TestMethod]
    [TestCategory("MS-VBAL 5.4.3.8 Let Statement")]
    [DataRow("s85-record-gaps/UnlockedRecordArrayLet",
        "ReDim Q(1 To 2): ReDim O(1 To 3) ;; Q(1).X = 1: O(1).X = 9 ;; Q = O ;; Debug.Print \"main \" & Q(1).X & \" \" & " + "UBound(Q)", "main 9 3",
        DisplayName = "an array of records no parameter holds is let another, with its bounds")]
    public async Task S85RecordGaps_Rows(string id, string body, string expected) => await AssertRowAsync(S85RecordGaps, id, body, expected);

    // ====================================================================================================
    // s92-decimal-to-double, s16, small-values, s43
    // ====================================================================================================

    // The "can't tell without a run" rows of s92-decimal-to-double, s16, small-values and s43 (grids f, g, m, r, v).
    // Every expected line is Excel's (16.0 build 20625, 64-bit), copied from the grid by script. Normalisation: the grids of s16, small-values and s43 show
    // "run: a|b|" (the probe's P appends "|" to each value): the expected line is that text without "run: " (and without small-values' " (0.0 s)").
    // s92's grid shows one "ID v1 v2 ..." line per row of one big Probe: each row is its own body here, P of each value, so the expected is "v1|v2|...|"
    // (D, L, C, S rows) or the E row's one expression, "text|".
    // {BODY}: the row's body, split on " ;; ", each line indented. No {DECLARATIONS} is needed by these rows.
    // s72 (Erl) has no row here: all 16 agree by reading or are covered - but only with the environment
    // profile => profile with { ErlLineNumbering = VBErlLineNumbering.LineLabel, ErlAfterErrClear = VBErlAfterErrClear.Kept }, as
    // ErlAfterErrClearTests sets it.
    // The s43 probe's own Bits function was not kept in the oracle folder (s43.ps1 was rewritten since): Bits below is s92's H8, the same 16 hex digits.

    private static readonly Template S92DecimalToDouble = new(Program: """
        Attribute VB_Name = "Program"
        Option Explicit
        Private Type TD
            v As Double
        End Type
        Private Type TL
            v As LongLong
        End Type
        Private Type TS
            v As Single
        End Type
        Private Type TI
            v As Long
        End Type
        Private acc As String
        Private Sub P(ByVal x As Variant)
            acc = acc & CStr(x) & "|"
        End Sub
        Private Function H8(ByVal d As Double) As String
            Dim a As TD, b As TL
            a.v = d
            LSet b = a
            H8 = Right$("0000000000000000" & Hex$(b.v), 16)
        End Function
        Private Function H4(ByVal s As Single) As String
            Dim a As TS, b As TI
            a.v = s
            LSet b = a
            H4 = Right$("00000000" & Hex$(b.v), 8)
        End Function
        Private Function D8(ByVal h As String) As Double
            Dim a As TD, b As TL
            b.v = CLngLng("&H" & h)
            LSet a = b
            D8 = a.v
        End Function
        Public Sub Main()
            Dim x As Double, f As Single, v As Variant
            On Error Resume Next
        {BODY}
            Debug.Print acc
        End Sub

        """);

    // Excel: oracle\s92-decimal-to-double\grid.txt. FixedPointToFloatingPointTests pins D01, D03, D06, D10, S01, S05, S07, C01, C03 and the E rows not here;
    // the arithmetic itself is the SDK's (VBDecimalType.ToDouble, ToSingle; VBCurrencyType.ToDouble, ToSingle), which the reader did not open.
    [TestMethod]
    [DataRow("s92-decimal-to-double/D02", "x = CDec(\"0.000151429933884624494205780\") ;; v = CDec(\"0.000151429933884624494205780\") ;; P "
        + "H8(CDbl(CDec(\"0.000151429933884624494205780\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)",
        "3F23D9253A32F114|3F23D9253A32F114|3F23D9253A32F114|Decimal|", DisplayName = "a Decimal made a Double: 0.000151429933884624494205780")]
    [DataRow("s92-decimal-to-double/D04", "x = CDec(\"0.00002589723100652162911\") ;; v = CDec(\"0.00002589723100652162911\") ;; P "
        + "H8(CDbl(CDec(\"0.00002589723100652162911\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)",
        "3EFB27BC29E6E603|3EFB27BC29E6E603|3EFB27BC29E6E603|Decimal|", DisplayName = "a Decimal made a Double: 0.00002589723100652162911")]
    [DataRow("s92-decimal-to-double/D05", "x = CDec(\"8.4301759287599060567112\") ;; v = CDec(\"8.4301759287599060567112\") ;; P "
        + "H8(CDbl(CDec(\"8.4301759287599060567112\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)",
        "4020DC4004F319B6|4020DC4004F319B6|4020DC4004F319B6|Decimal|", DisplayName = "a Decimal made a Double: 8.4301759287599060567112")]
    [DataRow("s92-decimal-to-double/D07", "x = CDec(\"13.95534734926221211527227\") ;; v = CDec(\"13.95534734926221211527227\") ;; P "
        + "H8(CDbl(CDec(\"13.95534734926221211527227\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)",
        "402BE92349AACD91|402BE92349AACD91|402BE92349AACD91|Decimal|", DisplayName = "a Decimal made a Double: 13.95534734926221211527227")]
    [DataRow("s92-decimal-to-double/D08", "x = CDec(\"49594124253617810.4183273\") ;; v = CDec(\"49594124253617810.4183273\") ;; P "
        + "H8(CDbl(CDec(\"49594124253617810.4183273\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)",
        "43660632FBE2ABD3|43660632FBE2ABD3|43660632FBE2ABD3|Decimal|", DisplayName = "a Decimal made a Double: 49594124253617810.4183273")]
    [DataRow("s92-decimal-to-double/D09", "x = CDec(\"0.00713636791795131845878286\") ;; v = CDec(\"0.00713636791795131845878286\") ;; P "
        + "H8(CDbl(CDec(\"0.00713636791795131845878286\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)",
        "3F7D3B062D1E0051|3F7D3B062D1E0051|3F7D3B062D1E0051|Decimal|", DisplayName = "a Decimal made a Double: 0.00713636791795131845878286")]
    [DataRow("s92-decimal-to-double/D11", "x = CDec(\"0.00095148689214839527120584\") ;; v = CDec(\"0.00095148689214839527120584\") ;; P "
        + "H8(CDbl(CDec(\"0.00095148689214839527120584\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)",
        "3F4F2DA68ACBFB64|3F4F2DA68ACBFB64|3F4F2DA68ACBFB64|Decimal|", DisplayName = "a Decimal made a Double: 0.00095148689214839527120584")]
    [DataRow("s92-decimal-to-double/D12", "x = CDec(\"0.349548356288253327503803\") ;; v = CDec(\"0.349548356288253327503803\") ;; P "
        + "H8(CDbl(CDec(\"0.349548356288253327503803\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)",
        "3FD65F0011A83B0D|3FD65F0011A83B0D|3FD65F0011A83B0D|Decimal|", DisplayName = "a Decimal made a Double: 0.349548356288253327503803")]
    [DataRow("s92-decimal-to-double/S02", "f = CDec(\"1.000000059604644775390624\") ;; P H4(CSng(CDec(\"1.000000059604644775390624\"))) ;; P H4(f)",
        "3F800000|3F800000|", DisplayName = "a Decimal made a Single: 1.000000059604644775390624")]
    [DataRow("s92-decimal-to-double/S03", "f = CDec(\"1.000000178813934326171874\") ;; P H4(CSng(CDec(\"1.000000178813934326171874\"))) ;; P H4(f)",
        "3F800002|3F800002|", DisplayName = "a Decimal made a Single: 1.000000178813934326171874")]
    [DataRow("s92-decimal-to-double/S04", "f = CDec(\"1.000000178813934326171876\") ;; P H4(CSng(CDec(\"1.000000178813934326171876\"))) ;; P H4(f)",
        "3F800002|3F800002|", DisplayName = "a Decimal made a Single: 1.000000178813934326171876")]
    [DataRow("s92-decimal-to-double/S06", "f = CDec(\"16777218.9999999999999999999\") ;; P H4(CSng(CDec(\"16777218.9999999999999999999\"))) ;; P H4(f)",
        "4B800002|4B800002|", DisplayName = "a Decimal made a Single: 16777218.9999999999999999999")]
    [DataRow("s92-decimal-to-double/C02",
        "x = CCur(\"474349068582334.0163\") ;; v = CCur(\"474349068582334.0163\") ;; P H8(CDbl(CCur(\"474349068582334.0163\"))) "
        + ";; P H8(x) ;; P H8(v) ;; P TypeName(v)", "42FAF6AFFBB7DBE0|42FAF6AFFBB7DBE0|42FAF6AFFBB7DBE0|Currency|",
        DisplayName = "a Currency made a Double: 474349068582334.0163")]
    [DataRow("s92-decimal-to-double/C04",
        "x = CCur(\"451745006929646.274\") ;; v = CCur(\"451745006929646.274\") ;; P H8(CDbl(CCur(\"451745006929646.274\"))) ;; "
        + "P H8(x) ;; P H8(v) ;; P TypeName(v)", "42F9ADC14AAC6EE4|42F9ADC14AAC6EE4|42F9ADC14AAC6EE4|Currency|",
        DisplayName = "a Currency made a Double: 451745006929646.274")]
    [DataRow("s92-decimal-to-double/C05",
        "x = CCur(\"92350004808661.5097\") ;; v = CCur(\"92350004808661.5097\") ;; P H8(CDbl(CCur(\"92350004808661.5097\"))) ;; "
        + "P H8(x) ;; P H8(v) ;; P TypeName(v)", "42D4FF7A4ED2F561|42D4FF7A4ED2F561|42D4FF7A4ED2F561|Currency|",
        DisplayName = "a Currency made a Double: 92350004808661.5097")]
    [DataRow("s92-decimal-to-double/C06",
        "x = CCur(\"97430104267771.7294\") ;; v = CCur(\"97430104267771.7294\") ;; P H8(CDbl(CCur(\"97430104267771.7294\"))) ;; "
        + "P H8(x) ;; P H8(v) ;; P TypeName(v)", "42D6272DB056FEEF|42D6272DB056FEEF|42D6272DB056FEEF|Currency|",
        DisplayName = "a Currency made a Double: 97430104267771.7294")]
    [DataRow("s92-decimal-to-double/E04", "P (H8(Sqr(CDec(\"0.000708160857053799161669089\"))) & \" \" & H8(Sqr(D8(\"3F47347BDC554EE4\"))) & \" \" & "
        + "H8(Sqr(D8(\"3F47347BDC554EE3\"))))", "3F9B3FFD91CF56AF 3F9B3FFD91CF56AF 3F9B3FFD91CF56AF|", DisplayName = "Sqr of a Decimal is Sqr of its Double")]
    [DataRow("s92-decimal-to-double/E06", "P (CStr(CDec(\"0.000708160857053799161669089\") - D8(\"3F47347BDC554EE4\")) & \" \" & TypeName(CDec(1) - 1#))",
        "0.000000000000000000161669089 Decimal|", DisplayName = "a Decimal less a Double is a Decimal, the Double read to 15 digits")]
    [DataRow("s92-decimal-to-double/E07", "P (H4(CSng(CCur(\"75299393168858.7426\"))) & \" \" & H4(CSng(CCur(\"92350004808661.5097\"))) & \" \" & "
        + "H4(CSng(CCur(\"0.0001\"))))", "5688F803 56A7FBD2 38D1B717|", DisplayName = "a Currency made a Single, three values")]
    [DataRow("s92-decimal-to-double/E08", "P (H8(CDbl(CCur(\"0.0001\"))) & \" \" & H8(CDbl(CCur(\"-922337203685477.5808\"))) & \" \" & "
        + "H8(CDbl(CCur(\"922337203685477.5807\"))))", "3F1A36E2EB1C432D C30A36E2EB1C432D 430A36E2EB1C432D|",
        DisplayName = "a Currency made a Double: the smallest, the least and the greatest")]
    [DataRow("s92-decimal-to-double/L01",
        "x = CDec(\"12344876406387946869\") ;; v = CDec(\"12344876406387946869\") ;; P H8(CDbl(CDec(\"12344876406387946869\"))) "
        + ";; P H8(x) ;; P H8(v) ;; P TypeName(v)", "43E56A39F5F0DB56|43E56A39F5F0DB56|43E56A39F5F0DB56|Decimal|",
        DisplayName = "a Decimal whose low 64 bits have the top bit set, made a Double: 12344876406387946869")]
    [DataRow("s92-decimal-to-double/L02", "x = CDec(\"12833707318608192.874\") ;; v = CDec(\"12833707318608192.874\") ;; P "
        + "H8(CDbl(CDec(\"12833707318608192.874\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)", "4346CC182AF040A0|4346CC182AF040A0|4346CC182AF040A0|Decimal|",
        DisplayName = "a Decimal whose low 64 bits have the top bit set, made a Double: 12833707318608192.874")]
    [DataRow("s92-decimal-to-double/L03", "x = CDec(\"1143404557.3905806672\") ;; v = CDec(\"1143404557.3905806672\") ;; P "
        + "H8(CDbl(CDec(\"1143404557.3905806672\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)", "41D109BE0358FF45|41D109BE0358FF45|41D109BE0358FF45|Decimal|",
        DisplayName = "a Decimal whose low 64 bits have the top bit set, made a Double: 1143404557.3905806672")]
    [DataRow("s92-decimal-to-double/L04", "x = CDec(\"107141267.298703713533\") ;; v = CDec(\"107141267.298703713533\") ;; P "
        + "H8(CDbl(CDec(\"107141267.298703713533\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)", "41998B624D31DF62|41998B624D31DF62|41998B624D31DF62|Decimal|",
        DisplayName = "a Decimal whose low 64 bits have the top bit set, made a Double: 107141267.298703713533")]
    [DataRow("s92-decimal-to-double/L06", "x = CDec(\"0.0000000012391952850093053136\") ;; v = CDec(\"0.0000000012391952850093053136\") ;; P "
        + "H8(CDbl(CDec(\"0.0000000012391952850093053136\"))) ;; P H8(x) ;; P H8(v) ;; P TypeName(v)",
        "3E154A09DB1FA829|3E154A09DB1FA829|3E154A09DB1FA829|Decimal|",
        DisplayName = "a Decimal whose low 64 bits have the top bit set, made a Double: 0.0000000012391952850093053136")]
    public async Task S92DecimalToDouble_Rows(string id, string body, string expected) => await AssertRowAsync(S92DecimalToDouble, id, body, expected);

    private static readonly Template PrintedValues = new(Program: """
        Attribute VB_Name = "Program"
        Private acc As String
        Private Sub P(ByVal x As Variant)
            acc = acc & CStr(x) & "|"
        End Sub
        Public Sub Main()
            On Error Resume Next
        {BODY}
            Debug.Print acc
        End Sub

        """);

    // Excel: oracle\s16\grid.txt (H01-H04 and H06 are pinned by FloatingPointOverflowTests).
    [TestMethod]
    [DataRow("s16/grid/H05", "Dim d As Double ;; d = 1E+308 ;; d = d * 10 ;; Err.Clear ;; P Sgn(d) ;; P Abs(-d) ;; P Err.Number", "1|inf|0|",
        DisplayName = "the sign and the magnitude of a Double infinity")]
    public async Task S16_Rows(string id, string body, string expected) => await AssertRowAsync(PrintedValues, id, body, expected);

    // Excel: oracle\small-values\grid.txt, row S06b; the runner's "LK <expr>" is written "P <expr>" (no value of the row is an error).
    [TestMethod]
    [DataRow("small-values/S06b", "P TypeName(KeyCodeConstants.vbKeyA) ;; P TypeName(vbKeyA) ;; P TypeName(vbKeyReturn) ;; P TypeName(vbCrLf) ;; P "
        + "TypeName(vbBinaryCompare) ;; P TypeName(vbYes) ;; P TypeName(vbTrue) ;; P TypeName(vbObjectError) ;; P "
        + "TypeName(vbArray) ;; P TypeName(vbKeyF1) ;; P TypeName(vbKeyLButton) ;; P TypeName(vbKeyNumpad0) ;; P TypeName(vbKeyZ) "
        + ";; P TypeName(vbKeyTab)", "Integer|Integer|Integer|String|Long|Long|Long|Long|Long|Integer|Integer|Integer|Integer|Integer|",
        DisplayName = "the types of the library's constants: a key code is an Integer, the others a Long or a String")]
    public async Task SmallValues_Rows(string id, string body, string expected) => await AssertRowAsync(PrintedValues, id, body, expected);

    private static readonly Template S43 = new(Program: """
        Attribute VB_Name = "Program"
        Option Explicit
        Private Type TD
            v As Double
        End Type
        Private Type TL
            v As LongLong
        End Type
        Private acc As String
        Private Sub P(ByVal x As Variant)
            acc = acc & CStr(x) & "|"
        End Sub
        Private Function Bits(ByVal d As Double) As String
            Dim a As TD, b As TL
            a.v = d
            LSet b = a
            Bits = Right$("0000000000000000" & Hex$(b.v), 16)
        End Function
        Public Sub Main()
            On Error Resume Next
        {BODY}
            Debug.Print acc
        End Sub

        """);

    // Excel: oracle\s43\grid-f.txt and grid-g.txt: the financial functions on fixed arguments, as the bits of the Double each returns. A call in
    // error prints
    // nothing in grid-f (F06 has five values of eight, F07 six); grid-g prints each call's error number.
    [TestMethod]
    [DataRow("s43/grid-f/F01", "P Bits(PV(0.1, 12, -100, 100)) ;; P Bits(PV(0.05, 10, -200)) ;; P Bits(PV(0.08 / 12, 360, -1500, 0, 1)) ;; P "
        + "Bits(PV(0.003, 48, 250, -5000)) ;; P Bits(PV(0.1, 12, -100, 100, 1)) ;; P Bits(PV(1.5, 7, -10)) ;; P Bits(PV(0.0001, "
        + "1000, -1)) ;; P Bits(PV(0.07, 30, 0, 100000))",
        "40844C0C7E6DBF46|40982163504157BB|41091EE09BF07C5C|C0BAAE17A1745785|40866D24E7035C4D|401A9F7B5AEA3162|408DBCA5077ABEB7|" + "C0C9A85B197DFE26|",
        DisplayName = "PV, eight calls, to the last bit")]
    [DataRow("s43/grid-f/F02", "P Bits(FV(0.1, 12, -100, 100)) ;; P Bits(FV(0.05, 10, -200)) ;; P Bits(FV(0.08 / 12, 360, -1500, 0, 1)) ;; P "
        + "Bits(FV(0.003, 48, 250, -5000)) ;; P Bits(FV(0.1, 12, -100, 100, 1)) ;; P Bits(FV(1.5, 7, -10)) ;; P Bits(FV(0.0001, "
        + "1000, -1)) ;; P Bits(FV(0.07, 30, 0, 100000))",
        "409C8257978C6645|40A3A728321579EA|41412B65623CD69A|C0BBC916C5E932EB|409FD9B6A8631C4E|40AFBCB000000000|40906E9D9EC9294D|" + "C1273B13022F2E0F|",
        DisplayName = "FV, eight calls, to the last bit")]
    [DataRow("s43/grid-f/F03", "P Bits(Pmt(0.1, 12, 1000)) ;; P Bits(Pmt(0.05, 10, 2000, -500)) ;; P Bits(Pmt(0.08 / 12, 360, 300000)) ;; P "
        + "Bits(Pmt(0.003, 48, -5000, 0, 1)) ;; P Bits(Pmt(0.1, 12, 1000, 0, 1)) ;; P Bits(Pmt(1.5, 7, 10)) ;; P Bits(Pmt(0.0001, "
        + "1000, 1)) ;; P Bits(Pmt(0.07, 30, 0, 100000))",
        "C062586D13CA08DA|C06B68383798D0CB|C0A1329662AEBBD3|405BEAB865FCD5CB|C060AD7A6F14C23B|C02E0C9A8304992C|BF5137B93143CB2B|" + "C0908A8FB833A0D3|",
        DisplayName = "Pmt, eight calls, to the last bit")]
    [DataRow("s43/grid-f/F04", "P Bits(PPmt(0.1, 1, 12, -1000)) ;; P Bits(PPmt(0.05, 3, 10, 2000, -500)) ;; P Bits(PPmt(0.08 / 12, 100, 360, 300000)) "
        + ";; P Bits(PPmt(0.003, 48, 48, -5000, 0, 1)) ;; P Bits(PPmt(0.1, 2, 12, 1000, 0, 1)) ;; P Bits(PPmt(1.5, 5, 7, 10)) ;; P "
        + "Bits(PPmt(0.0001, 500, 1000, 1)) ;; P Bits(PPmt(0.07, 1, 30, 0, 100000))",
        "404761B44F282368|C0606F61D1C68F27|C07849C055C7BC08|405BD558224CFCFA|C04761B44F28236A|BFEEC539DE39F460|BF506058F24C70F1|" + "C0908A8FB833A0D3|",
        DisplayName = "PPmt, eight calls, to the last bit")]
    [DataRow("s43/grid-f/F05", "P Bits(IPmt(0.1, 1, 12, -1000)) ;; P Bits(IPmt(0.05, 3, 10, 2000, -500)) ;; P Bits(IPmt(0.08 / 12, 100, 360, 300000)) "
        + ";; P Bits(IPmt(0.003, 48, 48, -5000, 0, 1)) ;; P Bits(IPmt(0.1, 2, 12, 1000, 0, 1)) ;; P Bits(IPmt(1.5, 5, 7, 10)) ;; P "
        + "Bits(IPmt(0.0001, 500, 1000, 1)) ;; P Bits(IPmt(0.07, 1, 30, 0, 100000))",
        "4059000000000000|C055F1ACCBA48348|C09C52BCAFEB88A4|3FD56043AFD8D0CF|C055AA1AB69572C1|C02C2046E520F9E6|BF0AEC07DEEB4737|" + "0000000000000000|",
        DisplayName = "IPmt, eight calls, to the last bit")]
    [DataRow("s43/grid-f/F06", "P Bits(NPer(0.1, -100, 1000)) ;; P Bits(NPer(0.05, -200, 1000, -500)) ;; P Bits(NPer(0.08 / 12, -2000, 300000)) ;; P "
        + "Bits(NPer(0.003, 250, -5000, 0, 1)) ;; P Bits(NPer(0.1, -100, 1000, 0, 1)) ;; P Bits(NPer(1.5, -10, 10)) ;; P "
        + "Bits(NPer(0.0001, -1, 500)) ;; P Bits(NPer(0.07, -1000, 0, 100000))",
        "400946941F4ACA20|403497A2D961B60E|403928AAE9C5E2D0|408007AB3148AE45|403EBBFB6A7CADD7|",
        DisplayName = "NPer, eight calls, the ones in error print nothing")]
    [DataRow("s43/grid-f/F07", "P Bits(Rate(12, -100, 1000)) ;; P Bits(Rate(12, -100, 1000, , , 0.1)) ;; P Bits(Rate(360, -1500, 200000)) ;; P "
        + "Bits(Rate(48, 250, -5000, 0, 1)) ;; P Bits(Rate(10, -200, 1000, 500)) ;; P Bits(Rate(7, -10, 10)) ;; P Bits(Rate(1000, "
        + "-1, 500)) ;; P Bits(Rate(30, -1000, 0, 100000))",
        "3F9DEE162ADA59CE|3F9DEE162ADA59CE|3F7C19364207D673|3FA7BF80F0387E31|3FBC4B4BE6B33302|3FB2BA6D0C8AF493|",
        DisplayName = "Rate, eight calls, the ones in error print nothing")]
    [DataRow("s43/grid-f/F08", "P Bits(DDB(10000, 1000, 5, 1)) ;; P Bits(DDB(10000, 1000, 5, 3)) ;; P Bits(DDB(2400, 300, 10, 2, 1.5)) ;; P "
        + "Bits(SYD(10000, 1000, 5, 3)) ;; P Bits(SYD(30000, 7500, 10, 7)) ;; P Bits(SLN(30000, 7500, 10)) ;; P Bits(SLN(10000, "
        + "1000, 7)) ;; P Bits(DDB(1000000, 100, 7.5, 4))",
        "40AF400000000000|4096800000000000|4073200000000000|409C200000000000|409991745D1745D1|40A1940000000000|409416DB6DB6DB6E|" + "40F9ACD6E9E06521|",
        DisplayName = "DDB, SYD and SLN, to the last bit")]
    [DataRow("s43/grid-f/F09", "Dim v(4) As Double, w(5) As Double ;; v(0) = -10000 ;; v(1) = 3000 ;; v(2) = 4200 ;; v(3) = 6800 ;; v(4) = 100 ;; w(0) "
        + "= -70000 ;; w(1) = 12000 ;; w(2) = 15000 ;; w(3) = 18000 ;; w(4) = 21000 ;; w(5) = 26000 ;; P Bits(NPV(0.1, v)) ;; P "
        + "Bits(NPV(0.035, w)) ;; P Bits(IRR(v)) ;; P Bits(IRR(w)) ;; P Bits(IRR(w, 0.2)) ;; P Bits(MIRR(v, 0.1, 0.12)) ;; P " + "Bits(MIRR(w, 0.1, 0.12))",
        "40938A2465D07CF3|40C6B06A82557CF7|3FC549A80A2BA8E2|3FB62D72209FBD4D|3FB62D7220A36BAF|3FC29594323A1D80|3FB94260ED237990|",
        DisplayName = "NPV, IRR and MIRR of two series, to the last bit")]
    [DataRow("s43/grid-g/GNPer", "Dim r As Double ;; r = -1 ;; r = NPer(0.1, -100, 1000) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "NPer(0.05, -200, 1000, -500) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.08 / 12, -2000, "
        + "300000) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.003, 250, -5000, 0, 1) ;; P Err.Number & "
        + "\":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.1, -100, 1000, 0, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = NPer(1.5, -10, 10) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "NPer(0.0001, -1, 500) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.07, -1000, 0, 100000) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear",
        "5:BFF0000000000000|0:400946941F4ACA20|5:BFF0000000000000|0:403497A2D961B60E|0:403928AAE9C5E2D0|5:BFF0000000000000|"
        + "0:408007AB3148AE45|0:403EBBFB6A7CADD7|", DisplayName = "NPer, eight calls, each with its error number")]
    [DataRow("s43/grid-g/GRate", "Dim r As Double ;; r = -1 ;; r = Rate(12, -100, 1000) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "Rate(12, -100, 1000, , , 0.1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(360, -1500, 200000) "
        + ";; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(48, 250, -5000, 0, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(10, -200, 1000, 500) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = "
        + "-1 ;; r = Rate(7, -10, 10) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(1000, -1, 500) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(30, -1000, 0, 100000) ;; P Err.Number & \":\" & Bits(r) " + ";; Err.Clear",
        "0:3F9DEE162ADA59CE|0:3F9DEE162ADA59CE|0:3F7C19364207D673|0:3FA7BF80F0387E31|0:3FBC4B4BE6B33302|5:BFF0000000000000|"
        + "5:BFF0000000000000|0:3FB2BA6D0C8AF493|", DisplayName = "Rate, eight calls, each with its error number")]
    public async Task S43FinancialFixedArguments_Rows(string id, string body, string expected) => await AssertRowAsync(S43, id, body, expected);

    // Excel: oracle\s43\grid-m.txt. M01 (Sin) and M02 (Cos) are not here: Sin(2.5) and Cos(1) are the known last-bit gap ([Ignore]d in
    // FinancialParityTests).
    // M03 has Tan(1) and Tan(2.5), which are quotients of those two: it is expected to fail on them for the same cause.
    [TestMethod]
    [DataRow("s43/grid-m/M03", "P Bits(Tan(0.1)) ;; P Bits(Tan(0.5)) ;; P Bits(Tan(1)) ;; P Bits(Tan(1.5)) ;; P Bits(Tan(2)) ;; P Bits(Tan(3)) ;; P "
        + "Bits(Tan(5)) ;; P Bits(Tan(10)) ;; P Bits(Tan(100)) ;; P Bits(Tan(12345.678)) ;; P Bits(Tan(1000000)) ;; P "
        + "Bits(Tan(10000000000)) ;; P Bits(Tan(-0.7)) ;; P Bits(Tan(0.00001)) ;; P Bits(Tan(0.785398163397448)) ;; P "
        + "Bits(Tan(3.14159265358979)) ;; P Bits(Tan(1E+15)) ;; P Bits(Tan(0.3)) ;; P Bits(Tan(2.5)) ;; P Bits(Tan(7))",
        "3FB9AF8877430B7F|3FE17B4F5BF3474A|3FF8EB245CBEE3A7|402C33ED50B88778|C0017AF62E0950F8|BFC23EF71254B86F|C00B0B4B739BBB07|"
        + "3FE4BF5F34BE3782|BFE2CA74D62B5D38|BFEFBA5836323A4D|BFD7E9768AB734C0|BFE1DE000F443F50|BFEAF406C2FC78AD|3EE4F8B588E6698E|"
        + "3FEFFFFFFFFFFFF9|BCED1A62633145C0|BFFAC23600A95BE5|3FD3CC2A44E29997|BFE7E79B4E00BB15|3FEBE2E6E13EEA79|",
        DisplayName = "Tan of twenty angles, to the last bit")]
    [DataRow("s43/grid-m/M04", "P Bits(Atn(0.1)) ;; P Bits(Atn(0.5)) ;; P Bits(Atn(1)) ;; P Bits(Atn(1.5)) ;; P Bits(Atn(2)) ;; P Bits(Atn(3)) ;; P "
        + "Bits(Atn(5)) ;; P Bits(Atn(10)) ;; P Bits(Atn(100)) ;; P Bits(Atn(12345.678)) ;; P Bits(Atn(1000000)) ;; P "
        + "Bits(Atn(10000000000)) ;; P Bits(Atn(-0.7)) ;; P Bits(Atn(0.00001)) ;; P Bits(Atn(0.785398163397448)) ;; P "
        + "Bits(Atn(3.14159265358979)) ;; P Bits(Atn(1E+15)) ;; P Bits(Atn(0.3)) ;; P Bits(Atn(2.5)) ;; P Bits(Atn(7))",
        "3FB983E282E2CC4D|3FDDAC670561BB4F|3FE921FB54442D18|3FEF730BD281F69B|3FF1B6E192EBBE44|3FF3FC176B7A8560|3FF5F97315254857|"
        + "3FF789BD2C160054|3FF8F905EB2DEF22|3FF921A664FE1DC4|3FF921FA47D4B30D|3FF921FB543D4DE0|BFE38B112D7BD4AD|3EE4F8B588E06854|"
        + "3FE54E04C05D069E|3FF433B8A322DDD1|3FF921FB54442D14|3FD2A73A661EAF06|3FF30B6D796A4DA8|3FF6DCC57BB565FD|",
        DisplayName = "Atn of twenty numbers, to the last bit")]
    [DataRow("s43/grid-m/M05", "P Bits(Exp(0.1)) ;; P Bits(Exp(0.5)) ;; P Bits(Exp(1)) ;; P Bits(Exp(1.5)) ;; P Bits(Exp(2)) ;; P Bits(Exp(3)) ;; P "
        + "Bits(Exp(5)) ;; P Bits(Exp(10)) ;; P Bits(Exp(100)) ;; P Bits(Exp(-1)) ;; P Bits(Exp(-10)) ;; P Bits(Exp(0.001)) ;; P "
        + "Bits(Exp(20)) ;; P Bits(Exp(50)) ;; P Bits(Exp(700)) ;; P Bits(Exp(-700)) ;; P Bits(Exp(0.3)) ;; P Bits(Exp(2.5)) ;; P "
        + "Bits(Exp(7)) ;; P Bits(Exp(-0.5))",
        "3FF1AEC7B35A00D4|3FFA61298E1E069C|4005BF0A8B145769|4011ED3FE64FC541|401D8E64B8D4DDAE|403415E5BF6FB106|40628D389970338F|"
        + "40D5829DCF950560|48F3494A9B171BF5|3FD78B56362CEF38|3F07CD79B5647C9B|3FF0041919B7EE34|41BCEB088B68E804|44719103E4080B45|"
        + "7F0D945DF4F8EC8E|00D14F2B0FB9307F|3FF599058C8C1A96|40285D6FD931E0BB|409122885AAEDDAA|3FE368B2FC6F960A|",
        DisplayName = "Exp of twenty numbers, to the last bit")]
    [DataRow("s43/grid-m/M06", "P Bits(Log(0.1)) ;; P Bits(Log(0.5)) ;; P Bits(Log(1.5)) ;; P Bits(Log(2)) ;; P Bits(Log(3)) ;; P Bits(Log(5)) ;; P "
        + "Bits(Log(10)) ;; P Bits(Log(100)) ;; P Bits(Log(12345.678)) ;; P Bits(Log(1000000)) ;; P Bits(Log(10000000000)) ;; P "
        + "Bits(Log(0.00001)) ;; P Bits(Log(1E+300)) ;; P Bits(Log(7)) ;; P Bits(Log(0.3)) ;; P Bits(Log(2.5)) ;; P "
        + "Bits(Log(1.0001)) ;; P Bits(Log(0.9999)) ;; P Bits(Log(1E-300)) ;; P Bits(Log(123456789))",
        "C0026BB1BBB55515|BFE62E42FEFA39EF|3FD9F323ECBF984C|3FE62E42FEFA39EF|3FF193EA7AAD030B|3FF9C041F7ED8D33|40026BB1BBB55516|"
        + "40126BB1BBB55516|4022D79559791E31|402BA18A998FFFA0|4037069E2AA2AA5B|C027069E2AA2AA5B|4085963447F87FB5|3FFF2272AE325A57|"
        + "BFF34378FCBDA721|3FED5240F0E0E078|3F1A368D0657FCD4|BF1A3738D2CF1CC2|C085963447F87FB5|4032A1A38BD0540A|",
        DisplayName = "Log of twenty numbers, to the last bit")]
    public async Task S43MathFunctions_Rows(string id, string body, string expected) => await AssertRowAsync(S43, id, body, expected);

    // Excel: oracle\s43\grid-r.txt and grid-v.txt: thirty random calls of each financial function (FinancialParityTests pins the first ten of each, through
    // StdFinancial directly), random series, sixty random angles, and the limits. TTan has Tan(68077.459730244), whose cosine is the known last-bit gap.
    [TestMethod]
    [DataRow("s43/grid-r/RPV", "Dim r As Double ;; r = -1 ;; r = PV(0.155036, 54, -2640.401986, -19655.961785, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = PV(0.058536, 376, -209.779202, -727.528623, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = PV(0.08502, 349, -542.650596, -14405.717419, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = PV(0.138082, 53, -4549.989627, 4344.834566, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = PV(0.107936, 94, -124.457421, 17111.079524, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = PV(0.001449, 69, -4412.765652, -10653.399281, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = PV(0.140779, 128, -3319.491716, -4269.625835, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = PV(0.195297, 167, -2498.120576, -16883.132251, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = PV(0.047211, 173, -2449.902204, -18983.330018, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = PV(0.234324, 90, -604.836984, 7290.230537, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear "
        + ";; r = -1 ;; r = PV(0.245523, 377, -3580.722687, -13850.244337, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r "
        + "= -1 ;; r = PV(0.181366, 136, -512.342741, 8702.512266, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; "
        + "r = PV(0.242668, 364, -1815.935906, 10594.424974, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.068276, 289, -3518.638289, -11900.057584, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.094805, 317, -573.003076, 10538.373585, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.203781, 309, -779.950306, -3241.00691, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.116994, 177, -246.378957, 7053.305612, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.107913, 115, -3936.934399, 9637.047159, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.023527, 55, -1912.352184, 5830.635608, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.158399, 10, -2931.759692, -3288.275983, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.048404, 68, -3546.14461, -13560.01958, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.213556, 231, -2971.023393, -17437.475825, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.180682, 279, -2885.408429, 879.507056, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.217369, 103, -2993.608438, 4881.932319, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.133156, 390, -2726.839384, 2625.231046, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.214731, 191, -542.370082, 3637.28055, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.077314, 369, -416.035119, 12608.377409, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.054631, 57, -1733.465121, 16665.182615, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.10469, 200, -2406.769778, 13076.917545, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PV(0.047335, 129, -2570.798791, -18316.0335, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear",
        "0:40D335D2A8D575F5|0:40ADA3160D903A7D|0:40BB0D46018DCFA9|0:40E01201B12579A3|0:4091FF7D2AC739E7|0:411242EE50EC57C1|"
        + "0:40D706DCE37ACEF8|0:40CDDCC1AB9F8F6C|0:40EA874D7FB49163|0:40A42A6618F2D642|0:40CC7C07F3F6A0E3|0:40AA1281B962DC11|"
        + "0:40BD3B36140B397C|0:40EAE1C4A5F5DBB3|0:40B9D9054255848E|0:40ADE6CA0D8658E2|0:40A073D270F67A87|0:40E1D0444688C6FC|"
        + "0:40EBD9C2E2CAED59|0:40D0DD1BB660BCA3|0:40F14CE5EE127F6E|0:40D07CCB2EEF80FE|0:40D269BCB34EB095|0:40CAE60182736E5E|"
        + "0:40D3FFA209757FBE|0:40A7F85D188A85DA|0:40B5051C1865358E|0:40DE519BD5181FBB|0:40D8CD10A9B98680|0:40EA794E12D50DC6|",
        DisplayName = "PV, thirty random calls")]
    [DataRow("s43/grid-r/RFV", "Dim r As Double ;; r = -1 ;; r = FV(0.155036, 54, -2640.401986, 270450.28114, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.058536, 376, -209.779202, 162377.334666, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.08502, 349, -542.650596, 322530.124011, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.138082, 53, -4549.989627, 463120.130317, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.107936, 94, -124.457421, 55488.540774, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.001449, 69, -4412.765652, 260731.491661, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.140779, 128, -3319.491716, 284421.216086, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.195297, 167, -2498.120576, 223860.83883, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.047211, 173, -2449.902204, 104836.623619, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.234324, 90, -604.836984, 458890.180115, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.245523, 377, -3580.722687, 480644.140356, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.181366, 136, -512.342741, 197867.065558, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.242668, 364, -1815.935906, 325540.645531, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.068276, 289, -3518.638289, 3529.723277, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.094805, 317, -573.003076, 96638.403013, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.203781, 309, -779.950306, 38859.609723, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.116994, 177, -246.378957, 464359.538624, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.107913, 115, -3936.934399, 52387.36941, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.023527, 55, -1912.352184, 218558.270112, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.158399, 10, -2931.759692, 478926.089576, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.048404, 68, -3546.14461, 487604.673163, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.213556, 231, -2971.023393, 277577.651925, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.180682, 279, -2885.408429, 395650.924857, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.217369, 103, -2993.608438, 192476.187407, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.133156, 390, -2726.839384, 394582.569084, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.214731, 191, -542.370082, 287938.760415, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.077314, 369, -416.035119, 125188.408969, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.054631, 57, -1733.465121, 192067.475831, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.10469, 200, -2406.769778, 285256.969819, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = FV(0.047335, 129, -2570.798791, 167577.525412, 0) ;; P Err.Number & \":\" & Bits(r) ;; " + "Err.Clear",
        "0:C1C1EF7D1608839A|0:C2F18C9722B0C71C|0:C3A46E0E6D07A771|0:C1B854A0C947A3A0|0:C1C8C204B8675729|0:40DF1B06E4D10D7E|"
        + "0:C293E87E8F5069E7|0:C3B91EFF5781BFC1|0:C1A19AC7D491BD8B|0:C2D19065F5124DAC|0:C892F7EF478BEBCF|0:C31350A1A618E89B|"
        + "0:C834B2AEC356CC26|0:42A2411DAD034CFE|0:C38D7A9F7AC5390C|0:C60B68044C3100C6|0:C2E0CF92C75690B1|0:C1DF1C52D016454D|"
        + "0:C121886AB64552E3|0:C13EB316C60EC09C|0:C163CE8B70D700DF|0:C51692FA22E0EDC1|0:C544C92C93A88CF5|0:C2D98C6A98D57DA3|"
        + "0:C57CCDE45C830DD7|0:C46A624A9516FE3D|0:C376DE47C89B267D|0:C14958E24977328E|0:C2DA46C00B40CD7D|0:C18516B89AC27049|",
        DisplayName = "FV, thirty random calls")]
    [DataRow("s43/grid-r/RPmt", "Dim r As Double ;; r = -1 ;; r = Pmt(0.155036, 54, 270450.28114, -19655.961785, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.058536, 376, 162377.334666, -727.528623, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.08502, 349, 322530.124011, -14405.717419, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.138082, 53, 463120.130317, 4344.834566, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.107936, 94, 55488.540774, 17111.079524, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.001449, 69, 260731.491661, -10653.399281, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.140779, 128, 284421.216086, -4269.625835, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.195297, 167, 223860.83883, -16883.132251, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.047211, 173, 104836.623619, -18983.330018, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.234324, 90, 458890.180115, 7290.230537, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.245523, 377, 480644.140356, -13850.244337, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.181366, 136, 197867.065558, 8702.512266, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.242668, 364, 325540.645531, 10594.424974, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.068276, 289, 3529.723277, -11900.057584, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.094805, 317, 96638.403013, 10538.373585, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.203781, 309, 38859.609723, -3241.00691, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.116994, 177, 464359.538624, 7053.305612, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.107913, 115, 52387.36941, 9637.047159, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.023527, 55, 218558.270112, 5830.635608, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.158399, 10, 478926.089576, -3288.275983, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.048404, 68, 487604.673163, -13560.01958, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.213556, 231, 277577.651925, -17437.475825, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.180682, 279, 395650.924857, 879.507056, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.217369, 103, 192476.187407, 4881.932319, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.133156, 390, 394582.569084, 2625.231046, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.214731, 191, 287938.760415, 3637.28055, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.077314, 369, 125188.408969, 12608.377409, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.054631, 57, 192067.475831, 16665.182615, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.10469, 200, 285256.969819, 13076.917545, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = Pmt(0.047335, 129, 167577.525412, -18316.0335, 0) ;; P Err.Number & \":\" & Bits(r) ;; " + "Err.Clear",
        "0:C0E1BB70D1A8BE45|0:C0C189A74A4CC8F6|0:C0D8AE343E488ABE|0:C0EF4214EA62FB57|0:C0B765B94497A42E|0:C0ADE529099AABE7|"
        + "0:C0E38D112909386B|0:C0E1DC0479B27723|0:C0B277A1E7CECB7E|0:C0FA408FBB3AFA65|0:C0FCCF930F73E2A1|0:C0DDAA402CDEC0CD|"
        + "0:C0F34964C206BF81|0:C06C32F84A61B45F|0:C0C0583799A6D924|0:C0BEEED9A20D3C05|0:C0EA86E8F60A41C8|0:C0B6155445822FD6|"
        + "0:C0BC09EEF308FA4D|0:C0F4BA145526FAA7|0:C0D7FCAA56A3AFC9|0:C0E7D9DACEDC77FC|0:C0ED9066B4360755|0:C0E46DCB68071AB3|"
        + "0:C0E9A7A12B92A50F|0:C0E8DA74AC8DE654|0:C0C2E76888057615|0:C0C4809360A20554|0:C0DA665B15337FFF|0:C0BF0E721A115BD9|",
        DisplayName = "Pmt, thirty random calls")]
    [DataRow("s43/grid-r/RPPmt", "Dim r As Double ;; r = -1 ;; r = PPmt(0.155036, 45, 54, 270450.28114, -19655.961785, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.058536, 92, 376, 162377.334666, -727.528623, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.08502, 184, 349, 322530.124011, -14405.717419, 1) ;; P Err.Number & \":\" "
        + "& Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.138082, 51, 53, 463120.130317, 4344.834566, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.107936, 75, 94, 55488.540774, 17111.079524, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.001449, 27, 69, 260731.491661, -10653.399281, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.140779, 71, 128, 284421.216086, -4269.625835, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.195297, 138, 167, 223860.83883, -16883.132251, 1) ;; P Err.Number & \":\" "
        + "& Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.047211, 118, 173, 104836.623619, -18983.330018, 1) ;; P Err.Number & "
        + "\":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.234324, 17, 90, 458890.180115, 7290.230537, 0) ;; P Err.Number & "
        + "\":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.245523, 160, 377, 480644.140356, -13850.244337, 0) ;; P Err.Number "
        + "& \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.181366, 61, 136, 197867.065558, 8702.512266, 1) ;; P Err.Number "
        + "& \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.242668, 175, 364, 325540.645531, 10594.424974, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.068276, 63, 289, 3529.723277, -11900.057584, 1) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.094805, 302, 317, 96638.403013, 10538.373585, 1) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.203781, 85, 309, 38859.609723, -3241.00691, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.116994, 3, 177, 464359.538624, 7053.305612, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.107913, 76, 115, 52387.36941, 9637.047159, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.023527, 13, 55, 218558.270112, 5830.635608, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.158399, 6, 10, 478926.089576, -3288.275983, 1) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.048404, 19, 68, 487604.673163, -13560.01958, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.213556, 71, 231, 277577.651925, -17437.475825, 1) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.180682, 260, 279, 395650.924857, 879.507056, 1) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.217369, 8, 103, 192476.187407, 4881.932319, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.133156, 223, 390, 394582.569084, 2625.231046, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.214731, 10, 191, 287938.760415, 3637.28055, 1) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.077314, 197, 369, 125188.408969, 12608.377409, 0) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.054631, 45, 57, 192067.475831, 16665.182615, 1) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.10469, 103, 200, 285256.969819, 13076.917545, 1) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = PPmt(0.047335, 113, 129, 167577.525412, -18316.0335, 0) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear",
        "0:C0BF20929E69C12C|0:BF4AA57514000000|0:BFA0313906580000|0:C0E56767C73C3E6E|0:C08F86F798DCAF00|0:C0ABFA2E4B878E13|"
        + "0:C032FA48C13E8000|0:C064093185313A00|0:C07246A3B20617F0|0:BF932ECBBF800000|0:409BF946EAE17680|0:BFB999E1550C0000|"
        + "0:C0BD84D6924A61C0|0:3F259C9981E00000|0:C0A1051D34D7D98C|0:BE38950000000000|0:BF2C320430000000|0:C05BC17ACE949A80|"
        + "0:C0A50675E116C718|0:C0E3C4A75DB8EB97|0:C0A192ED4C394D08|0:3EC13D8000000000|0:C15986C561310B50|0:BF31B7A148000000|"
        + "0:C00D8045F73C8000|0:0000000000000000|0:BF9BB47B82F80000|0:C0B639AD7FEA70B2|0:BFFA2D67D4880000|0:C0A935DCD9C8C81E|",
        DisplayName = "PPmt, thirty random calls")]
    [DataRow("s43/grid-r/RIPmt", "Dim r As Double ;; r = -1 ;; r = IPmt(0.155036, 45, 54, 270450.28114, -19655.961785, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.058536, 92, 376, 162377.334666, -727.528623, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.08502, 184, 349, 322530.124011, -14405.717419, 1) ;; P Err.Number & \":\" "
        + "& Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.138082, 51, 53, 463120.130317, 4344.834566, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.107936, 75, 94, 55488.540774, 17111.079524, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.001449, 27, 69, 260731.491661, -10653.399281, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.140779, 71, 128, 284421.216086, -4269.625835, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.195297, 138, 167, 223860.83883, -16883.132251, 1) ;; P Err.Number & \":\" "
        + "& Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.047211, 118, 173, 104836.623619, -18983.330018, 1) ;; P Err.Number & "
        + "\":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.234324, 17, 90, 458890.180115, 7290.230537, 0) ;; P Err.Number & "
        + "\":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.245523, 160, 377, 480644.140356, -13850.244337, 0) ;; P Err.Number "
        + "& \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.181366, 61, 136, 197867.065558, 8702.512266, 1) ;; P Err.Number "
        + "& \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.242668, 175, 364, 325540.645531, 10594.424974, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.068276, 63, 289, 3529.723277, -11900.057584, 1) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.094805, 302, 317, 96638.403013, 10538.373585, 1) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.203781, 85, 309, 38859.609723, -3241.00691, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.116994, 3, 177, 464359.538624, 7053.305612, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.107913, 76, 115, 52387.36941, 9637.047159, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.023527, 13, 55, 218558.270112, 5830.635608, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.158399, 6, 10, 478926.089576, -3288.275983, 1) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.048404, 19, 68, 487604.673163, -13560.01958, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.213556, 71, 231, 277577.651925, -17437.475825, 1) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.180682, 260, 279, 395650.924857, 879.507056, 1) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.217369, 8, 103, 192476.187407, 4881.932319, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.133156, 223, 390, 394582.569084, 2625.231046, 0) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.214731, 10, 191, 287938.760415, 3637.28055, 1) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.077314, 197, 369, 125188.408969, 12608.377409, 0) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.054631, 45, 57, 192067.475831, 16665.182615, 1) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.10469, 103, 200, 285256.969819, 13076.917545, 1) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.047335, 113, 129, 167577.525412, -18316.0335, 0) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear",
        "0:C0DBAEBCFBB70C3F|0:C0C189A72FA753E2|0:C0D8AE32382169F3|0:C0D3B55A464D79D1|0:C0B374DA517C0E4E|0:C06EAFABE131DD44|"
        + "0:C0E38AB1DFF1109B|0:C0E1C7FB482D45E9|0:C0B15337ACAE69FF|0:C0FA408F6E7FCB67|0:C0FD3F782B1F687B|0:C0DDAA39C6666B8A|"
        + "0:C0F1711758E21965|0:C06C32F9A42B4C7D|0:C0B82DE098E1C582|0:C0BEEED9A20D2370|0:C0EA86E8F4472185|0:C0B5A64E5A47DD6C|"
        + "0:C0B186B4027D96C1|0:C0E5AF814C9509B7|0:C0D5CA4CAD1C8628|0:C0E7D9DACEE0C75C|0:41594BA493C89F41|0:C0E46DCB65D0268A|"
        + "0:C0E9A72B2A7AC81D|0:C0E8DA74AC8DE654|0:C0C2E765117605B6|0:C0B2C779415999F6|0:C0DA65F25F942DDF|0:C0B27383AD2CF7CA|",
        DisplayName = "IPmt, thirty random calls")]
    [DataRow("s43/grid-r/RNPer", "Dim r As Double ;; r = -1 ;; r = NPer(0.155036, -2640.401986, 270450.28114, -19655.961785, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.058536, -209.779202, 162377.334666, -727.528623, 1) ;; P Err.Number & "
        + "\":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.08502, -542.650596, 322530.124011, -14405.717419, 1) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.138082, -4549.989627, 463120.130317, 4344.834566, 0) "
        + ";; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.107936, -124.457421, 55488.540774, 17111.079524, "
        + "0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.001449, -4412.765652, 260731.491661, "
        + "-10653.399281, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.140779, -3319.491716, "
        + "284421.216086, -4269.625835, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.195297, "
        + "-2498.120576, 223860.83883, -16883.132251, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "NPer(0.047211, -2449.902204, 104836.623619, -18983.330018, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 "
        + ";; r = NPer(0.234324, -604.836984, 458890.180115, 7290.230537, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = "
        + "-1 ;; r = NPer(0.245523, -3580.722687, 480644.140356, -13850.244337, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear "
        + ";; r = -1 ;; r = NPer(0.181366, -512.342741, 197867.065558, 8702.512266, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = NPer(0.242668, -1815.935906, 325540.645531, 10594.424974, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.068276, -3518.638289, 3529.723277, -11900.057584, 1) ;; P Err.Number & "
        + "\":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.094805, -573.003076, 96638.403013, 10538.373585, 1) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.203781, -779.950306, 38859.609723, -3241.00691, 0) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.116994, -246.378957, 464359.538624, 7053.305612, 0) "
        + ";; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.107913, -3936.934399, 52387.36941, 9637.047159, "
        + "0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.023527, -1912.352184, 218558.270112, "
        + "5830.635608, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.158399, -2931.759692, "
        + "478926.089576, -3288.275983, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.048404, "
        + "-3546.14461, 487604.673163, -13560.01958, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "NPer(0.213556, -2971.023393, 277577.651925, -17437.475825, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 "
        + ";; r = NPer(0.180682, -2885.408429, 395650.924857, 879.507056, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = "
        + "-1 ;; r = NPer(0.217369, -2993.608438, 192476.187407, 4881.932319, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; "
        + "r = -1 ;; r = NPer(0.133156, -2726.839384, 394582.569084, 2625.231046, 0) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = NPer(0.214731, -542.370082, 287938.760415, 3637.28055, 1) ;; P Err.Number & \":\" & Bits(r) "
        + ";; Err.Clear ;; r = -1 ;; r = NPer(0.077314, -416.035119, 125188.408969, 12608.377409, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.054631, -1733.465121, 192067.475831, 16665.182615, 1) ;; P Err.Number & "
        + "\":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.10469, -2406.769778, 285256.969819, 13076.917545, 1) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = NPer(0.047335, -2570.798791, 167577.525412, -18316.0335, 0) "
        + ";; P Err.Number & \":\" & Bits(r) ;; Err.Clear",
        "5:BFF0000000000000|5:BFF0000000000000|0:C046EE3ABD623BA4|5:BFF0000000000000|5:BFF0000000000000|0:404DB26B7B4FADE0|"
        + "5:BFF0000000000000|0:C03B52AE66B4D1F4|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|"
        + "5:BFF0000000000000|0:C005792BD3CDB788|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|"
        + "5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|0:C03FCA9E66817D5A|5:BFF0000000000000|5:BFF0000000000000|"
        + "5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|",
        DisplayName = "NPer, thirty random calls")]
    [DataRow("s43/grid-r/RRate", "Dim r As Double ;; r = -1 ;; r = Rate(54, -2640.401986, 270450.28114, -19655.961785, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(376, -209.779202, 162377.334666, -727.528623, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(349, -542.650596, 322530.124011, -14405.717419, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(53, -4549.989627, 463120.130317, 4344.834566, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(94, -124.457421, 55488.540774, 17111.079524, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(69, -4412.765652, 260731.491661, -10653.399281, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(128, -3319.491716, 284421.216086, -4269.625835, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(167, -2498.120576, 223860.83883, -16883.132251, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(173, -2449.902204, 104836.623619, -18983.330018, 1) ;; P Err.Number & \":\" "
        + "& Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(90, -604.836984, 458890.180115, 7290.230537, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(377, -3580.722687, 480644.140356, -13850.244337, 0) ;; P Err.Number & \":\" "
        + "& Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(136, -512.342741, 197867.065558, 8702.512266, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(364, -1815.935906, 325540.645531, 10594.424974, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(289, -3518.638289, 3529.723277, -11900.057584, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(317, -573.003076, 96638.403013, 10538.373585, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(309, -779.950306, 38859.609723, -3241.00691, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(177, -246.378957, 464359.538624, 7053.305612, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(115, -3936.934399, 52387.36941, 9637.047159, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(55, -1912.352184, 218558.270112, 5830.635608, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(10, -2931.759692, 478926.089576, -3288.275983, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(68, -3546.14461, 487604.673163, -13560.01958, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(231, -2971.023393, 277577.651925, -17437.475825, 1) ;; P Err.Number & \":\" "
        + "& Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(279, -2885.408429, 395650.924857, 879.507056, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(103, -2993.608438, 192476.187407, 4881.932319, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(390, -2726.839384, 394582.569084, 2625.231046, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(191, -542.370082, 287938.760415, 3637.28055, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(369, -416.035119, 125188.408969, 12608.377409, 0) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(57, -1733.465121, 192067.475831, 16665.182615, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(200, -2406.769778, 285256.969819, 13076.917545, 1) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(129, -2570.798791, 167577.525412, -18316.0335, 0) ;; P Err.Number & \":\" & " + "Bits(r) ;; Err.Clear",
        "0:BF902812A2910AEC|0:BF6BD849C4D2EC6B|0:BF62D6784D3A910D|0:BF975689E052B3EF|5:BFF0000000000000|0:3F763B288B1AD695|"
        + "0:3F7BFB4305D97D09|0:3F820A562894E0B8|0:3F9822D75F9FDAC5|0:BFA93DDF3F0919E6|0:3F7C4C9CF93361DE|0:BF924D6285F6C559|"
        + "0:3F722AD79DC08A5A|5:BFF0000000000000|0:3F71AA370503D4F9|0:3F9482F84F8666BF|5:BFF0000000000000|0:BFDA2534816E5E1D|"
        + "0:BF9B283B2D658CE6|0:BFD4E207662E950C|0:BF909F67A622528F|0:3F83E5235D6CC17F|0:3F783FB344CE5C80|0:3F83E746D5C9137B|"
        + "0:3F79DC1692250FAA|0:BF847FDC413DC4BE|0:3F4775AE8AFFBB03|0:BFA2364B4DF8E912|0:3F772787EA5BE3C9|0:3F89B00B85DA1E4B|",
        DisplayName = "Rate, thirty random calls")]
    [DataRow("s43/grid-r/RDDB", "Dim r As Double ;; r = -1 ;; r = DDB(279900.471769, 379.860759, 12, 11, 1.2203) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(873781.751758, 172.664624, 38, 38, 1.483558) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(721836.563248, 435.130834, 18, 3, 2.95994) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(693255.705962, 207.004372, 31, 29, 1.98838) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(154565.683518, 115.543111, 12, 3, 1.277005) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(812873.944737, 489.997144, 16, 13, 1.702882) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(951731.235764, 199.533142, 38, 9, 2.813928) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(928389.432555, 475.840036, 14, 13, 1.874691) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(460244.965667, 312.810863, 19, 11, 2.220267) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(956933.564506, 105.359226, 25, 19, 2.636816) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(395825.649001, 449.714895, 25, 10, 2.925113) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(866833.355426, 445.622603, 8, 5, 2.708676) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(690395.04826, 346.316941, 40, 10, 1.168872) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(842202.55189, 459.118737, 3, 1, 1.685881) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear "
        + ";; r = -1 ;; r = DDB(431110.767488, 215.043204, 5, 5, 1.490515) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = "
        + "-1 ;; r = DDB(112743.164382, 407.447078, 3, 1, 2.99468) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(715920.781651, 147.57427, 4, 2, 2.947309) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(729824.752748, 25.804333, 34, 7, 1.860774) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(667571.056163, 444.916933, 23, 17, 1.646122) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(499577.247027, 436.023456, 22, 15, 1.263271) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(249044.037042, 261.121289, 18, 16, 2.07791) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(561571.922688, 444.989076, 23, 11, 2.435847) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(490865.168938, 243.565902, 10, 3, 1.95578) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(187405.371407, 437.761107, 6, 1, 2.685007) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(696444.135851, 286.715246, 13, 4, 1.929897) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(330956.595158, 464.359287, 16, 11, 2.616364) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(592545.476461, 290.631056, 35, 10, 2.094866) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(3847.428469, 468.566933, 13, 7, 1.291046) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(289415.966429, 323.680577, 25, 13, 2.288088) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(217734.071004, 172.939803, 12, 5, 1.897489) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear",
        "0:40C305D30000BD47|0:40BE8858183F4D10|0:40F43B728680C8BD|0:40BB24F31F116DC3|0:40C9A6F4E7387A43|0:40D5E4ED7AE428A4|"
        + "0:40E2987C47A96FE4|0:40D5A0AD5F62428D|0:40CE5121F3C0BC3C|0:40CA82FC48D34D79|0:40CD8430C6AD8909|0:40EB6D2E5A634A6C|"
        + "0:40CE2C38F295A1E5|0:411CE311B5098FDA|0:40DE76197633805D|0:40FB6CFB7A13C255|0:4100F251EF213C0B|0:40DBD3CF3220E1CE|"
        + "0:40CC70E3A5615981|0:40C87B792F86EAF6|0:40B1D6158E448655|0:40D2F5F968C721F4|0:40EE55555C873E45|0:40F47981F51F39D6|"
        + "0:40EF2C2ADFD4621B|0:40C1B9F57E9CFE60|0:40D3DF9225F4838D|0:40697FCEE2930A52|0:40C059E7EA519AC8|0:40D0E3B64AC7260B|",
        DisplayName = "DDB, thirty random calls")]
    [DataRow("s43/grid-r/RSYD", "Dim r As Double ;; r = -1 ;; r = SYD(279900.471769, 379.860759, 12, 11) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear "
        + ";; r = -1 ;; r = SYD(873781.751758, 172.664624, 38, 38) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(721836.563248, 435.130834, 18, 3) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(693255.705962, 207.004372, 31, 29) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(154565.683518, 115.543111, 12, 3) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(812873.944737, 489.997144, 16, 13) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(951731.235764, 199.533142, 38, 9) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(928389.432555, 475.840036, 14, 13) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(460244.965667, 312.810863, 19, 11) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(956933.564506, 105.359226, 25, 19) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(395825.649001, 449.714895, 25, 10) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(866833.355426, 445.622603, 8, 5) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SYD(690395.04826, "
        + "346.316941, 40, 10) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SYD(842202.55189, 459.118737, 3, 1) "
        + ";; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SYD(431110.767488, 215.043204, 5, 5) ;; P Err.Number & "
        + "\":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SYD(112743.164382, 407.447078, 3, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = SYD(715920.781651, 147.57427, 4, 2) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 "
        + ";; r = SYD(729824.752748, 25.804333, 34, 7) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(667571.056163, 444.916933, 23, 17) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(499577.247027, 436.023456, 22, 15) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(249044.037042, 261.121289, 18, 16) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(561571.922688, 444.989076, 23, 11) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(490865.168938, 243.565902, 10, 3) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SYD(187405.371407, 437.761107, 6, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SYD(696444.135851, "
        + "286.715246, 13, 4) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SYD(330956.595158, 464.359287, 16, "
        + "11) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SYD(592545.476461, 290.631056, 35, 10) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SYD(3847.428469, 468.566933, 13, 7) ;; P Err.Number & \":\" "
        + "& Bits(r) ;; Err.Clear ;; r = -1 ;; r = SYD(289415.966429, 323.680577, 25, 13) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = SYD(217734.071004, 172.939803, 12, 5) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear",
        "0:40BBFF31F59E8831|0:40926BD6A9B541E7|0:40F07AB8C9A73305|0:40B05FD3AABF130E|0:40D35653340E0E80|0:40D75569502862B7|"
        + "0:40E2CF719F71CB7B|0:40D142A2DB0B5E2B|0:40D54690A341B908|0:40D42026E140B604|0:40D3022A53E897A4|0:40F78094DBBCF4E8|"
        + "0:40D979CD52166E05|0:4119B01EDDC63AE2|0:40DC0D986C71D18D|0:40EB6CFB7A13C255|0:410A365FB29D6932|0:40E0C4EF5B8C8981|"
        + "0:40D085F76A164536|0:40CED38F93AACC3A|0:40B10C9CD08A4757|0:40D9CF791342AD8B|0:40F16C3246B23167|0:40EA156A26BC8875|"
        + "0:40F2AD4D0C167394|0:40CC7A4518C03C83|0:40D7DE90DC8C3121|0:40703E994BD81418|0:40C695D880E97479|0:40D5CA7D94443157|",
        DisplayName = "SYD, thirty random calls")]
    [DataRow("s43/grid-r/RSLN", "Dim r As Double ;; r = -1 ;; r = SLN(279900.471769, 379.860759, 12) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r "
        + "= -1 ;; r = SLN(873781.751758, 172.664624, 38) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SLN(721836.563248, 435.130834, 18) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(693255.705962, "
        + "207.004372, 31) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(154565.683518, 115.543111, 12) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(812873.944737, 489.997144, 16) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(951731.235764, 199.533142, 38) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear "
        + ";; r = -1 ;; r = SLN(928389.432555, 475.840036, 14) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SLN(460244.965667, 312.810863, 19) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(956933.564506, "
        + "105.359226, 25) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(395825.649001, 449.714895, 25) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(866833.355426, 445.622603, 8) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(690395.04826, 346.316941, 40) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear "
        + ";; r = -1 ;; r = SLN(842202.55189, 459.118737, 3) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SLN(431110.767488, 215.043204, 5) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(112743.164382, "
        + "407.447078, 3) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(715920.781651, 147.57427, 4) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(729824.752748, 25.804333, 34) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(667571.056163, 444.916933, 23) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear "
        + ";; r = -1 ;; r = SLN(499577.247027, 436.023456, 22) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SLN(249044.037042, 261.121289, 18) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(561571.922688, "
        + "444.989076, 23) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(490865.168938, 243.565902, 10) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(187405.371407, 437.761107, 6) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(696444.135851, 286.715246, 13) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear "
        + ";; r = -1 ;; r = SLN(330956.595158, 464.359287, 16) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "SLN(592545.476461, 290.631056, 35) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(3847.428469, "
        + "468.566933, 13) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(289415.966429, 323.680577, 25) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = SLN(217734.071004, 172.939803, 12) ;; P Err.Number & \":\" & " + "Bits(r) ;; Err.Clear",
        "0:40D6BF589790CEA8|0:40D6736D9ED4E851|0:40E391BB6F768C96|0:40D5D51A38FEC413|0:40C9236C2A12460C|0:40E8CABFE52AE8E2|"
        + "0:40D87413B5AD8886|0:40F02E78AD5AA848|0:40D7A3BD272C94B3|0:40E2B0241A4E5FE0|0:40CEE384C859F66B|0:40FA70A777349385|"
        + "0:40D0D8CDF85927B9|0:4111201493D97C97|0:40F50A3251555D29|0:40E248A7A6B7D6E3|0:4105D7FA6A2DD7AA|0:40D4F62B326FABE2|"
        + "0:40DC535EFF019B39|0:40D6280F3222C2CA|0:40CAFEA2F4DAF0F4|0:40D7D334AF513DBB|0:40E7F4C5213503EE|0:40DE6E512D3149DD|"
        + "0:40EA25D2441F6E9C|0:40D42BF0F1882ADC|0:40D0866449EAE6F0|0:40703E994BD81418|0:40C695D880E97479|0:40D1B48608776816|",
        DisplayName = "SLN, thirty random calls")]
    [DataRow("s43/grid-r/RFlows", "Dim r As Double, v() As Double ;; ReDim v(8) ;; v(0) = -34205.835299 ;; v(1) = 16907.101972 ;; v(2) = 14266.923515 ;; "
        + "v(3) = 4172.693226 ;; v(4) = 14382.695505 ;; v(5) = 31823.934604 ;; v(6) = 13570.954746 ;; v(7) = 14606.823606 ;; v(8) "
        + "= 30470.510196 ;; r = -1 ;; r = NPV(0.07, v) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(v) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = MIRR(v, 0.08, 0.11) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; ReDim v(7) ;; v(0) = -68692.893637 ;; v(1) = 33340.177834 ;; v(2) = 38357.938794 ;; v(3) = -1171.404548 ;; "
        + "v(4) = 33910.965564 ;; v(5) = 899.900886 ;; v(6) = 25577.508375 ;; v(7) = 8866.589964 ;; r = -1 ;; r = NPV(0.07, v) ;; "
        + "P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(v) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r "
        + "= -1 ;; r = MIRR(v, 0.08, 0.11) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; ReDim v(5) ;; v(0) = -34567.38324 ;; "
        + "v(1) = -1555.966478 ;; v(2) = 6244.525252 ;; v(3) = 23046.876003 ;; v(4) = 17158.943009 ;; v(5) = 16762.560576 ;; r = "
        + "-1 ;; r = NPV(0.07, v) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(v) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = MIRR(v, 0.08, 0.11) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; ReDim v(3) "
        + ";; v(0) = -40949.379916 ;; v(1) = 701.560433 ;; v(2) = 8449.81992 ;; v(3) = 37000.016821 ;; r = -1 ;; r = NPV(0.07, v) "
        + ";; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(v) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear "
        + ";; r = -1 ;; r = MIRR(v, 0.08, 0.11) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; ReDim v(2) ;; v(0) = "
        + "-86126.159929 ;; v(1) = 979.522168 ;; v(2) = 23572.9724 ;; r = -1 ;; r = NPV(0.07, v) ;; P Err.Number & \":\" & Bits(r) "
        + ";; Err.Clear ;; r = -1 ;; r = IRR(v) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = MIRR(v, 0.08, "
        + "0.11) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; ReDim v(3) ;; v(0) = -71592.392542 ;; v(1) = 3246.184281 ;; "
        + "v(2) = 17151.924663 ;; v(3) = 35742.900682 ;; r = -1 ;; r = NPV(0.07, v) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear "
        + ";; r = -1 ;; r = IRR(v) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = MIRR(v, 0.08, 0.11) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; ReDim v(7) ;; v(0) = -89059.00888 ;; v(1) = 8443.023613 ;; v(2) = "
        + "15413.45822 ;; v(3) = 18480.967998 ;; v(4) = 5164.379822 ;; v(5) = 18730.748486 ;; v(6) = 1410.226031 ;; v(7) = "
        + "14239.338038 ;; r = -1 ;; r = NPV(0.07, v) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(v) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = MIRR(v, 0.08, 0.11) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; ReDim v(2) ;; v(0) = -79374.762004 ;; v(1) = 21534.43455 ;; v(2) = 1660.353455 ;; r = -1 ;; r = NPV(0.07, "
        + "v) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(v) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = MIRR(v, 0.08, 0.11) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; ReDim v(7) ;; v(0) = "
        + "-22006.920039 ;; v(1) = 37940.971138 ;; v(2) = 17668.150682 ;; v(3) = 33860.22597 ;; v(4) = 37107.980506 ;; v(5) = "
        + "27410.13265 ;; v(6) = 3727.855761 ;; v(7) = 6772.156387 ;; r = -1 ;; r = NPV(0.07, v) ;; P Err.Number & \":\" & Bits(r) "
        + ";; Err.Clear ;; r = -1 ;; r = IRR(v) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = MIRR(v, 0.08, "
        + "0.11) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; ReDim v(4) ;; v(0) = -85487.06274 ;; v(1) = 33470.493375 ;; "
        + "v(2) = 29958.61065 ;; v(3) = 5395.931154 ;; v(4) = 30360.655666 ;; r = -1 ;; r = NPV(0.07, v) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(v) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = MIRR(v, "
        + "0.08, 0.11) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear",
        "0:40EE92EF5EFF1FB8|0:3FDAE937BB7902CE|0:3FCF5F8CE7B0FDB8|0:40E41EBFE07A2935|0:3FD22919AD9FD52E|0:3FC60B21DE3B3190|"
        + "0:40C84136CD75B794|0:3FC59703432628A7|0:3FC35473DC139910|0:C0A3C9F209675D0A|0:3FA67CDFFB15C6D2|0:3FA8FE475C1FAF00|"
        + "0:C0ED7D33C96153AE|5:BFF0000000000000|0:BFDDC0FFB36204C0|0:C0D645111F1F2112|0:BFB6E46EA6BFEDFB|0:BFB048B2E4BE8620|"
        + "0:C0D74A18249FFEC3|0:BF95BF7FAF20A479|0:3FA38C0B18AFB9A0|0:C0EA603563D5AB55|5:BFF0000000000000|0:BFDBAE001B3FEABA|"
        + "0:40F9583291F54B8A|0:3FF74F68FEBBE847|0:3FDA6FB4CD0CC6BC|0:C07B99E27880B74C|0:3FB13D7BAE93BB0F|0:3FB6171A183E8210|",
        DisplayName = "NPV, IRR and MIRR of random series")]
    [DataRow("s43/grid-r/TTan", "P Bits(Tan(-14797.699062525)) ;; P Bits(Tan(68077.459730244)) ;; P Bits(Tan(-0.299390864)) ;; P Bits(Tan(22.756590775)) "
        + ";; P Bits(Tan(2619.288073675)) ;; P Bits(Tan(-0.03912879)) ;; P Bits(Tan(0.004531384)) ;; P Bits(Tan(-0.00029018)) ;; P "
        + "Bits(Tan(-0.459530501)) ;; P Bits(Tan(0.484562706)) ;; P Bits(Tan(-216.867884489)) ;; P Bits(Tan(1.940461144)) ;; P "
        + "Bits(Tan(-3062.332434609)) ;; P Bits(Tan(262.262974289)) ;; P Bits(Tan(0.003041009)) ;; P Bits(Tan(700.70591555)) ;; P "
        + "Bits(Tan(4944.868730355)) ;; P Bits(Tan(22.91728485)) ;; P Bits(Tan(-0.005028945)) ;; P Bits(Tan(-1402.654562333)) ;; P "
        + "Bits(Tan(-0.043832495)) ;; P Bits(Tan(-310.953304084)) ;; P Bits(Tan(245.102808692)) ;; P Bits(Tan(247102.870488122)) "
        + ";; P Bits(Tan(0.049904086)) ;; P Bits(Tan(-3.93874173)) ;; P Bits(Tan(27635.659546422)) ;; P Bits(Tan(-12.64031395)) ;; "
        + "P Bits(Tan(-0.003366531)) ;; P Bits(Tan(2.503693531)) ;; P Bits(Tan(9.7825E-05)) ;; P Bits(Tan(246.319549506)) ;; P "
        + "Bits(Tan(-0.288378519)) ;; P Bits(Tan(-0.020890204)) ;; P Bits(Tan(-56.682045831)) ;; P Bits(Tan(968.243105322)) ;; P "
        + "Bits(Tan(-0.049150639)) ;; P Bits(Tan(-0.000210776)) ;; P Bits(Tan(-3.1142E-05)) ;; P Bits(Tan(18.802781715)) ;; P "
        + "Bits(Tan(-4913.45917802)) ;; P Bits(Tan(13.412764977)) ;; P Bits(Tan(0.000495922)) ;; P Bits(Tan(0.004503662)) ;; P "
        + "Bits(Tan(-0.000264262)) ;; P Bits(Tan(-0.134089073)) ;; P Bits(Tan(13830.274582761)) ;; P Bits(Tan(-370761.433090438)) "
        + ";; P Bits(Tan(-0.893112203)) ;; P Bits(Tan(-0.025024251)) ;; P Bits(Tan(-14.554040956)) ;; P Bits(Tan(0.020568761)) ;; "
        + "P Bits(Tan(0.163054981)) ;; P Bits(Tan(-3.21861983)) ;; P Bits(Tan(0.359709526)) ;; P Bits(Tan(-0.002747399)) ;; P "
        + "Bits(Tan(-0.005308098)) ;; P Bits(Tan(-638.018988836)) ;; P Bits(Tan(-0.003973025)) ;; P Bits(Tan(0.001639584))",
        "BFF065BC55841FA2|BFF2539C2B81B1E2|BFD3C13B6B364CBB|3FEEBF6599C5B61D|BFF07B15289EE270|BFA40B4ECCE6AD12|3F728F8874B844EC|"
        + "BF330469A51A75A8|BFDFABDAB80F3B56|3FE0D877429BEDDC|BFB92A992B27E664|C004A5777D83E158|3FEC16C72E2D8372|4030A4ABC104E66D|"
        + "3F68E97A4ED642B3|3FC0D52027AE7562|3F5F065CF5096AE1|3FF5482ADF9F0662|BF749946864A6A38|C02E013C16B03451|BFA674E51FCE7578|"
        + "3FB0804C3BDF2DC5|3FAE0737C6B1C4A7|3FF42D007287AF14|3FA99276B79E3089|BFF06169A37A8380|BFF58001F3AA3A77|BFB2F6CD3E9E86B7|"
        + "BF6B9427657579A0|BFE7B898060542DD|3F19A4ECB5523859|400A4858BB2CB9BA|BFD2FC46E8238E76|BF956509D3CF51C5|BFC12CA294049F58|"
        + "3FE77530698397FE|BFA92F771D28CD8B|BF2BA07814937E4A|BF0053CEF8FC74B0|BFA7F74385168907|BF80EECF5D1D277A|3FF214D7E013D5CD|"
        + "3F4040187915E613|3F727276BC81C874|BF315194AC8B0320|BFC1445AE3BEDD2F|3FF80C5EB1A94699|BFB7D952C4394817|BFF3E138B4ED03B8|"
        + "BF99A153B03905DE|400210D10D5F979E|3F9510BCE1602D30|3FC50ED889DFA394|BFB3C20F7A85E86F|3FD8118D30710399|BF6681BA51661FD2|"
        + "BF75BDFF16F7B304|BFD21AC18C650EB8|BF70460A639FB547|3F5ADCEB7E076295|", DisplayName = "Tan of sixty random angles")]
    [DataRow("s43/grid-v/VTests", "Dim r As Double, ex(4) As Double ;; ex(0) = -70000 ;; ex(1) = 22000 ;; ex(2) = 25000 ;; ex(3) = 28000 ;; ex(4) = 31000 "
        + ";; r = -1 ;; r = PV(0.05, 20000, -100, 0, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Pmt(0.05, "
        + "20000, 1000, 0, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.05, 14420, 20000, 1000, 0, 0) "
        + ";; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.05, 20000, 20000, 1000, 0, 0) ;; P Err.Number & "
        + "\":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IPmt(0.05, 20000, 20000, 1000, 500, 1) ;; P Err.Number & \":\" & Bits(r) "
        + ";; Err.Clear ;; r = -1 ;; r = PPmt(0.5, 1, 100, -1000) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "PPmt(0.5, 50, 100, -1000) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(508, -924.02, 29906.73, "
        + "841403207.4303956, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(480, 100, -1000, "
        + "-188191.61976145758, 0) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(480, -100, 1200, "
        + "186000.12902711597, 0, -0.05) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(480, -100, 1200, "
        + "186000.12902711597, 0, -0.02) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(191, "
        + "-292.2357407372892, 1560.3127525952086, 235207.16792899993, 0, 0.5) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r "
        + "= -1 ;; r = Rate(360, 100, -5000, -49964.4718552713, 0, 0.022) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 "
        + ";; r = Rate(12, -1000, 500, 800, 0, 3) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(120, -100, "
        + "0, 20000, 0, -0.5) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(360, -1073.64, 200000, 0, 0, "
        + "1.02) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(360, -1073.64, 200000, 0, 0, 1.91) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(48, -200, 8000, 0, 0, -0.8) ;; P Err.Number & \":\" & "
        + "Bits(r) ;; Err.Clear ;; r = -1 ;; r = Rate(10, 0, 1000) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "Rate(10, -100, 1000) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(Inst(-100000, 600, 360)) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(Inst(-25000, 500, 60)) ;; P Err.Number & \":\" & Bits(r) "
        + ";; Err.Clear ;; r = -1 ;; r = IRR(Inst(-1000, 20, 10)) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "IRR(Inst(-1000, 20, 40)) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(ex, -0.7) ;; P Err.Number "
        + "& \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(ex, 1.9) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 "
        + ";; r = IRR(Inst(-800000, 1000, 480), 0.3) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "IRR(Inst(-100000, 600, 360), -0.5) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(Inst(-100000, "
        + "600, 360), 1.5) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = IRR(Inst(-100000, 600, 360), 2) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = DDB(1000, 100, 2, 1, 1) ;; P Err.Number & \":\" & Bits(r) ;; "
        + "Err.Clear ;; r = -1 ;; r = DDB(1000, 100, 1.5, 1) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = "
        + "DDB(1000, 100, 1.5, 1.5) ;; P Err.Number & \":\" & Bits(r) ;; Err.Clear ;; r = -1 ;; r = DDB(1000, 100, 3, 3, 4) ;; P "
        + "Err.Number & \":\" & Bits(r) ;; Err.Clear",
        "6:FFF8000000000000|6:BFF0000000000000|6:BFF0000000000000|6:BFF0000000000000|6:BFF0000000000000|0:0000000000000000|"
        + "0:0000000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|"
        + "0:3F9449F47EB61784|0:BFF3FFFFDF800C74|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|"
        + "0:BFED018D50188027|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|"
        + "0:3FC6B638145D2206|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|5:BFF0000000000000|"
        + "0:408C200000000000|0:408C200000000000|0:408C200000000000|0:402638E38E38E3C0|",
        DisplayName = "the financial functions at their limits, each with its error number")]
    public async Task S43FinancialRandomCalls_Rows(string id, string body, string expected) => await AssertRowAsync(S43, id, body, expected);

    // ====================================================================================================
    // s40, s56, s58, s12
    // ====================================================================================================

    // The oracle rows of s40 grid-if, s56, s58 and s12 that no test pins and reading could not settle.
    // RDCore read at upstream/main ad66e5668. Nothing here was compiled or run.
    //
    // How a row is built (OracleRowProgram):
    //   - the grid's result line is "run: <text>": expected is <text> exactly as Excel printed it (the "run: " prefix dropped, the trailing "|" kept).
    //     Main prints Probe() on one line; a row that printed nothing expects "".
    //   - a compile-error row expects "COMPILE <Excel's message>" (the dialog's "Compile error: " prefix dropped): assert LoadErrorsAsync contains
    //     the message.
    //   - body = "[<class lines> && ][<module-level lines> || ]<statements>", each part's lines separated by " ;; ".
    //       <statements> replace {BODY}, indented four spaces (lines keep their own extra indentation).
    //       <module-level lines> replace {DECLARATIONS} NOT indented (s56 R01 has numbered lines, which start in column 1). They are the oracle's
    //       "@@" procedures and "^^" header lines alike: both sit before the first procedure, which every such row accepts.
    //       <class lines> (the oracle's "&&", two rows: s56 E04, s58 F02) are appended to the class Box.
    //   - {DECLARATIONS} with no module-level lines is an empty line.
    // Departures from the oracle programs: Main is added to print Probe(); nothing else. The s12 rows E12, E43 and E45 depend on the template's
    // Sub being named P (their local is named p): do not rename it.
    // No FILE ROWS: every file row of these grids (s40 grid-if I01-I11) is pinned or agrees by reading.

    // MEMORY ROWS

    // oracle\s40 (s40.ps1): the rows below use none of its classes (Counter, Point, Wrapper, Hollow, Opt) nor its module Globals.
    private static readonly Template S40 = new(
        Program: """
            Attribute VB_Name = "Program"
            Option Explicit
            Private Type Pair
                X As Long
            End Type
            {DECLARATIONS}
            Private acc As String
            Private Sub P(ByVal x As Variant)
                acc = acc & CStr(x) & "|"
            End Sub
            Public Function Probe() As String
                On Error Resume Next
            {BODY}
                Probe = acc
            End Function
            Public Sub Main()
                Debug.Print Probe()
            End Sub
            """,
        Classes: [],
        Modules: []);

    // Excel printed these with 15 significant digits: a last-digit difference is a difference (on 2026-10-25 RDCore printed F04 ...607, F06
    // 2.92285407712538E-02
    // and F09 ...873; FinancialParityTests came after).
    [TestMethod]
    [DataRow("s40/grid-if/F01", "P Pmt(0.1, 12, -1000, \"0\", \"1\")", "133.421195545716|",
        DisplayName = "Pmt takes Strings for the future value and the type")]
    [DataRow("s40/grid-if/F02", "P Pmt(\"0.1\", 12, -1000)", "146.763315100287|", DisplayName = "Pmt takes a String for the rate")]
    [DataRow("s40/grid-if/F03", "P FV(0.1, \"12\", -100)", "2138.428376721|", DisplayName = "FV takes a String for the number of periods")]
    [DataRow("s40/grid-if/F04", "P PV(0.1, 12, -100, \"100\")", "649.506100518608|", DisplayName = "PV takes a String for the future value")]
    [DataRow("s40/grid-if/F06", "P Rate(12, -100, 1000, , , \"0.1\")", "0.029228540769134|", DisplayName = "Rate takes a String for the guess")]
    [DataRow("s40/grid-if/F07", "P NPer(0.1, -100, 1000, \"0\", \"1\")", "25.1588579280968|",
        DisplayName = "NPer takes Strings for the future value and the type")]
    [DataRow("s40/grid-if/F08", "P IPmt(0.1, 1, 12, -1000, \"0\", \"0\")", "100|", DisplayName = "IPmt takes Strings for the future value and the type")]
    [DataRow("s40/grid-if/F09", "P PPmt(0.1, \"1\", 12, -1000)", "46.7633151002872|", DisplayName = "PPmt takes a String for the period")]
    [DataRow("s40/grid-if/F10", "P DDB(\"1000\", 100, 5, 1)", "400|", DisplayName = "DDB takes a String for the cost")]
    [DataRow("s40/grid-if/F11", "P SLN(\"1000\", \"100\", \"5\")", "180|", DisplayName = "SLN takes Strings for every argument")]
    [DataRow("s40/grid-if/F12", "P SYD(1000, 100, \"5\", \"1\")", "300|", DisplayName = "SYD takes Strings for the life and the period")]
    [DataRow("s40/grid-if/F13", "P Pmt(0.1, 12, -1000, Empty) ;; P Err.Number", "146.763315100287|0|",
        DisplayName = "Pmt takes Empty for the future value as zero")]
    [DataRow("s40/grid-if/F15", "P Pmt(0.1, 12, -1000, True)", "146.810078415388|", DisplayName = "Pmt takes True for the future value as -1")]
    [DataRow("s40/grid-if/F16", "P DDB(1000, 100, 5, 1, \"2\")", "400|", DisplayName = "DDB takes a String for the factor")]
    public async Task S40_Rows(string id, string body, string expected) => await AssertRowAsync(S40, id, body, expected);

    // oracle\s56 (s56.ps1, Box.cls, Globals.bas).
    private static readonly Template S56 = new(
        Program: """
            Attribute VB_Name = "Program"
            Option Explicit
            {DECLARATIONS}
            Private acc As String
            Private Sub P(ByVal x As Variant)
                acc = acc & CStr(x) & "|"
            End Sub
            Public Function Probe() As String
                acc = ""
                On Error Resume Next
            {BODY}
                Probe = acc
            End Function
            Public Sub Main()
                Debug.Print Probe()
            End Sub
            """,
        Classes: [("Box", ClassModule("Box",
            "Option Explicit",
            "Public Field As Long",
            "Public Sub Twice(ByRef n As Long)", "    n = n * 2", "End Sub",
            "Public Function Half(ByVal n As Long) As Long", "    Half = n \\ 2", "End Function"))],
        Modules: [("Globals", StandardModule("Globals",
            "Option Explicit",
            "Public Counter As Long",
            "Public Type TPair", "    X As Long", "    Y As Long", "End Type"))]);

    // G09 and B10 turn on whether the platform knows locale 99 (StringComparisonRulesExtensions.TryForLocale): they may differ between Windows and Linux.
    // E02 declares a kernel32 procedure it never calls. D08 (a Declare after a procedure) has no row: the template puts declarations first.
    [TestMethod]
    [DataRow("s56/grid/R01", "Private Function E() As Long ;;     On Error GoTo H ;; 10  Dim x As Long ;; 20  x = 1 ;;     x = 1 \\ 0 ;;     Exit "
        + "Function ;; H: ;;     E = Erl ;; End Function || P E()", "20|", DisplayName = "Erl is the last numbered line before the line that failed")]
    [DataRow("s56/grid/R02", "Private Function E() As Long ;;     On Error GoTo H ;;     Dim x As Long ;;     x = 1 \\ 0 ;;     Exit Function ;; H: "
        + ";;     E = Erl ;; End Function || P E()", "0|", DisplayName = "Erl is 0 in a procedure with no numbered line")]
    [DataRow("s56/grid/R05", "Dim v() As Long ;; ReDim v(5 To 10) ;; v(5) = 3 ;; ReDim Preserve v(5 To 4) ;; P \"err \" & Err.Number ;; P LBound(v) & "
        + "\",\" & UBound(v) & \",\" & v(5)", "err 9|5,10,3|",
        DisplayName = "ReDim Preserve to an upper bound one below the lower one is error 9 and keeps the array")]
    [DataRow("s56/grid/G01", "P Val(\"&HFFFF\") ;; P Val(\"&HFFFFFF\") ;; P Val(\"&H10000\") ;; P Val(\"&H7FFF\") ;; P Val(\"&H8000\")",
        "-1|16777215|65536|32767|-32768|", DisplayName = "Val of a hexadecimal String is an Integer's value up to four digits, a Long's beyond")]
    [DataRow("s56/grid/G02", "P Val(\"&O177777\") ;; P Val(\"&O100000\") ;; P Val(\"&HFFFFFFFF\") ;; P Val(\"&H80000000\") ;; P "
        + "TypeName(Val(\"&HFFFF\"))", "-1|-32768|-1|-2147483648|Double|",
        DisplayName = "Val of an octal or eight-digit hexadecimal String wraps as its literal does, in a Double")]
    [DataRow("s56/grid/G09", "Dim x As Variant ;; x = InStr(1, \"\", \"a\", 99) ;; P x & \" \" & Err.Number ;; Err.Clear ;; x = InStr(1, \"abc\", "
        + "\"\", 99) ;; P x & \" \" & Err.Number ;; Err.Clear ;; x = InStr(1, \"abc\", \"b\", 99) ;; P x & \" \" & Err.Number", "0 0|1 0|2 0|",
        DisplayName = "InStr takes 99 for Compare")]
    [DataRow("s56/grid/G10", "Dim arr(1) As Box ;; Set arr(0) = New Box ;; Dim v As Variant ;; v = arr ;; Dim back() As Box ;; back = v ;; P \"err \" "
        + "& Err.Number ;; P UBound(back) ;; P TypeName(back(0))", "err 0|1|Box|",
        DisplayName = "an array of a class held in a Variant is assigned to an array of that class")]
    [DataRow("s56/grid/G11", "Private Function Count(a() As Box) As Long ;;     Count = UBound(a) - LBound(a) + 1 ;; End Function || Dim arr(1) As "
        + "Box ;; Dim v As Variant ;; v = arr ;; Dim back() As Box ;; back = v ;; P Count(back) ;; P \"err \" & Err.Number", "2|err 0|",
        DisplayName = "an array of a class that came from a Variant is given to an array parameter of that class")]
    [DataRow("s56/grid-b/B05", "Dim v() As Long ;; ReDim v(1 To 0) ;; P \"err \" & Err.Number ;; Err.Clear ;; P UBound(v) ;; P \"ub \" & Err.Number",
        "err 9|ub 9|", DisplayName = "ReDim to no element is error 9 and leaves the array without dimensions")]
    [DataRow("s56/grid-b/B10", "Dim x As Variant ;; x = StrComp(\"a\", \"B\", 99) ;; P x ;; x = StrComp(\"a\", \"B\", 2) ;; P x ;; x = StrComp(\"a\", "
        + "\"B\", -5) ;; P x & \" \" & Err.Number ;; x = InStr(1, \"aBc\", \"b\", 99) ;; P x", "-1|-1|-1 5|2|",
        DisplayName = "StrComp and InStr compare as text for Compare 99, and StrComp refuses 2 and -5")]
    [DataRow("s56/grid-b/B11", "Dim x As Variant ;; x = Val(\"&HFFFFF\") ;; P x ;; x = Val(\"&H0FFFF\") ;; P x ;; x = Val(\"&HFFFF&\") ;; P x ;; x = "
        + "Val(\"&O77777777777\") ;; P x ;; x = Val(\"  &hffff\") ;; P x", "1048575|-1|65535|-1|-1|",
        DisplayName = "Val of a hexadecimal String counts its value, not its digits, and takes leading spaces and lower case")]
    [DataRow("s56/grid-b/B12", "Dim x As Variant ;; x = &H8000 ;; P x & \" \" & TypeName(x) ;; x = -32768 ;; P TypeName(x) ;; x = -&H7FFF ;; P x & \" "
        + "\" & Err.Number", "-32768 Integer|Long|-32767 0|", DisplayName = "the literal &H8000 is the least Integer and -32768 is a Long")]
    [DataRow("s56/grid-c/C05", "Dim v As Variant ;; v = Array(1, 2) ;; v.Foo ;; P \"err \" & Err.Number", "err 424|",
        DisplayName = "a member called on a Variant that holds an array is error 424")]
    [DataRow("s56/grid-d/D17", "Dim t1 As TPair ;; P LenB(t1)", "8|", DisplayName = "LenB of a record of two Longs is 8")]
    [DataRow("s56/grid-e/E02", "Private Declare PtrSafe Sub Zero Lib \"kernel32\" Alias \"RtlZeroMemory\" (t As TPair, ByVal n As LongPtr) || P \"x\"", "x|",
        DisplayName = "a Declare with a ByRef record parameter compiles")]
    [DataRow("s56/grid-e/E04", "Public Event Changed(t As TPair) && P \"x\"", "x|", DisplayName = "an event with a ByRef record parameter compiles")]
    [DataRow("s56/grid-i/I01", "P (ChrW(&HFF11) Like \"[0-9]\") ;; P (ChrW(&HFF11) Like \"#\") ;; P (ChrW(&HFF11) Like \"1\") ;; P (\"1\" Like "
        + "ChrW(&HFF11)) ;; P (ChrW(&HFF11) Like \"[1]\")", "False|True|False|False|False|",
        DisplayName = "a full-width digit matches # and nothing else, compared as binary")]
    [DataRow("s56/grid-i/I02", "Dim v As Variant ;; v = \"2.00001\" ;; Dim c As Currency ;; c = 2 ;; P (v = c) ;; P (v > c) ;; Dim s As String ;; s = "
        + "\"2.00001\" ;; P (s = c) ;; P (s > c) ;; P \"e\" & Err.Number", "True|False|True|False|e0|",
        DisplayName = "a String compared with a Currency is rounded to four decimals first")]
    [DataRow("s56/grid-i/I03", "Dim v As Variant ;; v = \"2.00004\" ;; P (v = CCur(2)) ;; v = \"2.00005\" ;; P (v = CCur(2.0001)) ;; v = \"2.00001\" ;; "
        + "P (v = CDec(2)) ;; P (v > CDec(2)) ;; v = \"2.5\" ;; P (v = CDec(2)) ;; P (v = CDec(2.5)) ;; P \"e\" & Err.Number",
        "True|False|False|True|False|False|e0|", DisplayName = "a Variant String compared with a Currency or a Decimal")]
    [DataRow("s56/grid-i/I04", "Dim s As String ;; s = \"2.5\" ;; P (s = CDec(2)) ;; P (s = CDec(2.5)) ;; s = \"0.1\" ;; P (s = CDec(0.1)) ;; Dim v As "
        + "Variant ;; v = \"0.1\" ;; P (v = CDec(0.1)) ;; v = \"9007199254740993\" ;; P (v = CDec(\"9007199254740992\")) ;; P " + "\"e\" & Err.Number",
        "False|True|True|False|False|e0|", DisplayName = "a String and a Variant String compared with a Decimal")]
    [DataRow("s56/grid-i/I05", "Dim v As Variant ;; ReDim v(1 To 3, 1 To 3) ;; v(1, 1) = 7 ;; ReDim v(1 To 3, 5 To 4) ;; P \"a\" & Err.Number ;; "
        + "Err.Clear ;; P TypeName(v) ;; P v(1, 1) ;; P \"b\" & Err.Number ;; Err.Clear ;; ReDim v(5 To 4, 5 To 2) ;; P \"c\" & "
        + "Err.Number ;; Err.Clear ;; P TypeName(v) ;; P v(1, 1) ;; P \"d\" & Err.Number", "a9|Variant()|7|b0|c9|Variant()|7|d0|",
        DisplayName = "ReDim of a Variant's array to a dimension of no element is error 9 and keeps the array")]
    [DataRow("s56/grid-i/I06", "Dim v As Variant ;; ReDim v(1 To 3, 1 To 3) ;; v(1, 1) = 7 ;; ReDim v(5 To 2, 5 To 4) ;; P \"a\" & Err.Number ;; "
        + "Err.Clear ;; P TypeName(v) ;; P v(1, 1) ;; P \"b\" & Err.Number ;; Err.Clear ;; ReDim v(5 To 4, 1 To 3) ;; P \"c\" & "
        + "Err.Number ;; Err.Clear ;; P TypeName(v) ;; P \"d\" & Err.Number", "a9|Variant()|7|b0|c9|Variant()|d0|",
        DisplayName = "ReDim of a Variant's array to a first dimension of no element is error 9")]
    [DataRow("s56/grid-i/I07", "Dim i As Integer ;; i = 3 ;; Select Case i ;; Case Is < \"5\" ;; P \"lt\" ;; Case Else ;; P \"else\" ;; End Select ;; i "
        + "= 30 ;; Select Case i ;; Case Is < \"5\" ;; P \"lt\" ;; Case Else ;; P \"else\" ;; End Select ;; i = 2 ;; Select Case i "
        + ";; Case \"2.5\" ;; P \"eq\" ;; Case Else ;; P \"else\" ;; End Select ;; P (i = \"2.5\") ;; P \"e\" & Err.Number", "lt|else|eq|False|e0|",
        DisplayName = "an Integer selector is compared with a String case as a number, and a String case is rounded to it")]
    public async Task S56_Rows(string id, string body, string expected) => await AssertRowAsync(S56, id, body, expected);

    // oracle\s58 (s58.ps1): the same Box and Globals as s56.
    private static readonly Template S58 = S56;

    // H05 creates Scripting.Dictionary and VBScript.RegExp, and F02 calls kernel32: Windows only unless the platform has its own (ExcelMeasuredGapsRowsTests
    // says Scripting.Dictionary is the platform's own; VBScript.RegExp was not checked).
    [TestMethod]
    [DataRow("s58/grid-a/R05", "Function Bump() As Long ;;     Counter = Counter + 1 ;;     Bump = 2 ;; End Function || Counter = 0 ;; Dim a() As Long "
        + ";; ReDim a(1 To 2) ;; ReDim Preserve a(5 To 4) ;; P \"e\" & Err.Number ;; Err.Clear ;; Dim m() As Long ;; ReDim m(1 To "
        + "2, 1 To 2) ;; ReDim Preserve m(1 To 2, 5 To Bump()) ;; P \"e\" & Err.Number ;; Err.Clear ;; P Counter", "e9|e9|1|",
        DisplayName = "ReDim Preserve to no element is error 9 after its bounds were evaluated")]
    [DataRow("s58/grid-b/K02", "P CInt(\"-32768.5\") ;; P \"e\" & Err.Number ;; Err.Clear ;; P CInt(\"32767.3\") ;; P \"e\" & Err.Number ;; Err.Clear "
        + ";; Dim c As Currency ;; c = -32768.5 ;; P CInt(c) ;; P \"e\" & Err.Number ;; Err.Clear ;; c = 32767.4 ;; P CInt(c) ;; P "
        + "\"e\" & Err.Number ;; Err.Clear ;; Dim s As Single ;; s = -32768.5 ;; P CInt(s) ;; P \"e\" & Err.Number ;; Err.Clear ;; "
        + "Dim e As Double ;; e = -32768.5 ;; Dim i As Integer ;; i = e ;; P i ;; P \"e\" & Err.Number ;; Err.Clear ;; Dim v As "
        + "Variant ;; v = \"-32768.5\" ;; Dim n As Integer ;; n = -32768 ;; P (v > n) ;; P (v <= n) ;; P \"e\" & Err.Number ;; "
        + "Err.Clear ;; e = 255.4 ;; Dim b As Byte ;; b = e ;; P b ;; P \"e\" & Err.Number",
        "-32768|e0|32767|e0|-32768|e0|32767|e0|-32768|e0|-32768|e0|False|True|e0|255|e0|",
        DisplayName = "a value is rounded before its range is checked, and a Variant String is compared with an Integer unrounded")]
    [DataRow("s58/grid-b/H05", "Dim d As Object ;; Set d = CreateObject(\"Scripting.Dictionary\") ;; d.Add \"a\", 1 ;; d.Add \"a\", 2 ;; P Err.Number "
        + ";; P Err.HelpContext ;; Err.Clear ;; Dim r As Object ;; Set r = CreateObject(\"VBScript.RegExp\") ;; r.Pattern = \"(\" "
        + ";; P r.Test(\"a\") ;; P Err.Number ;; P Err.HelpContext ;; Err.Clear ;; Err.Raise 13, , , , 77 ;; d.Add \"a\", 3 ;; P "
        + "Err.Number ;; P Err.HelpContext ;; Err.Clear ;; Err.Raise 13, , , , 77 ;; P r.Test(\"a\") ;; P Err.Number ;; P " + "Err.HelpContext",
        "457|1000457|5020|1000095|457|1000457|5020|1000095|", DisplayName = "an automation object's error brings its own help context")]
    [DataRow("s58/grid-b/F02", "Public C As Currency && Private Declare PtrSafe Function QueryPerformanceCounter Lib \"kernel32\" (ByRef c As Currency) "
        + "As Long || Dim b As New Box ;; b.C = 0 ;; QueryPerformanceCounter b.C ;; P (b.C = 0) ;; Dim c As Currency ;; "
        + "QueryPerformanceCounter c ;; P (c = 0) ;; P \"e\" & Err.Number", "True|False|e0|",
        DisplayName = "an object's variable given to a Declare's ByRef parameter is a copy")]
    public async Task S58_Rows(string id, string body, string expected) => await AssertRowAsync(S58, id, body, expected);

    // oracle\s12 (s12.ps1): classes and module as MsVbaErrorParityTests has them (its Globals has more members; these are the oracle's).
    private static readonly Template S12 = new(
        Program: """
            Attribute VB_Name = "Program"
            Private Type Pair
                X As Long
            End Type
            {DECLARATIONS}
            Private acc As String
            Private Sub P(ByVal x As Variant)
                acc = acc & CStr(x) & "|"
            End Sub
            Public Function Probe() As String
                On Error Resume Next
            {BODY}
                Probe = acc
            End Function
            Public Sub Main()
                Debug.Print Probe()
            End Sub
            """,
        Classes:
        [
            ("Counter", ClassModule("Counter",
                "Private mValue As Long",
                "Public Sub Increment()", "    mValue = mValue + 1", "End Sub",
                "Public Property Get Value() As Long", "    Value = mValue", "End Property")),
            ("Point", ClassModule("Point", "Public X As Long", "Public Inner As Point")),
            ("Wrapper", ClassModule("Wrapper",
                "Private mItem As Collection",
                "Public Property Get Item() As Collection", "Attribute Item.VB_UserMemId = 0", "    If mItem Is Nothing Then Set mItem = New Collection",
                "    Set Item = mItem", "End Property")),
            ("Hollow", ClassModule("Hollow",
                "Public Property Get Item() As Object", "Attribute Item.VB_UserMemId = 0", "    Set Item = Nothing", "End Property")),
        ],
        Modules: [("Globals", StandardModule("Globals",
            "Public Count As Long",
            "Public Items(2) As String",
            "Public Enum Color", "    Red = 1", "    Green = 2", "End Enum",
            "Public Function NoArgs() As Variant", "    NoArgs = Array(10, 20, 30)", "End Function",
            "Public Function LongFn() As Long", "    LongFn = 7", "End Function",
            "Public Sub SomeSub()", "End Sub",
            "Public Sub TakesLong(ByRef N As Long)", "End Sub",
            "Public Sub TakesObject(ByRef O As Object)", "End Sub",
            "Public Sub TakesCollection(ByRef C As Collection)", "End Sub",
            "Public Sub TakesLongArray(ByRef A() As Long)", "End Sub",
            "Public Function Two() As Long", "    Two = 2", "End Function",
            "Public Function Twice(ByVal N As Long) As Long", "    Twice = 2 * N", "End Function"))]);

    // The oracle's Program has no Option Explicit, and neither has this one.
    // E23 names the project VBAProject, Excel's name for it; ModuleWorkspace's project is Project1 (ExcelMeasuredGapsRowsTests.cs:146): the row needs
    // the workspace's project named VBAProject, or the two names replaced.
    // E12, E43, E45: the local p hides the Sub P, so "P <something>" is a call on the object p, which fails at run time (trapped) and prints nothing.
    // On the day the grid was run RDCore called the Sub instead (rd.txt: E12 a compile error, E43 "13|", E45 "12|6|12|").
    [TestMethod]
    [DataRow("s12/grid/K1", "P 1 + 1", "2|", DisplayName = "the probe prints what it is given")]
    [DataRow("s12/grid/K2", "Dim x As Long ;; Dim x As Long", "COMPILE Duplicate declaration in current scope",
        DisplayName = "a variable declared twice in a procedure")]
    [DataRow("s12/grid/E34", "Dim c As New Counter ;; Set c.Value = Nothing", "COMPILE Invalid use of property",
        DisplayName = "a Set to Nothing of a property that has only a Get")]
    [DataRow("s12/grid/E08", "P NoArgs(1)", "20|", DisplayName = "a function that takes no argument, named bare, is indexed")]
    [DataRow("s12/grid/E23", "P Project1.Globals.Count ;; Dim c As New Counter ;; P TypeOf c Is Project1.Counter", "0|True|",
        DisplayName = "the project's name qualifies a module and a class")]
    [DataRow("s12/grid/E29", "Globals.Count = 2 ;; P Count ;; Globals.Items(1) = \"b\" ;; P Items(1)", "2|b|",
        DisplayName = "a module's variable written through the module is read bare")]
    [DataRow("s12/grid/E41", "Dim a(1 To 3) As Long, d As Variant ;; d = \"1\" ;; P UBound(a, d) ;; d = 1.5 ;; P UBound(a, d) ;; P Err.Number", "3|9|",
        DisplayName = "UBound's dimension is let-coerced to a whole number")]
    [DataRow("s12/grid/E12", "Dim p As New Point ;; P p!X", "",
        DisplayName = "a local named as the module's Sub is what a call statement names: nothing is printed")]
    [DataRow("s12/grid/E43", "Dim p As Point, v As Variant ;; Set v = New Collection ;; Set p = v ;; P Err.Number", "",
        DisplayName = "a local named as the module's Sub is what a call statement names, after a failed Set")]
    [DataRow("s12/grid/E16", "Dim n As Long ;; n = 12345 ;; Mid(n, 1, 1) = \"9\" ;; P n ;; P Err.Number", "COMPILE Type mismatch",
        DisplayName = "a Mid statement on a Long")]
    [DataRow("s12/grid/E44", "Dim s As String ;; s = \"abc\" ;; Mid(s, 2, 1) = 5 ;; P s ;; Mid(s, 4.5) = \"z\" ;; P s ;; Mid(s, 0) = \"q\" ;; P "
        + "Err.Number", "a5c|a5c|5|", DisplayName = "a Mid statement past the end of the String changes nothing")]
    [DataRow("s12/grid/E45", "Dim p As New Point ;; p.X = \"12\" ;; P p.X ;; p.X = 3000000000# ;; P Err.Number ;; P p.X", "",
        DisplayName = "a local named as the module's Sub is what a call statement names, with an object's variable")]
    [DataRow("s12/grid/E46", "Dim r As Pair ;; r.X = \"x\" ;; P Err.Number ;; P r.X", "13|0|",
        DisplayName = "a field of a record let a String that is no number keeps its value")]
    public async Task S12_Rows(string id, string body, string expected) => await AssertRowAsync(S12, id, body, expected);

    // ====================================================================================================
    // vbc00001-wording
    // ====================================================================================================

    // oracle\vbc00001-wording (grid.txt, grid2.txt), the rows no test pins and no reading settled. Excel 16.0, 64-bit, 2026-11-13:
    // Debug > Compile of the imported module; the grid's "COMPILE ... Compile error: <text>" is the dialog, "run: ok" is Probe's result.
    // Expected "COMPILE: <text>": the module is refused and the first error says <text> (MS-VBA's words). Expected "ok": the module compiles and Main
    // prints ok.
    // These modules have syntax errors: ModuleWorkspace.LoadErrorsAsync asserts that the parse succeeded (ModuleWorkspace.cs:825), so these rows go through
    // ModuleWorkspace.RunWithSyntaxErrorsAsync(program) (ModuleWorkspace.cs:266): Outcome is ExecutionOutcome.SyntaxError and Diagnostics has the messages,
    // asserted as SplitBlockRunTests.cs:197-199 does: result.Diagnostics!.Any(error => error.StartsWith(text, StringComparison.Ordinal)).
    // The grid's carets (L4 C1-L4 C8 ...) are not asserted here: SyntaxErrorWordingTests pins ranges at the parser.

    // a statement in a Sub, after a Dim line, as the oracle's cases\E*.bas are: VBE line 4.
    private static readonly Template Vbc00001WordingInASub = new(Program: """
        Attribute VB_Name = "Program"
        Option Explicit
        Public Sub S()
        Dim x, i, s
        {BODY}
        End Sub
        Public Function Probe() As String
            Probe = "ok"
        End Function
        Public Sub Main()
            Debug.Print Probe()
        End Sub
        """, Classes: []);

    // a declaration of the module, before its first procedure, as the oracle's cases\M*.bas are: VBE line 2.
    private static readonly Template Vbc00001WordingInTheModule = new(Program: """
        Attribute VB_Name = "Program"
        Option Explicit
        {DECLARATIONS}
        Public Function Probe() As String
            Probe = "ok"
        End Function
        Public Sub Main()
            Debug.Print Probe()
        End Sub
        {BODY}
        """, Classes: []);

    [TestMethod]
    [DataRow("vbc00001-wording/E03", "x = * 1", "COMPILE: Syntax error", DisplayName = "`x = * 1` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E04", "x = 1 2", "COMPILE: Syntax error", DisplayName = "`x = 1 2` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E05", "x = 1 Then", "COMPILE: Syntax error", DisplayName = "`x = 1 Then` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E07", "If x Then Else Else", "COMPILE: Syntax error", DisplayName = "`If x Then Else Else` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E14", "Foo 1, 2)", "COMPILE: Syntax error", DisplayName = "`Foo 1, 2)` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E16", "x = Foo(1", "COMPILE: Syntax error", DisplayName = "`x = Foo(1` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E17", "x = (1 + 2", "COMPILE: Syntax error", DisplayName = "`x = (1 + 2` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E18", "x = (1, 2)", "COMPILE: Syntax error", DisplayName = "`x = (1, 2)` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E19", "Call Foo(", "COMPILE: Syntax error", DisplayName = "`Call Foo(` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E20", "Call", "COMPILE: Syntax error", DisplayName = "`Call` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E21", "x = Foo(a:=)", "COMPILE: Syntax error", DisplayName = "`x = Foo(a:=)` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E22", "Foo a:=", "COMPILE: Syntax error", DisplayName = "`Foo a:=` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E23", "x = Foo.", "COMPILE: Syntax error", DisplayName = "`x = Foo.` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E24", "x = 1 Mod", "COMPILE: Syntax error", DisplayName = "`x = 1 Mod` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E25", "x = 1 = = 2", "COMPILE: Syntax error", DisplayName = "`x = 1 = = 2` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E26", "Set x =", "COMPILE: Syntax error", DisplayName = "`Set x =` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E27", "Set = x", "COMPILE: Syntax error", DisplayName = "`Set = x` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E28", "Dim", "COMPILE: Syntax error", DisplayName = "`Dim` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E30", "Dim x As Long Long", "COMPILE: Syntax error", DisplayName = "`Dim x As Long Long` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E31", "Dim x As Long = 1", "COMPILE: Syntax error", DisplayName = "`Dim x As Long = 1` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E32", "Dim x As Long,", "COMPILE: Syntax error", DisplayName = "`Dim x As Long,` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E34", "Dim x(1 To) As Long", "COMPILE: Syntax error", DisplayName = "`Dim x(1 To) As Long` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E35", "Dim x As New", "COMPILE: Syntax error", DisplayName = "`Dim x As New` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E36", "Dim x As String *", "COMPILE: Syntax error", DisplayName = "`Dim x As String *` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E37", "Const", "COMPILE: Syntax error", DisplayName = "`Const` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E38", "Const c", "COMPILE: Syntax error", DisplayName = "`Const c` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E39", "Const c =", "COMPILE: Syntax error", DisplayName = "`Const c =` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E40", "Static", "COMPILE: Syntax error", DisplayName = "`Static` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E41", "ReDim x(", "COMPILE: Syntax error", DisplayName = "`ReDim x(` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E42", "Erase", "COMPILE: Syntax error", DisplayName = "`Erase` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E44", "Select Case x ;; Case ;; End Select", "COMPILE: Syntax error",
        DisplayName = "`Select Case x / Case / End Select` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E45", "Do x ;; Loop", "COMPILE: Syntax error", DisplayName = "`Do x / Loop` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E46", "Do Until ;; Loop", "COMPILE: Syntax error", DisplayName = "`Do Until / Loop` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E47", "Do ;; Loop While", "COMPILE: Syntax error", DisplayName = "`Do / Loop While` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E48", "With ;; End With", "COMPILE: Syntax error", DisplayName = "`With / End With` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E49", "On Error", "COMPILE: Syntax error", DisplayName = "`On Error` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E51", "On Error Resume", "COMPILE: Syntax error", DisplayName = "`On Error Resume` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E52", "GoTo", "COMPILE: Syntax error", DisplayName = "`GoTo` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E53", "GoSub", "COMPILE: Syntax error", DisplayName = "`GoSub` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E54", "Resume 1 2", "COMPILE: Syntax error", DisplayName = "`Resume 1 2` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E55", "Exit", "COMPILE: Syntax error", DisplayName = "`Exit` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E56", "Exit Loop", "COMPILE: Syntax error", DisplayName = "`Exit Loop` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E57", "Stop 1", "COMPILE: Syntax error", DisplayName = "`Stop 1` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E58", "End Foo", "COMPILE: Syntax error", DisplayName = "`End Foo` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E59", "RaiseEvent", "COMPILE: Syntax error", DisplayName = "`RaiseEvent` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E60", "LSet x", "COMPILE: Syntax error", DisplayName = "`LSet x` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E61", "Mid(x, 1) =", "COMPILE: Syntax error", DisplayName = "`Mid(x, 1) =` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E62", "Open \"f\" For Foo As #1", "COMPILE: Syntax error", DisplayName = "`Open \"f\" For Foo As #1` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E63", "Open \"f\" For Input", "COMPILE: Syntax error", DisplayName = "`Open \"f\" For Input` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E64", "Open \"f\" For Input As", "COMPILE: Syntax error", DisplayName = "`Open \"f\" For Input As` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E65", "Close #", "COMPILE: Syntax error", DisplayName = "`Close #` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E66", "Print #1", "COMPILE: Syntax error", DisplayName = "`Print #1` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E67", "Line Input #1", "COMPILE: Syntax error", DisplayName = "`Line Input #1` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E68", "Get #1, ,", "COMPILE: Syntax error", DisplayName = "`Get #1, ,` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E69", "Name \"a\"", "COMPILE: Syntax error", DisplayName = "`Name \"a\"` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E70", "Name \"a\" As", "COMPILE: Syntax error", DisplayName = "`Name \"a\" As` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E71", "Debug.Print Spc(", "COMPILE: Syntax error", DisplayName = "`Debug.Print Spc(` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E72", "Debug.Print Tab(2) = 5", "COMPILE: Syntax error", DisplayName = "`Debug.Print Tab(2) = 5` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E73", "Debug.Foo", "COMPILE: Syntax error", DisplayName = "`Debug.Foo` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E74", "x = 1 Is", "COMPILE: Syntax error", DisplayName = "`x = 1 Is` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E75", "x = Not", "COMPILE: Syntax error", DisplayName = "`x = Not` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E76", "x = -", "COMPILE: Syntax error", DisplayName = "`x = -` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E79", "If x Then ;; ElseIf ;; End If", "COMPILE: Syntax error",
        DisplayName = "`If x Then / ElseIf / End If` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E80", "If x - Then ;; End If", "COMPILE: Syntax error", DisplayName = "`If x - Then / End If` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E83", "x = #1/1/2000", "COMPILE: Syntax error", DisplayName = "`x = #1/1/2000` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E84", "x = &H", "COMPILE: Syntax error", DisplayName = "`x = &H` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E85", "x = 1.2.3", "COMPILE: Syntax error", DisplayName = "`x = 1.2.3` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E86", "x = Array(1,,2)", "ok", DisplayName = "`x = Array(1,,2)` compiles and runs")]
    [DataRow("vbc00001-wording/E87", "Call Foo 1", "COMPILE: Syntax error", DisplayName = "`Call Foo 1` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E88", "x = [", "COMPILE: Syntax error", DisplayName = "`x = [` is refused: Syntax error")]
    [DataRow("vbc00001-wording/E89", "Let = 1", "COMPILE: Syntax error", DisplayName = "`Let = 1` is refused: Syntax error")]
    public async Task Vbc00001Wording_InASub_Rows(string id, string body, string expected)
        => await AssertSyntaxRowAsync(Vbc00001WordingInASub, id, body, expected);

    [TestMethod]
    [DataRow("vbc00001-wording/M02", "Public Sub S(ByVal) ;; End Sub || ", "COMPILE: Expected: identifier",
        DisplayName = "`Public Sub S(ByVal) / End Sub` is refused: Expected: identifier")]
    [DataRow("vbc00001-wording/M21", "Public || ", "COMPILE: Expected: identifier", DisplayName = "`Public` is refused: Expected: identifier")]
    [DataRow("vbc00001-wording/M24", "Public Sub S(ByVal ByRef x) ;; End Sub || ", "COMPILE: Expected: identifier",
        DisplayName = "`Public Sub S(ByVal ByRef x) / End Sub` is refused: Expected: identifier")]
    [DataRow("vbc00001-wording/I8", "Public Sub S(ByVal ByRef x) ;; End Sub || ", "COMPILE: Expected: identifier",
        DisplayName = "`Public Sub S(ByVal ByRef x) / End Sub` is refused: Expected: identifier")]
    public async Task Vbc00001Wording_InTheModule_Rows(string id, string body, string expected)
        => await AssertSyntaxRowAsync(Vbc00001WordingInTheModule, id, body, expected);

}
