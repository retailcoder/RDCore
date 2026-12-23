namespace RDCore.Tests.Cli;

// throwaway: the reviewer's probes. "valid" rows must compile on the tip; "print" rows only report.
[TestClass]
public sealed class RevAccessorProbeTests
{
    private const string End = "End Property";
    private static readonly (string, string)[] Classes =
    [
        ("Widget", ModuleWorkspace.ClassModule("Widget", "Public N As Long")),
        ("Host", ModuleWorkspace.ClassModule("Host", "Attribute VB_PredeclaredId = True", "Option Explicit",
            "Public Property Set S(ByVal v As Widget)", End,
            "Public Property Let L(ByVal v As Widget)", End,
            "Public Property Set SV(ByVal v As Variant)", End,
            "Public Property Let LV(ByVal v As Variant)", End,
            "Public Property Set SI(ByVal i As Long, ByVal v As Widget)", End,
            "Public Property Let LI(ByVal i As Long, ByVal v As Long)", End,
            "Friend Property Let F(ByVal v As Long)", End, "Public Property Set F(ByVal v As Widget)", End,
            "Private Property Let P(ByVal v As Long)", End, "Public Property Set P(ByVal v As Widget)", End,
            "#If VBA7 Then", "Public Property Let C(ByVal v As Long)", End, "#Else", "Public Property Set C(ByVal v As Widget)", End, "#End If",
            "Public Property Get G() As Variant", End, "Public Property Set G(ByVal v As Widget)", End,
            "Public Property Get GL() As Variant", End, "Public Property Let GL(ByVal v As Variant)", End,
            "Public Sub Inside()", "    P = 5", "End Sub")),
        ("IFoo", ModuleWorkspace.ClassModule("IFoo", "Public Property Set S(ByVal v As Widget)", End, "Public Property Let N(ByVal v As Long)", End)),
        ("Foo", ModuleWorkspace.ClassModule("Foo", "Implements IFoo", "Public Property Let S(ByVal v As Long)", End,
            "Private Property Set IFoo_S(ByVal v As Widget)", End, "Private Property Let IFoo_N(ByVal v As Long)", End)),
    ];

    [TestMethod]
    [DataRow("valid", "Set h.S = w")]
    [DataRow("valid", "h.L = w")]
    [DataRow("valid", "Set h.SV = w")]
    [DataRow("valid", "h.LV = 5")]
    [DataRow("valid", "Set h.SI(1) = w")]
    [DataRow("valid", "h.LI(1) = 5")]
    [DataRow("valid", "h.F = 5")]
    [DataRow("valid", "Set h.F = w")]
    [DataRow("valid", "h.C = 5")]
    [DataRow("valid", "h.G = 5")]
    [DataRow("valid", "Set h.GL = w")]
    [DataRow("valid", "Set i.S = w")]
    [DataRow("valid", "i.N = 5")]
    [DataRow("valid", "Set i = f: Set i.S = w")]
    [DataRow("valid", "f.S = 5")]
    [DataRow("valid", "o.S = 5")]
    [DataRow("print", "h.SV = 5")]
    [DataRow("print", "Set h.LV = w")]
    [DataRow("print", "h.S = Empty")]
    [DataRow("print", "h.L = Empty")]
    [DataRow("print", "h.L = Null")]
    [DataRow("print", "h.SI(1) = w")]
    [DataRow("print", "Set h.LI(1) = w")]
    [DataRow("print", "i.S = 5")]
    [DataRow("print", "Set f.S = w")]
    [DataRow("print", "Host.S = 5")]
    [DataRow("print", "h.P = 5")]
    [DataRow("print", "Mods.MS = 5")]
    [DataRow("print", "MS = 5")]
    public async Task Probe(string expected, string statement)
    {
        var program = ModuleWorkspace.StandardModule("Program", "Option Explicit", "Public Property Set MS(ByVal v As Widget)", End, "Public Sub Main()",
            "    Dim h As New Host, i As IFoo, f As New Foo, w As New Widget, o As Object", "    " + statement.Replace("Mods.", "Program."), "End Sub");
        await Report(expected, statement, program, "Program");
    }

    [TestMethod]
    public Task InsideTheClass_ItsOwnPrivateLetByBareName() => Report("valid", "P = 5 in Host", ModuleWorkspace.StandardModule("Program", "Public Sub Main()", "End Sub"), "Host");

    private static async Task Report(string expected, string statement, string program, string module)
    {
        var errors = (await ModuleWorkspace.ModelAsync(Classes, program, moduleName: module)).CompileErrors.Select(error => error.ErrorId).ToArray();
        Console.WriteLine($"PROBE {expected} | {statement} | {(errors.Length == 0 ? "compiles" : string.Join(",", errors))}");
        if (expected == "valid")
        {
            Assert.IsEmpty(errors, $"{statement}: {string.Join(",", errors)}");
        }
    }
}
