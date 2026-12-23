using RDCore.SDK.Runtime.Abstract.Execution;
using static RDCore.Tests.Cli.ModuleWorkspace;

namespace RDCore.Tests.Cli;

/// <summary>
/// An object in parentheses (<strong>MS-VBAL §5.6.6</strong>) is what its default member returns, read once, whether an object variable or a <c>Variant</c>
/// holds it. Each row is what MS-VBA does (observed in Excel, 64-bit), but for the ones whose comment says they are not recorded.
/// </summary>
[TestClass]
[TestCategory("RD-VBAL §5.6.6 Parenthesized Expressions")]
public sealed class ParenthesizedObjectArgumentTests
{
    // HasDef's default property is a Long, and counts its reads; NoDef has none. Taker notes the type of what it is given.
    private static readonly (string Name, string Source)[] Classes =
    [
        ("HasDef", ClassModule("HasDef", "Option Explicit", "Public Reads As Long",
            "Public Property Get V() As Long", "Attribute V.VB_UserMemId = 0", "    Reads = Reads + 1", "    V = 5", "End Property")),
        ("NoDef", ClassModule("NoDef", "Option Explicit", "Public N As Long")),
        ("Taker", ClassModule("Taker", "Option Explicit", "Public Got As String",
            "Public Sub L(ByRef x As Variant)", "    Got = TypeName(x)", "    x = 9", "End Sub")),
    ];

    // what the statement gave, its error, how often the default property of h was read, and the type of what v holds after it.
    private static async Task AssertInBothEnginesAsync(string held, string statement, string expected)
    {
        var program = StandardModule("Program", "Option Explicit",
            "Private t As Taker",
            "Private Sub P(ByRef x As Variant)", "    t.Got = TypeName(x)", "    x = 9", "End Sub",
            "Public Sub Main()",
            "    Dim v As Variant, w As Variant, ob As Object, o As Object, h As HasDef, n As NoDef",
            "    Set t = New Taker",
            "    Set o = t",
            "    Set h = New HasDef",
            "    Set n = New NoDef",
            "    w = \"unassigned\"",
            $"    Set v = {held}",
            $"    Set ob = {held}",
            "    On Error Resume Next",
            $"    {statement}",
            "    Debug.Print t.Got & \"|\" & Err.Number & \"|\" & h.Reads & \"|\" & TypeName(v)",
            "End Sub");
        foreach (var engine in new[] { VBExecutionEngine.Interpreter, VBExecutionEngine.Compiled })
        {
            Assert.AreEqual(expected, string.Join(" / ", await RunAsync(Classes, program, engine)), engine.ToString());
        }
    }

    [TestMethod]
    [DataRow("h", "P (v)", "Long|0|1|HasDef", DisplayName = "an argument")]
    [DataRow("n", "P (v)", "|438|0|NoDef", DisplayName = "an argument, no default member")]
    [DataRow("Nothing", "P (v)", "|91|0|Nothing", DisplayName = "an argument, Nothing")]
    [DataRow("h", "w = (v): t.Got = TypeName(w)", "Long|0|1|HasDef", DisplayName = "the value of an assignment")]
    [DataRow("n", "w = (v): t.Got = TypeName(w)", "String|438|0|NoDef", DisplayName = "the value of an assignment, no default member")]
    [DataRow("Nothing", "w = (v): t.Got = TypeName(w)", "String|91|0|Nothing", DisplayName = "the value of an assignment, Nothing")]
    [DataRow("h", "t.Got = TypeName((v))", "Long|0|1|HasDef", DisplayName = "TypeName")]
    [DataRow("n", "t.Got = TypeName((v))", "|438|0|NoDef", DisplayName = "TypeName, no default member")]
    [DataRow("Nothing", "t.Got = TypeName((v))", "|91|0|Nothing", DisplayName = "TypeName, Nothing")]
    [DataRow("h", "CallByName o, \"L\", VbMethod, (v)", "Long|0|1|HasDef", DisplayName = "CallByName")]
    [DataRow("n", "CallByName o, \"L\", VbMethod, (v)", "|438|0|NoDef", DisplayName = "CallByName, no default member")]
    [DataRow("Nothing", "CallByName o, \"L\", VbMethod, (v)", "|91|0|Nothing", DisplayName = "CallByName, Nothing")]
    [DataRow("h", "CallByName o, \"L\", VbMethod, (ob)", "Long|0|1|HasDef", DisplayName = "CallByName, an Object variable")]
    public async Task AnObjectInParentheses_IsItsDefaultMembersValue(string held, string statement, string expected)
        => await AssertInBothEnginesAsync(held, statement, expected);

    // not recorded in Excel of a Variant that holds an object: what §5.6.6 says of an operand, and what §5.6.9.5 says of a Variant compared with a String.
    [TestMethod]
    [DataRow("h", "w = (v) + 1: t.Got = TypeName(w)", "Long|0|1|HasDef", DisplayName = "an operand")]
    [DataRow("h", "t.Got = ((v) = \"5.0\")", "False|0|1|HasDef", DisplayName = "compared with a String, as text")]
    public async Task AVariantInParentheses_HoldingAnObject_IsAVariantOperand(string held, string statement, string expected)
        => await AssertInBothEnginesAsync(held, statement, expected);
}
