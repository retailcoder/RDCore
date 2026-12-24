using RDCore.SDK.Runtime.Abstract.Execution;
using static RDCore.Tests.Cli.ModuleWorkspace;

namespace RDCore.Tests.Cli;

/// <summary>
/// An object in parentheses (<strong>MS-VBAL §5.6.6</strong>) is what its default member returns, read once, whether an object variable or a <c>Variant</c>
/// holds it. A member reached through an <c>Object</c> is given the object a <c>Variant</c> expression in parentheses holds instead. Each row is what
/// MS-VBA does (observed in Excel, 64-bit), but for the ones whose comment says they are not recorded.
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
            "Public Sub L(ByRef x As Variant)", "    Got = TypeName(x)", "    x = 9", "End Sub",
            "Public Sub LV(ByVal x As Variant)", "    Got = TypeName(x)", "End Sub",
            "Public Sub LV2(ByVal x As Variant, ByVal y As Variant)", "    Got = TypeName(x) & \",\" & TypeName(y)", "End Sub",
            "Public Sub PutNine(ByRef x As Variant)", "    Got = x(0)", "    x(0) = 9", "End Sub",
            "Public Sub FirstOf(ByVal x As Variant, ByVal y As Variant)", "    Got = x(0)", "End Sub",
            "Public Sub LO(ByVal x As Object)", "    Got = TypeName(x)", "End Sub",
            "Public Sub LG(ByVal x As Long)", "    Got = TypeName(x) & \" \" & x", "End Sub",
            "Public Function F(ByRef x As Variant) As String", "    Got = TypeName(x)", "    F = Got", "End Function",
            "Public Property Let PL(ByVal x As Variant)", "    Got = TypeName(x)", "End Property",
            "Public Property Set PS(ByVal x As Variant)", "    Got = TypeName(x)", "End Property")),
        ("Keeper", ClassModule("Keeper", "Option Explicit", "Public V As Variant")),
    ];

    // what the statement gave, its error, how often the default property of h was read, and the type of what v holds after it.
    private static async Task AssertInBothEnginesAsync(string held, string statement, string expected)
    {
        var program = StandardModule("Program", "Option Explicit",
            "Private t As Taker, o As Object",
            "Private Sub P(ByRef x As Variant)", "    t.Got = TypeName(x)", "    x = 9", "End Sub",
            "Private Sub Relay(ByRef x As Variant)", "    o.L (x)", "End Sub",
            "Private Function Made(ByVal x As Variant) As Variant", "    Set Made = x", "End Function",
            "Private Function MadeObject(ByVal x As Object) As Object", "    Set MadeObject = x", "End Function",
            "Private Function Numbered(ByRef x As Variant) As Long", "    x = 7", "End Function",
            "Private Function Filled(ByRef x As Variant) As Long", "    x(0) = 7", "End Function",
            "Public Sub Main()",
            "    Dim v As Variant, w As Variant, ob As Object, h As HasDef, n As NoDef, k As Keeper, a(0) As Variant, b() As Long",
            "    Set k = New Keeper",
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

    [TestMethod]
    [DataRow("h", "o.L (v)", "HasDef|0|0|HasDef", DisplayName = "a ByRef Variant parameter")]
    [DataRow("n", "o.L (v)", "NoDef|0|0|NoDef", DisplayName = "a ByRef Variant parameter, no default member")]
    [DataRow("Nothing", "o.L (v)", "Nothing|0|0|Nothing", DisplayName = "a ByRef Variant parameter, Nothing")]
    [DataRow("h", "o.LV (v)", "HasDef|0|0|HasDef", DisplayName = "a ByVal Variant parameter")]
    [DataRow("n", "o.LV (v)", "NoDef|0|0|NoDef", DisplayName = "a ByVal Variant parameter, no default member")]
    [DataRow("Nothing", "o.LV (v)", "Nothing|0|0|Nothing", DisplayName = "a ByVal Variant parameter, Nothing")]
    [DataRow("h", "o.LO (v)", "HasDef|0|0|HasDef", DisplayName = "an Object parameter")]
    [DataRow("n", "o.LO (v)", "NoDef|0|0|NoDef", DisplayName = "an Object parameter, no default member")]
    [DataRow("h", "o.LG (v)", "Long 5|0|1|HasDef", DisplayName = "a Long parameter")]
    [DataRow("n", "o.LG (v)", "|13|0|NoDef", DisplayName = "a Long parameter, no default member")]
    [DataRow("h", "w = o.F((v))", "HasDef|0|0|HasDef", DisplayName = "a function called in an expression")]
    [DataRow("n", "w = o.F((v))", "NoDef|0|0|NoDef", DisplayName = "a function called in an expression, no default member")]
    [DataRow("h", "o.L ((v))", "HasDef|0|0|HasDef", DisplayName = "two pairs of parentheses")]
    [DataRow("n", "o.L ((v))", "NoDef|0|0|NoDef", DisplayName = "two pairs of parentheses, no default member")]
    [DataRow("h", "o.L x:=(v)", "HasDef|0|0|HasDef", DisplayName = "a named argument")]
    [DataRow("n", "o.L x:=(v)", "NoDef|0|0|NoDef", DisplayName = "a named argument, no default member")]
    [DataRow("h", "Call o.L((v))", "HasDef|0|0|HasDef", DisplayName = "a Call statement")]
    [DataRow("n", "Call o.L((v))", "NoDef|0|0|NoDef", DisplayName = "a Call statement, no default member")]
    [DataRow("h", "Set a(0) = v: o.L (a(0))", "HasDef|0|0|HasDef", DisplayName = "an element of an array")]
    [DataRow("n", "Set a(0) = v: o.L (a(0))", "NoDef|0|0|NoDef", DisplayName = "an element of an array, no default member")]
    [DataRow("h", "Set k.V = v: o.L (k.V)", "HasDef|0|0|HasDef", DisplayName = "a public variable of an object")]
    [DataRow("n", "Set k.V = v: o.L (k.V)", "NoDef|0|0|NoDef", DisplayName = "a public variable of an object, no default member")]
    [DataRow("h", "o.L (Made(v))", "HasDef|0|0|HasDef", DisplayName = "what a function returns")]
    [DataRow("n", "o.L (Made(v))", "NoDef|0|0|NoDef", DisplayName = "what a function returns, no default member")]
    [DataRow("h", "o.PL = (v)", "HasDef|0|0|HasDef", DisplayName = "the value a property is let")]
    [DataRow("n", "o.PL = (v)", "NoDef|0|0|NoDef", DisplayName = "the value a property is let, no default member")]
    [DataRow("h", "Set o.PS = (v)", "HasDef|0|0|HasDef", DisplayName = "the object a property is set to")]
    [DataRow("n", "Set o.PS = (v)", "NoDef|0|0|NoDef", DisplayName = "the object a property is set to, no default member")]
    public async Task AVariantInParentheses_GivenToALateBoundMember_IsTheObjectItHolds(string held, string statement, string expected)
        => await AssertInBothEnginesAsync(held, statement, expected);

    [TestMethod]
    [DataRow("h", "o.L (ob)", "Long|0|1|HasDef", DisplayName = "an Object variable")]
    [DataRow("n", "o.L (ob)", "|438|0|NoDef", DisplayName = "an Object variable, no default member")]
    [DataRow("Nothing", "o.L (ob)", "|91|0|Nothing", DisplayName = "an Object variable, Nothing")]
    [DataRow("h", "o.L (h)", "Long|0|1|HasDef", DisplayName = "a variable of a class")]
    [DataRow("n", "o.L (n)", "|438|0|NoDef", DisplayName = "a variable of a class, no default member")]
    [DataRow("h", "o.LO (ob)", "|13|1|HasDef", DisplayName = "an Object parameter")]
    [DataRow("n", "o.LO (ob)", "|438|0|NoDef", DisplayName = "an Object parameter, no default member")]
    [DataRow("h", "o.LG (ob)", "Long 5|0|1|HasDef", DisplayName = "a Long parameter")]
    [DataRow("n", "o.LG (ob)", "|438|0|NoDef", DisplayName = "a Long parameter, no default member")]
    public async Task AnObjectVariableInParentheses_GivenToALateBoundMember_IsItsDefaultMembersValue(string held, string statement, string expected)
        => await AssertInBothEnginesAsync(held, statement, expected);

    // the element the member reads, then the caller's after the call: the member is given a copy of the array (MS-VBAL §5.6.6), made when the argument is
    // evaluated. Not recorded in Excel.
    [TestMethod]
    [DataRow("h", "ReDim b(1): b(0) = 1: o.PutNine (b): t.Got = t.Got & b(0)", "11|0|0|HasDef", DisplayName = "an array variable")]
    [DataRow("h", "v = Array(1, 2): o.PutNine (v): t.Got = t.Got & v(0)", "11|0|0|Variant()", DisplayName = "a Variant that holds an array")]
    [DataRow("h", "v = Array(1, 2): o.FirstOf (v), Filled(v): t.Got = t.Got & v(0)", "17|0|0|Variant()", DisplayName = "an argument after it writes an element")]
    public async Task AnArrayInParentheses_GivenToALateBoundMember_IsACopy(string held, string statement, string expected)
        => await AssertInBothEnginesAsync(held, statement, expected);

    // an array in parentheses is an array of the same element type, whatever it is given to (MS-VBAL §5.6.6). Not recorded in Excel.
    [TestMethod]
    [DataRow("h", "ReDim b(1): P (b)", "Long()|0|0|HasDef", DisplayName = "a Long()")]
    [DataRow("h", "ReDim b(1): v = b: P (v)", "Long()|0|0|Long()", DisplayName = "a Variant that holds a Long()")]
    [DataRow("h", "Dim y(1) As Byte: P (y)", "Byte()|0|0|HasDef", DisplayName = "a fixed-size Byte()")]
    [DataRow("h", "ReDim b(1): w = (b): t.Got = TypeName(w)", "Long()|0|0|HasDef", DisplayName = "the value of an assignment")]
    [DataRow("h", "ReDim b(1): b(0) = 1: t.PutNine (b): t.Got = t.Got & b(0)", "11|0|0|HasDef", DisplayName = "a member that writes an element")]
    public async Task AnArrayInParentheses_KeepsItsElementType(string held, string statement, string expected)
        => await AssertInBothEnginesAsync(held, statement, expected);

    // not recorded in Excel: what the declared type of the expression, and the order the arguments of a late-bound call are evaluated in, make of each.
    [TestMethod]
    [DataRow("h", "With o: .L (v): End With", "HasDef|0|0|HasDef", DisplayName = "a member of the object of a With block")]
    [DataRow("n", "With o: .L (v): End With", "NoDef|0|0|NoDef", DisplayName = "a member of the object of a With block, no default member")]
    [DataRow("n", "Set v = New NoDef: o.LV2 (v), Numbered(v)", "NoDef,Long|0|0|Integer", DisplayName = "an argument after it assigns the variable")]
    [DataRow("h", "Relay ob", "HasDef|0|0|HasDef", DisplayName = "a ByRef Variant parameter given an Object variable")]
    [DataRow("h", "o.L (MadeObject(ob))", "Long|0|1|HasDef", DisplayName = "what a function As Object returns")]
    [DataRow("n", "Set o = Nothing: o.L (v)", "|91|0|NoDef", DisplayName = "the object the member is called on is Nothing")]
    [DataRow("h", "t.L (v)", "Long|0|1|HasDef", DisplayName = "a member called through a variable of its class")]
    public async Task AnObjectInParentheses_GivenToAMember_FollowsTheDeclaredTypeOfWhatIsEnclosed(string held, string statement, string expected)
        => await AssertInBothEnginesAsync(held, statement, expected);

    // not recorded in Excel of a Variant that holds an object: what §5.6.6 says of an operand, and what §5.6.9.5 says of a Variant compared with a String.
    [TestMethod]
    [DataRow("h", "w = (v) + 1: t.Got = TypeName(w)", "Long|0|1|HasDef", DisplayName = "an operand")]
    [DataRow("h", "t.Got = ((v) = \"5.0\")", "False|0|1|HasDef", DisplayName = "compared with a String, as text")]
    public async Task AVariantInParentheses_HoldingAnObject_IsAVariantOperand(string held, string statement, string expected)
        => await AssertInBothEnginesAsync(held, statement, expected);
}
