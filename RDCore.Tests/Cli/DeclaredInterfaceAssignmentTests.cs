using RDCore.SDK.Runtime.Abstract.Execution;
using static RDCore.Tests.Cli.ModuleWorkspace;

namespace RDCore.Tests.Cli;

/// <summary>
/// A member of an object is a member of the interface the expression it is reached through is declared as (MS-VBAL §5.3.1.9), whether that expression
/// is a variable, a member of a <c>With</c> block's target or a member of <c>Me</c>.
/// </summary>
[TestClass]
public sealed class DeclaredInterfaceAssignmentTests
{
    private static readonly (string Name, string Source)[] Classes =
    [
        ("IThing", ClassModule("IThing", "Public Property Let V(ByVal x As Long)", "End Property")),
        ("Thing", ClassModule("Thing",
            "Implements IThing",
            "Private Property Let IThing_V(ByVal x As Long)", "    Debug.Print \"interface\"", "End Property",
            "Public Property Let V(ByVal x As Long)", "    Debug.Print \"own\"", "End Property")),
        ("Holder", ClassModule("Holder",
            "Public I As IThing",
            "Public H As Holder",
            "Public Sub Init()", "    Set I = New Thing", "    Set H = Me", "End Sub",
            "Public Sub Go()", "    Me.I.V = 7", "End Sub")),
    ];

    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter, "c.I.V = 7")]
    [DataRow(VBExecutionEngine.Compiled, "c.I.V = 7")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: .I.V = 7: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: .I.V = 7: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "c.Go")]
    [DataRow(VBExecutionEngine.Compiled, "c.Go")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: With .I: .V = 7: End With: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: With .I: .V = 7: End With: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: With .H: .I.V = 7: End With: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: With .H: .I.V = 7: End With: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: With .H: With .I: .V = 7: End With: End With: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: With .H: With .I: .V = 7: End With: End With: End With")]
    public async Task AValueAssignedToAMemberOfAnInterfaceExpression_IsAssignedToTheInterfacesMember(VBExecutionEngine engine, string statement)
    {
        if (engine is VBExecutionEngine.Compiled)
        {
            CompiledExecutionTests.RequirePayloads();
        }

        var output = await RunAsync(Classes,
            $"Attribute VB_Name = \"Program\"\r\nPublic Sub Main()\r\nDim c As New Holder\r\nc.Init\r\n{statement}\r\nEnd Sub\r\n", engine);

        CollectionAssert.AreEqual(new[] { "interface" }, output.Select(line => line.Trim()).ToArray());
    }

    private static readonly (string Name, string Source)[] LateClasses =
    [
        ("Plain", ClassModule("Plain", "Public Property Get P() As Long", "    P = 5", "End Property")),
        ("Holder", ClassModule("Holder",
            "Public O As Object",
            "Public H As Holder",
            "Public Sub Init()", "    Set O = New Plain", "    Set H = Me", "End Sub",
            "Public Sub Go()", "    Dim x As Variant", "    On Error Resume Next", "    x = Me.O.P(1)", "    Debug.Print Err.Number", "End Sub")),
    ];

    // an argument list after a member that takes none, called through an expression declared Object, is refused by the object as a late-bound call
    // (error 451, RD-VBAL 2.6.3), whichever way the Object expression is written.
    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter, "x = c.O.P(1)")]
    [DataRow(VBExecutionEngine.Compiled, "x = c.O.P(1)")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: x = .O.P(1): End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: x = .O.P(1): End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: With .O: x = .P(1): End With: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: With .O: x = .P(1): End With: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: With .H: With .O: x = .P(1): End With: End With: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: With .H: With .O: x = .P(1): End With: End With: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "c.Go")]
    [DataRow(VBExecutionEngine.Compiled, "c.Go")]
    public async Task AnArgumentListAfterAMemberThatTakesNone_CalledThroughAnObjectExpression_IsError451(VBExecutionEngine engine, string statement)
    {
        if (engine is VBExecutionEngine.Compiled)
        {
            CompiledExecutionTests.RequirePayloads();
        }

        var output = await RunAsync(LateClasses,
            $"Attribute VB_Name = \"Program\"\r\nPublic Sub Main()\r\nDim c As New Holder, x As Variant\r\nc.Init\r\nOn Error Resume Next\r\n{statement}\r\nDebug.Print Err.Number\r\nEnd Sub\r\n", engine);

        Assert.AreEqual("451", output.First().Trim());
    }
}
