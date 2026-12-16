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
            "Public Sub Init()", "    Set I = New Thing", "End Sub",
            "Public Sub Go()", "    Me.I.V = 7", "End Sub")),
    ];

    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter, "c.I.V = 7")]
    [DataRow(VBExecutionEngine.Compiled, "c.I.V = 7")]
    [DataRow(VBExecutionEngine.Interpreter, "With c: .I.V = 7: End With")]
    [DataRow(VBExecutionEngine.Compiled, "With c: .I.V = 7: End With")]
    [DataRow(VBExecutionEngine.Interpreter, "c.Go")]
    [DataRow(VBExecutionEngine.Compiled, "c.Go")]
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
}
