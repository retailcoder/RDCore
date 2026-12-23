using RDCore.SDK.Runtime.Abstract.Execution;

namespace RDCore.Tests.Cli;

/// <summary>
/// MS-VBAL 5.6.9.3: an arithmetic operation on an object is done with the value its default member returns. Where a Variant holds the object, or the default
/// member returns a Variant, the operation has a Variant operand: a result that overflows is given in a wider type.
/// </summary>
[TestClass]
[TestCategory("MS-VBAL 5.6.9.3 Arithmetic Operators")]
public sealed class DefaultMemberOverflowTests
{
    private static readonly (string Name, string Source)[] Classes =
    [
        ("Num", ModuleWorkspace.ClassModule("Num",
            "Private mV As Variant",
            "Public Property Get V() As Variant", "Attribute V.VB_UserMemId = 0", "    V = mV", "End Property",
            "Public Property Let V(ByVal x As Variant)", "Attribute V.VB_UserMemId = 0", "    mV = x", "End Property")),
    ];

    // what `expression` is where the default member of the object is the Integer 32767, its value and its type.
    private static Task<string[]> EvaluateAsync(string expression, VBExecutionEngine engine)
        => ModuleWorkspace.RunAsync(Classes, ModuleWorkspace.StandardModule("Program",
            "Public Sub Main()",
            "    Dim v As Variant, o As Object, h As Num, w As Variant",
            "    Set h = New Num: Set v = h: Set o = h",
            "    h.V = 32767",
            $"    w = {expression}",
            "    Debug.Print TypeName(w)",
            "    Debug.Print w",
            "End Sub"), engine);

    // MS-VBA loses the addition (Excel 16.0.20625: "Variant Integer + 1 Integer 32767 ok"): RD-VBA does not.
    [TestMethod]
    [DataRow(VBExecutionEngine.Interpreter)]
    [DataRow(VBExecutionEngine.Compiled)]
    public async Task AnAddition_ToAnObjectAVariantHolds_ThatOverflows_WidensToALong(VBExecutionEngine engine)
        => CollectionAssert.AreEqual(new[] { "Long", "32768" }, await EvaluateAsync("v + 1", engine));

    // Excel 16.0.20625: "Object Integer + 1 Long 32768 ok; class Integer + 1 Long 32768 ok".
    [TestMethod]
    [DataRow("o + 1", VBExecutionEngine.Interpreter)]
    [DataRow("o + 1", VBExecutionEngine.Compiled)]
    [DataRow("h + 1", VBExecutionEngine.Interpreter)]
    [DataRow("h + 1", VBExecutionEngine.Compiled)]
    public async Task AnAddition_ToAnObjectWhoseDefaultMemberIsAVariant_ThatOverflows_WidensToALong(string expression, VBExecutionEngine engine)
        => CollectionAssert.AreEqual(new[] { "Long", "32768" }, await EvaluateAsync(expression, engine));
}
