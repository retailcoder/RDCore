using RDCore.Tests.Cli;

namespace RDCore.Tests.Semantics.Flow;

/// <summary>
/// Whether a procedure leaves errors unhandled: the host states it of every procedure when it loads the code, a handler or not.
/// </summary>
[TestClass]
[TestCategory("RD-VBAL 5.0.3 Semantic Analysis")]
public sealed class UnhandledErrorsAnalysisTests
{
    [TestMethod]
    [DataRow("    Debug.Print 1", true, DisplayName = "no On Error")]
    [DataRow("    On Error Resume Next\r\n    Debug.Print 1", false, DisplayName = "On Error Resume Next")]
    public async Task TheFact_IsStatedOfAnyProcedure(string body, bool expected)
    {
        var program = ModuleWorkspace.StandardModule("Program", "Option Explicit", "Public Sub Work()", body, "End Sub");

        var payload = await ModuleWorkspace.SemanticsAsync([], program);

        Assert.AreEqual(expected, payload.Modules.Single().Procedures.Single().LeavesErrorsUnhandled);
    }
}
