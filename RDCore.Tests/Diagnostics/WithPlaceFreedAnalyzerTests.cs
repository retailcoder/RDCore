using OmniSharp.Extensions.LanguageServer.Protocol.Models;
using RDCore.Diagnostics;
using RDCore.Diagnostics.Analyzers;
using RDCore.Diagnostics.Model;
using RDCore.Parsing;
using RDCore.SDK.Extensibility.Diagnostics;
using RDCore.Tests.Cli;

namespace RDCore.Tests.Diagnostics;

/// <summary>
/// <c>RDC11055</c>: a statement inside a <c>With</c> block that frees or replaces the dynamic array the block's place is in, where MS-VBA raises no
/// error 10 and keeps reading the memory it has freed (observed in Excel): a Warning on the statement, and none where MS-VBA raises 10.
/// </summary>
[TestClass]
public sealed class WithPlaceFreedAnalyzerTests
{
    private static async Task<(AnalyzerFinding[] Findings, string[] Lines)> FindingsAsync(params string[] body)
    {
        var program = string.Join("\r\n", [
            "Attribute VB_Name = \"Program\"",
            "Option Explicit",
            "Private Type Pair",
            "    X As Long",
            "    Y As Long",
            "End Type",
            "Private Type Row",
            "    N As Long",
            "    Dyn() As Pair",
            "    Fix(1) As Pair",
            "End Type",
            "Private f(1) As Row",
            "Public Sub Main()",
            "    Dim a() As Row, b() As Row, c() As Row, d As Row, e As Row, r As Row, f(1) As Row, g(1) As Row",
            .. body,
            "End Sub",
            ""]);
        var payload = await ModuleWorkspace.SemanticsAsync([], program);
        var model = payload.Modules.Single(module => module.Module.Fragment.TrimStart('#') == "Program");
        var uri = new Uri(Path.Combine(ModuleWorkspace.Root, "Program.bas"));
        return ([.. new WithPlaceFreedAnalyzer().Analyze(new ModuleAnalysisContext(uri, new ModuleParser().Parse(uri, program), model))
            .OrderBy(finding => finding.Range.Start)], program.Split("\r\n"));
    }

    // the Excel rows: with-lock-extras (Nested, items 3 and 4's block) and with-nested-dynamic-lock (NestedDyn, RecordVar, FixedOuter).
    [TestMethod]
    [DataRow(new[] { "    With f(0)", "        With .Dyn(1)", "            Erase f", "        End With", "    End With" }, "Erase f",
        DisplayName = "Erase of a fixed array, in a block on a field of its element nested in a block on the element")]
    [DataRow(new[] { "    With a(0).Dyn(1)", "        a(0) = r", "    End With" }, "a(0) = r",
        DisplayName = "an element of a dynamic array let a record, in a block on its Dyn(1)")]
    [DataRow(new[] { "    With d.Dyn(0)", "        d = r", "    End With" }, "d = r", DisplayName = "a record variable let a record, in a block on its Dyn(0)")]
    [DataRow(new[] { "    With f(0).Dyn(1)", "        f(0) = r", "    End With" }, "f(0) = r",
        DisplayName = "an element of a fixed array let a record, in a block on its Dyn(1)")]
    [DataRow(new[] { "    With f(0)", "        With .Dyn(1)", "            If d.N = 0 Then Erase f", "        End With", "    End With" }, "Erase f",
        DisplayName = "Erase in a block of the inner block")]
    public async Task AStatementThatFreesThePlaceOfTheBlock_IsAWarning(string[] body, string statement)
    {
        var (findings, lines) = await FindingsAsync(body);

        var finding = Assert.ContainsSingle(findings);
        Assert.AreEqual(RDCoreDiagnosticId.WithPlaceFreedInsideTheBlock.ToCode(), finding.Code);
        Assert.AreEqual(DiagnosticSeverity.Warning, finding.Severity);
        Assert.AreEqual(RDCoreDiagnosticsResources.WithPlaceFreedInsideTheBlock_Message, finding.Message);
        var line = lines[finding.Range.Start.Line];
        Assert.AreEqual(line.IndexOf(statement, StringComparison.Ordinal), finding.Range.Start.Character, "on the statement");
    }

    [TestMethod]
    [DataRow(new[] { "    With f(0).Dyn(1)", "        Erase f", "    End With" }, DisplayName = "one block on f(0).Dyn(1): MS-VBA raises 10 at Erase f")]
    [DataRow(new[] { "    With a(0).Dyn(1)", "        a = b", "    End With" }, DisplayName = "a dynamic array let another: MS-VBA raises 10")]
    [DataRow(new[] { "    With a(0).Dyn(1)", "        Erase a", "    End With" }, DisplayName = "a dynamic array erased: MS-VBA raises 10")]
    [DataRow(new[] { "    With a(0).Dyn(1)", "        a(1) = r", "    End With" }, DisplayName = "another element than the block's")]
    [DataRow(new[] { "    With d.Dyn(0)", "        e = r", "    End With" }, DisplayName = "another record than the block's")]
    [DataRow(new[] { "    With f(0)", "        With .Dyn(1)", "        End With", "        Erase f", "    End With" },
        DisplayName = "after the inner block's End With")]
    [DataRow(new[] { "    With f(0)", "        With .Dyn(1)", "        End With", "    End With", "    Erase f" }, DisplayName = "after both blocks")]
    [DataRow(new[] { "    With f(0)", "        With .Dyn(1)", "            Erase g", "        End With", "    End With" }, DisplayName = "another fixed array")]
    [DataRow(new[] { "    With f(0)", "        With .Fix(1)", "            Erase f", "        End With", "    End With" },
        DisplayName = "a block on a fixed array field: nothing is freed under it")]
    [DataRow(new[] { "    Erase f", "    a(0) = r", "    d = r", "    f(0) = r" }, DisplayName = "no block")]
    [DataRow(new[] { "    With a(0).Dyn(1)", "        ReDim Preserve a(0).Dyn(3)", "    End With" }, DisplayName = "a ReDim: MS-VBA raises 10 there")]
    public async Task AnyOtherStatement_IsNotReported(string[] body)
    {
        var (findings, _) = await FindingsAsync(body);

        Assert.IsEmpty(findings);
    }

    // the block is on the module's array, which the qualified name reaches, and the Erase is of the local that has the same name: another array.
    [TestMethod]
    public async Task AnEraseOfALocalThatHasTheNameOfTheModuleArrayTheBlockIsOn_IsNotReported()
    {
        var (findings, _) = await FindingsAsync("    With Program.f(0)", "        With .Dyn(1)", "            Erase f", "        End With", "    End With");

        Assert.IsEmpty(findings);
    }
}
