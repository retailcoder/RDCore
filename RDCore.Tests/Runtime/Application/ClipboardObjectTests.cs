using NSubstitute;
using RDCore.External.Automation;
using RDCore.External.Forms;
using RDCore.Runtime.LanguageCore.Errors;
using RDCore.Runtime.Support.Host;
using RDCore.SDK.Model.Errors;
using RDCore.SDK.Platform;
using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Runtime;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Workspace;
using RDCore.Tests.Cli;

namespace RDCore.Tests.Runtime.Application;

/// <summary>
/// <c>Clipboard</c>, Visual Basic 6.0's object and RDForms': its text, the formats it takes and refuses, and which projects have the name. The clipboard is
/// one the test keeps, never the machine's.
/// </summary>
[TestClass]
[TestCategory("RD-VBAL 6.6 Clipboard Object")]
public sealed class ClipboardObjectTests
{
    // a form host whose clipboard is a String of its own, which holds a text or nothing.
    private static IFormHost HostOfAClipboard(string? text = null)
    {
        var forms = Substitute.For<IFormHost>();
        forms.ClipboardHasText(Arg.Any<bool>()).Returns(_ => text is not null);
        forms.GetClipboardText(Arg.Any<bool>()).Returns(_ => text);
        forms.When(host => host.SetClipboardText(Arg.Any<string?>(), Arg.Any<bool>())).Do(call => text = call.ArgAt<string?>(0));
        return forms;
    }

    private static string Source(string[] lines) => string.Join("\r\n",
    [
        "Attribute VB_Name = \"Program\"",
        "Option Explicit",
        "Public Sub Main()",
        "    On Error Resume Next",
        .. lines.Select(line => "    " + line),
        "End Sub",
        "",
    ]);

    private static ModuleWorkspace.WorkspaceLibraries Libraries(IFormHost forms, string[] references, bool allowAutomation = true)
        => new(references, RDCore.Tests.Runtime.Libraries.ShippedLibrariesTests.Platform,
            AllowAutomation: allowAutomation, Outside: MachineExternal.World with { Forms = forms });

    // Main, under On Error Resume Next: what it printed. A Visual Basic 6.0 project, or an RD-VBA one that references RDForms.
    private static async Task<string[]> RunAsync(
        IFormHost forms, string[] lines, bool rdForms = false, bool unattended = false, bool allowAutomation = true)
    {
        ExecuteResult? ran = null;
        await ModuleWorkspace.InspectAsync([], Source(lines), (_, result, _) =>
        {
            ran = result;
            return Task.CompletedTask;
        }, libraries: Libraries(forms, rdForms ? ["RDForms"] : [], allowAutomation), language: rdForms ? SupportedLanguages.RDVBA : SupportedLanguages.VB6,
            unattended: unattended);

        Assert.AreEqual(ExecutionOutcome.Completed, ran!.Outcome, $"{ran.ErrorMessage} {string.Join("; ", ran.Diagnostics)}");
        return [.. ran.Output.Select(line => line.Trim())];
    }

    private static void Printed(string[] expected, string[] printed)
        => Assert.IsTrue(expected.SequenceEqual(printed), $"printed [{string.Join(" | ", printed)}], expected [{string.Join(" | ", expected)}]");

    // VB6's rows: what the clipboard says once it is cleared, and once each value is written.
    [TestMethod]
    public async Task Clipboard_KeepsTheTextItIsGiven_AsVB6Does()
        => Printed(
            ["String [] Boolean False", "[] True", "[42] True", "[True] True", "[a] True", "[] False", "0"],
            await RunAsync(HostOfAClipboard("before"),
            [
                "Clipboard.Clear",
                "Debug.Print TypeName(Clipboard.GetText) & \" [\" & Clipboard.GetText & \"] \" & TypeName(Clipboard.GetFormat(1)) & \" \" & Clipboard.GetFormat(1)",
                "Clipboard.SetText \"\"",
                "Debug.Print \"[\" & Clipboard.GetText & \"] \" & Clipboard.GetFormat(vbCFText)",
                "Clipboard.SetText 42",
                "Debug.Print \"[\" & Clipboard.GetText & \"] \" & Clipboard.GetFormat(vbCFText)",
                "Clipboard.SetText True",
                "Debug.Print \"[\" & Clipboard.GetText & \"] \" & Clipboard.GetFormat(vbCFText)",
                "Clipboard.SetText \"a\" & Chr$(0) & \"b\", vbCFText",
                "Debug.Print \"[\" & Clipboard.GetText(vbCFText) & \"] \" & Clipboard.GetFormat(vbCFText)",
                "Clipboard.Clear",
                "Debug.Print \"[\" & Clipboard.GetText & \"] \" & Clipboard.GetFormat(vbCFText)",
                "Debug.Print Err.Number",
            ]));

    // VB6's rows: the error of each format, and the text read, or left as it was by a write that is refused.
    [TestMethod]
    public async Task Clipboard_AFormatThatIsNoText_IsRefusedAsVB6RefusesIt()
        => Printed(
            [
                "0 old 0 new", "0 old 0 new", "0 old 0 new",
                "460 460 old", "460 460 old", "460 460 old", "460 460 old", "460 460 old", "460 460 old", "460 460 old", "460 460 old",
                "6 6 old", "13 13 old", "13 13 old",
            ],
            await RunAsync(HostOfAClipboard(),
            [
                "Dim kind As Variant, got As String, heard As String",
                "For Each kind In Array(1, 1.4, \"1\", 0, 2, 7, -1, 32767, 1.5, Empty, True, 32768, \"bad\", Null)",
                "    Clipboard.SetText \"old\"",
                "    Err.Clear",
                "    got = \"\"",
                "    got = Clipboard.GetText(kind)",
                "    heard = Err.Number & \" \" & got",
                "    Err.Clear",
                "    Clipboard.SetText \"new\", kind",
                "    Debug.Print Trim$(heard) & \" \" & Err.Number & \" \" & Clipboard.GetText",
                "Next",
            ]));

    [TestMethod]
    public async Task Clipboard_GetFormat_IsFalseForANumberThatIsNoKindOfData()
        => Printed(
            ["0 True", "0 False", "0 False", "0 False", "0 False", "0 False", "0 False", "6 None", "13 None", "94 None"],
            await RunAsync(HostOfAClipboard("text"),
            [
                "Dim kind As Variant, answer As Variant",
                "For Each kind In Array(1, 0, 7, -1, 32767, Empty, True, 32768, \"bad\", Null)",
                "    Err.Clear",
                "    answer = \"None\"",
                "    answer = Clipboard.GetFormat(kind)",
                "    Debug.Print Err.Number & \" \" & answer",
                "Next",
            ]));

    // a kind of data that is not implemented is not said to be missing from the clipboard, and nothing is written.
    [TestMethod]
    public async Task Clipboard_TheKindsNotImplemented_Raise438()
        => Printed(
            ["438 438 438 438 438 438 438 438", "438", "438", "438", "438", "text"],
            await RunAsync(HostOfAClipboard("text"),
            [
                "Dim kind As Variant, answer As Variant, heard As String, held As Object",
                "For Each kind In Array(vbCFBitmap, vbCFMetafile, vbCFDIB, vbCFPalette, vbCFEMetafile, vbCFFiles, vbCFRTF, vbCFLink)",
                "    Err.Clear",
                "    answer = Clipboard.GetFormat(kind)",
                "    heard = heard & \" \" & Err.Number",
                "Next",
                "Debug.Print heard",
                "Err.Clear",
                "answer = Clipboard.GetText(vbCFRTF)",
                "Debug.Print Err.Number",
                "Err.Clear",
                "Clipboard.SetText \"rtf\", vbCFRTF",
                "Debug.Print Err.Number",
                "Err.Clear",
                "Set held = Clipboard.GetData",
                "Debug.Print Err.Number",
                "Err.Clear",
                "Clipboard.SetData Nothing",
                "Debug.Print Err.Number",
                "Debug.Print Clipboard.GetText",
            ]));

    // early and late bound, in an environment that allows no automation too.
    [TestMethod]
    public async Task Clipboard_IsOneObject_HoweverItIsNamed()
        => Printed(
            ["Clipboard True True", "late", "0"],
            await RunAsync(HostOfAClipboard(),
            [
                "Dim early As Clipboard, late As Object",
                "Set early = VB.Clipboard",
                "Set late = Clipboard",
                "Debug.Print TypeName(late) & \" \" & (early Is Clipboard) & \" \" & (late Is VB.Global.Clipboard)",
                "late.SetText \"late\"",
                "If late.GetFormat(vbCFText) Then Debug.Print early.GetText",
                "Debug.Print Err.Number",
            ], allowAutomation: false));

    // an RD-VBA project that references RDForms: the same clipboard, as an RDForms.DataObject.
    [TestMethod]
    public async Task Clipboard_OfAProjectWithRDForms_IsADataObject()
        => Printed(
            ["DataObject True", "[] False", "[é] True", "0", "438", "438", "é"],
            await RunAsync(HostOfAClipboard("before"),
            [
                "Dim data As RDForms.DataObject",
                "Set data = Clipboard",
                "Debug.Print TypeName(data) & \" \" & (data Is Clipboard)",
                "data.Clear",
                "Debug.Print \"[\" & Clipboard.GetText & \"] \" & Clipboard.GetFormat(vbCFText)",
                "Clipboard.SetText \"é\"",
                "Debug.Print \"[\" & data.GetText(vbCFText) & \"] \" & data.GetFormat(vbCFText)",
                "Debug.Print Err.Number",
                "Clipboard.SetText \"mine\", \"My format\"",
                "Debug.Print Err.Number",
                "Err.Clear",
                "data.PutInClipboard",
                "Debug.Print Err.Number",
                "Debug.Print Clipboard.GetText",
            ], rdForms: true));

    // a project with neither an RDForms form nor a reference to RDForms keeps the name for its own code.
    [TestMethod]
    [DataRow(false, DisplayName = "without RDForms: not defined")]
    [DataRow(true, DisplayName = "with a reference to RDForms: defined")]
    public async Task Clipboard_OfAnRDVBAProject_IsThereWithRDFormsOnly(bool referencesRDForms)
    {
        var errors = await ModuleWorkspace.LoadErrorsAsync([], Source(["Debug.Print Clipboard.GetText"]),
            Libraries(HostOfAClipboard(), referencesRDForms ? ["RDForms"] : []), SupportedLanguages.RDVBA);

        Assert.AreEqual(!referencesRDForms, errors.Any(error => error.Contains(VBCompileErrorInfo.GetErrorString(VBCompileErrorId.VariableNotDefined))),
            string.Join("; ", errors));
    }

    [TestMethod]
    [DataRow(false, DisplayName = "attended")]
    [DataRow(true, DisplayName = "unattended")]
    public async Task Clipboard_TellsTheHostWhetherTheProgramRunsUnattended(bool unattended)
    {
        var forms = HostOfAClipboard();

        Printed(["x True"], await RunAsync(forms,
            ["Clipboard.SetText \"x\"", "Debug.Print Clipboard.GetText & \" \" & Clipboard.GetFormat(vbCFText)"], unattended: unattended));

        forms.Received().SetClipboardText("x", unattended);
        forms.Received().GetClipboardText(unattended);
        forms.Received().ClipboardHasText(unattended);
        forms.DidNotReceive().SetClipboardText(Arg.Any<string?>(), !unattended);
        forms.DidNotReceive().GetClipboardText(!unattended);
        forms.DidNotReceive().ClipboardHasText(!unattended);
    }

    private static readonly string[] EachMember =
    [
        "Dim answer As Variant",
        "answer = Clipboard.GetText",
        "Debug.Print Err.Number & \" \" & Err.Description",
        "Err.Clear",
        "answer = Clipboard.GetFormat(vbCFText)",
        "Debug.Print Err.Number",
        "Err.Clear",
        "Clipboard.SetText \"x\"",
        "Debug.Print Err.Number",
        "Err.Clear",
        "Clipboard.Clear",
        "Debug.Print Err.Number",
    ];

    [TestMethod]
    public async Task Clipboard_AnotherProgramHolds_Raises521()
    {
        var forms = Substitute.For<IFormHost>();
        var busy = new AutomationException(IFormHost.ClipboardBusy, "busy");
        forms.ClipboardHasText(Arg.Any<bool>()).Returns(_ => throw busy);
        forms.GetClipboardText(Arg.Any<bool>()).Returns(_ => throw busy);
        forms.When(host => host.SetClipboardText(Arg.Any<string?>(), Arg.Any<bool>())).Do(_ => throw busy);

        Printed([$"521 {VBRuntimeErrorInfo.GetErrorString(VBRuntimeErrorId.CantOpenClipboard)}", "521", "521", "521"], await RunAsync(forms, EachMember));
        Assert.AreNotEqual(VBRuntimeErrorInfo.GetErrorString(VBRuntimeErrorId.ApplicationDefinedOrObjectDefinedError),
            VBRuntimeErrorInfo.GetErrorString(VBRuntimeErrorId.CantOpenClipboard), "the error has a description of its own");
    }

    // a host with no RDForms.
    [TestMethod]
    public async Task Clipboard_WithNoRDForms_Raises429()
        => Printed(
            [$"429 {VBRuntimeErrorInfo.GetErrorString(VBRuntimeErrorId.ActiveXComponentCantCreateObject)}", "429", "429", "429"],
            await RunAsync(UnavailableFormHost.Instance, EachMember));
}
