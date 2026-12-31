using NSubstitute;
using RDCore.External.Automation;
using RDCore.External.Forms;
using RDCore.External.Forms.RDForms;
using RDCore.Forms.Xaml;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Runtime.Stdole;
using RDCore.SDK.Workspace;
using RDCore.SDK.Workspace.Forms;
using RDCore.Tests.Cli;
using RDCore.Tests.Runtime.Pictures;
using RDCore.Tests.Workspace.Forms;
using System.Globalization;

namespace RDCore.Tests.External;

/// <summary>
/// The items of a form's <c>Controls</c>, on each kind of form that RDForms hosts: a value given to one without <c>Set</c> goes to its default member
/// (<strong>MS-VBAL §5.4.3.8</strong>), and one that is removed takes what the form held for it.
/// </summary>
[TestClass]
public sealed class ControlsItemsInRDFormsTests
{
    private const string FormName = "View";

    // Text1, CheckBox1, and Nobody, which has no default member: a control array on the VB6 form, an ImageList on the RDForms form.
    private const string VisualBasicDesigner =
        "VERSION 5.00\r\nBegin VB.Form View \r\n   Caption         =   \"View\"\r\n   ClientHeight    =   3195\r\n   ClientWidth     =   4680\r\n"
        + "   Begin VB.TextBox Text1 \r\n      TabIndex        =   0\r\n   End\r\n"
        + "   Begin VB.CheckBox CheckBox1 \r\n      TabIndex        =   1\r\n   End\r\n"
        + "   Begin VB.TextBox Nobody \r\n      Index           =   0\r\n      TabIndex        =   2\r\n   End\r\n"
        + "End\r\nAttribute VB_Name = \"View\"\r\nAttribute VB_PredeclaredId = True\r\n";

    internal const string RDFormsDesigner =
        "<Form xmlns=\"https://rubberduckvba.ca/schemas/rdforms\" FormatVersion=\"2\" Name=\"View\" Caption=\"View\">\n"
        + "  <TextBox Name=\"Text1\" Left=\"8\" Top=\"8\" Width=\"81\" Height=\"20\" TabIndex=\"0\" />\n"
        + "  <CheckBox Name=\"CheckBox1\" Left=\"8\" Top=\"40\" Width=\"81\" Height=\"20\" TabIndex=\"1\" />\n"
        + "  <ImageList Name=\"Nobody\" />\n"
        + "</Form>\n";

    // the form of a kind, with its code, and the project's libraries and language. A UserForm's controls are added, in the order of the others'.
    internal static ((string, string, FormDescriptor) Form, ModuleWorkspace.WorkspaceLibraries Libraries, SupportedLanguage? Language) Of(
        FormDesignerKind kind, params string[] code)
    {
        if (kind == FormDesignerKind.MSForms)
        {
            return (UserFormInRDFormsTests.View(FormName, code), UserFormInRDFormsTests.Libraries, null);
        }

        var written = string.Join("\r\n", ["Option Explicit", .. code, ""]);
        var libraries = new ModuleWorkspace.WorkspaceLibraries([], VisualBasicFormLifecycleTests.Shipped, Outside: VisualBasicFormLifecycleTests.RDFormsWorld());
        return kind == FormDesignerKind.VisualBasic6
            ? ((FormName, VisualBasicDesigner + written, FormDesigner.Read(VisualBasicDesigner)!), libraries, SupportedLanguages.VB6)
            : ((FormName, "Attribute VB_Name = \"View\"\r\nAttribute VB_PredeclaredId = True\r\n" + written, FormXamlDocumentReader.DescriptorOf(RDFormsDesigner)),
                libraries, SupportedLanguages.VB6);
    }

    [TestMethod]
    [DataRow(FormDesignerKind.MSForms, VBExecutionEngine.Compiled)]
    [DataRow(FormDesignerKind.MSForms, VBExecutionEngine.Interpreter)]
    [DataRow(FormDesignerKind.VisualBasic6, VBExecutionEngine.Compiled)]
    [DataRow(FormDesignerKind.VisualBasic6, VBExecutionEngine.Interpreter)]
    [DataRow(FormDesignerKind.RDForms, VBExecutionEngine.Compiled)]
    [DataRow(FormDesignerKind.RDForms, VBExecutionEngine.Interpreter)]
    public async Task AValueGivenToAControl_ThroughItsForm_IsItsDefaultMembers(FormDesignerKind kind, VBExecutionEngine engine)
    {
        var (added, first, box) = kind == FormDesignerKind.MSForms
            ? ("Me.Controls.Add \"Forms.TextBox.1\", \"Text1\": Me.Controls.Add \"Forms.CheckBox.1\", \"CheckBox1\": Me.Controls.Add \"Forms.Image.1\", \"Nobody\"",
                "Me.Controls.Count - 3", "True")
            : ("", "0", kind == FormDesignerKind.VisualBasic6 ? "vbChecked" : "True");
        var (form, libraries, language) = Of(kind,
            "Public Sub Give()", "    Dim i As Long, late As Object", $"    {added}",
            "    i = 1: Me.Controls(\"Text\" & i) = \"by name\": Debug.Print Me.Controls(\"Text1\")",
            $"    Me.Controls({first}) = \"by index\": Debug.Print Me.Controls(\"Text1\")",
            "    Me!Text1 = \"by bang\": Debug.Print Me!Text1",
            "    Me.Controls.Item(\"Text1\") = \"by Item\": Debug.Print Me!Text1",
            "    Set late = Me: late.Controls(\"Text1\") = \"late\": Debug.Print late.Controls(\"Text1\")",
            "    late!Text1 = \"late bang\": Debug.Print Me!Text1",
            "    Set late = Me.Controls: late(\"Text1\") = \"\": Debug.Print Len(Me!Text1)",
            $"    Me.Controls(\"CheckBox1\") = {box}: Debug.Print Me.Controls(\"CheckBox1\").Value = {box}",
            "    On Error Resume Next",
            "    Me.Controls(\"Nobody\") = \"a\": Debug.Print Err.Number",
            "End Sub");
        string[] printed = [];
        await ModuleWorkspace.InspectAsync([], UserFormInRDFormsTests.Program("View.Give", "Unload View"), (_, result, _) =>
        {
            printed = [.. result.Output.Select(line => line.Trim()), .. result.ErrorMessage is { Length: > 0 } message ? new[] { message } : []];
            return Task.CompletedTask;
        }, libraries: libraries, language: language, engine: engine, forms: [form]);

        Assert.AreEqual("by name | by index | by bang | by Item | late | late bang | 0 | True | 438", string.Join(" | ", printed));
    }

    // an element of a control array, late bound through its form and through the array.
    [TestMethod]
    public void AValueGivenToAnElementOfAControlArray_IsItsDefaultMembers()
    {
        var host = new RDFormsFormHost(new RDFormsAutomationServer(RDFormsPlatform.Headless));
        var form = host.Create(new FormDefinition(FormName, ReadOnlyMemory<byte>.Empty) { Kind = FormDesignerKind.VisualBasic6, DesignerText = VisualBasicDesigner });
        try
        {
            Let(host, form, "Nobody", (short)0, "through the form");
            Assert.AreEqual("through the form", Read());

            Let(host, Get(host, form, "Nobody")!, "[DISPID=0]", (short)0, "through the array");
            Assert.AreEqual("through the array", Read());
        }
        finally
        {
            host.Destroy(form);
        }

        object? Read() => Get(host, Get(host, form, "Nobody", (short)0)!, "Text");
    }

    // a program that adds and removes controls would keep every picture and font it gave them, for as long as the form is there.
    [TestMethod]
    [DataRow(FormDesignerKind.MSForms, "Forms.Image.1", "Picture")]
    [DataRow(FormDesignerKind.MSForms, "Forms.TextBox.1", "Font")]
    [DataRow(FormDesignerKind.RDForms, "RDForms.Image", "Picture")]
    [DataRow(FormDesignerKind.RDForms, "RDForms.TextBox", "Font")]
    public void AControlThatIsRemoved_LetsGoOfWhatTheProgramGaveIt(FormDesignerKind kind, string progId, string property)
    {
        var session = Substitute.For<ISessionObjectHost>();
        var given = new SessionObjectReference("given", session)
        {
            Picture = property == "Picture" ? new SessionPicture(TestPictureFiles.Gif(7, 5), 7, 5, IsNew: false) : null,
            Font = property == "Font" ? SessionFont.Of(new StdFontObject()) : null,
        };
        var host = new RDFormsFormHost(new RDFormsAutomationServer(RDFormsPlatform.Headless));
        var form = host.Create(kind == FormDesignerKind.MSForms
            ? new FormDefinition(FormName, UnattendedRunTests.Fixture("AllControls.storage"))
            : new FormDefinition(FormName, ReadOnlyMemory<byte>.Empty) { Kind = kind, DesignerText = RDFormsDesigner });
        try
        {
            var controls = Get(host, form, "Controls")!;
            var added = host.Server.Invoke(controls, "Add", AutomationInvocation.Method, [progId, "Added"], [false, false], CultureInfo.InvariantCulture)!;
            _ = host.Server.Invoke(added, property, AutomationInvocation.Set, [given], [false], CultureInfo.InvariantCulture);
            session.DidNotReceive().Release("given", Arg.Any<int>());

            _ = host.Server.Invoke(controls, "Remove", AutomationInvocation.Method, ["Added"], [false], CultureInfo.InvariantCulture);

            session.Received(1).Release("given", 1);
        }
        finally
        {
            host.Destroy(form);
        }
    }

    private static object? Get(RDFormsFormHost host, object target, string member, params object?[] arguments)
        => host.Server.Invoke(target, member, AutomationInvocation.Get, arguments, new bool[arguments.Length], CultureInfo.InvariantCulture);

    private static void Let(RDFormsFormHost host, object target, string member, params object?[] arguments)
        => host.Server.Invoke(target, member, AutomationInvocation.Let, arguments, new bool[arguments.Length], CultureInfo.InvariantCulture);
}
