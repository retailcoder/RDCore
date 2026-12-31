using RDCore.External;
using RDCore.External.Native;
using RDCore.External.Windows.Automation;
using RDCore.External.Windows.Forms;
using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Runtime.Libraries;
using RDCore.SDK.Workspace.Forms;
using RDCore.Tests.Cli;
using RDCore.Tests.External;
using RDCore.Tests.Runtime.Libraries;
using System.Runtime.Versioning;
using System.Text;

namespace RDCore.Tests.Workspace.Forms;

/// <summary>
/// A program's forms, hosted: the members a form's designer declares reach the form host - <c>Show</c>, <c>Hide</c>, <c>Visible</c>, <c>Caption</c> - or the
/// Microsoft Forms form it creates the first time the program uses the form, whose controls are objects of the automation server like any other. In the process, on
/// one apartment, and through an external host, as <c>rdc</c> runs a program. Each row expects what MS-VBA does, and runs twice: on Microsoft Forms, which is
/// inconclusive on a machine without it, and on RDForms, headless, on any platform.
/// </summary>
[TestClass]
[TestCategory("MSForms")]
[DoNotParallelize]
public sealed class FormHostingTests
{
    // a cap on a hang, not a budget: each wait is on the event itself, which a loaded machine brings as late as it does.
    internal static readonly TimeSpan SafetyCap = TimeSpan.FromMinutes(5);

    // Microsoft Forms 2.0 as the platform ships it (`rdc export-library` of FM20.DLL): every control a real form has is one of its classes.
    internal static ILibrarySource Shipped => ShippedLibrariesTests.Platform;

    internal static void RequireMicrosoftForms()
    {
        if (!OperatingSystem.IsWindows() || Type.GetTypeFromProgID("Forms.Form.1") is null)
        {
            Assert.Inconclusive("Microsoft Forms 2.0 is not installed on this machine.");
        }
    }

    // the servers and the form host of the test's own, on one apartment, as the external host composes them.
    [SupportedOSPlatform("windows")]
    internal static (ExternalWorld World, ComApartment Apartment) InProcess()
    {
        var apartment = new ComApartment();
        return (new ExternalWorld(new ComAutomationServer(apartment), UnavailableNativeLibraryHost.Instance) { Forms = new WindowsFormHost(apartment) }, apartment);
    }

    internal static byte[] Fixture(string fileName)
    {
        var assembly = typeof(FormHostingTests).Assembly;
        var name = assembly.GetManifestResourceNames().Single(resource => resource.EndsWith($".Fixtures.{fileName}", StringComparison.Ordinal));
        using var stream = assembly.GetManifestResourceStream(name)!;
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    // MVVM's ExampleView - its designer, AmountBox and all - with no code behind it: the header and the attributes of the module, and nothing of MVVM.
    internal static (string Name, string Source, FormDescriptor Designer) ExampleView(params string[] code)
    {
        // the fixture's lines end as the checkout says.
        var frm = Encoding.UTF8.GetString(Fixture("ExampleView.frm")).ReplaceLineEndings("\r\n");
        var lines = frm.Split("\r\n");
        var header = string.Join("\r\n", lines.Take(Array.FindLastIndex(lines, line => line.StartsWith("Attribute VB_", StringComparison.Ordinal)) + 1));
        return ("ExampleView", header + "\r\nOption Explicit\r\n" + string.Join("\r\n", code) + "\r\n", FormDesigner.Read(frm, Fixture("ExampleView.frx"))!);
    }

    private static Task<string[]> RunWithCodeAsync(ExternalWorld world, string[] code, params string[] body)
        => ModuleWorkspace.RunAsync([], Program(body), new ModuleWorkspace.WorkspaceLibraries(["MSForms"], Shipped, Outside: world), [ExampleView(code)]);

    // the form's code, handling the events of a control and of the form
    private static readonly string[] Handlers =
    [
        "Private Sub AmountBox_Change()", "    Debug.Print \"changed to \"; AmountBox.Text", "End Sub",
        "Private Sub UserForm_Click()", "    Debug.Print \"form clicked\"", "End Sub",
    ];

    private static readonly string[] Resizes = ["Private Sub UserForm_Resize()", "    Debug.Print \"Resize\"", "End Sub"];

    private static string Program(params string[] body)
        => $"Attribute VB_Name = \"Program\"\r\nPublic Sub Main()\r\n{string.Join("\r\n", body)}\r\nEnd Sub\r\n";

    private static Task<string[]> RunAsync(ExternalWorld world, params string[] body)
        => ModuleWorkspace.RunAsync([], Program(body), new ModuleWorkspace.WorkspaceLibraries(["MSForms"], Shipped, Outside: world), [ExampleView()]);

    [TestMethod]
    [HostedRow]
    public async Task AFormsCaption_IsItsDesignersUntilTheProgramSetsIt(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);

        var printed = await RunAsync(hosting.World,
            "Debug.Print ExampleView.Caption",
            "ExampleView.Caption = \"Changed\"",
            "Debug.Print ExampleView.Caption",
            "Debug.Print ExampleView.Name");

        CollectionAssert.AreEqual(new[] { "ExampleView", "Changed", "ExampleView" }, printed);
    }

    // the form object's Left, Top, Width and Height are its window's, which the form host has: a Single, as in Excel, read and written without an error.
    [TestMethod]
    [HostedRow]
    public Task AFormsLeftTopWidthAndHeight_AreItsWindows(UserFormHost host) => AFormsLeftTopWidthAndHeight_AreItsWindowsAsync(host, false);

    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public Task AFormsLeftTopWidthAndHeight_AreItsWindows_ThroughAnExternalHost(UserFormHost host) => AFormsLeftTopWidthAndHeight_AreItsWindowsAsync(host, true);

    private async Task AFormsLeftTopWidthAndHeight_AreItsWindowsAsync(UserFormHost host, bool external)
    {
        using var hosting = HostedUserForms.On(host, external);

        var printed = await RunAsync(hosting.World,
            "Debug.Print TypeName(ExampleView.Left)",
            "On Error Resume Next",
            "ExampleView.Width = ExampleView.Width + 30",
            "ExampleView.Height = ExampleView.Height + 20",
            "ExampleView.Left = ExampleView.Left",
            "ExampleView.Top = ExampleView.Top",
            "Debug.Print Err.Number");

        CollectionAssert.AreEqual(new[] { "Single", "0" }, printed, string.Join(" | ", printed));
    }

    [TestMethod]
    [HostedRow]
    public async Task AModelessForm_IsShown_AndHidden(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);

        var printed = await RunAsync(hosting.World,
            "Debug.Print ExampleView.Visible",
            "ExampleView.Show vbModeless",
            "Debug.Print ExampleView.Visible",
            "ExampleView.Hide",
            "Debug.Print ExampleView.Visible");

        CollectionAssert.AreEqual(new[] { "False", "True", "False" }, printed);
    }

    [TestMethod]
    [HostedRow]
    public async Task AControl_IsAnObjectOfTheForm_WhoseMembersAreCalled(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);

        // AmountBox's text is "", as MVVM's designer saved it and MS-VBA reads it (observed in Excel) - Microsoft Forms returns it as a null String.
        var printed = await RunAsync(hosting.World,
            "Debug.Print ExampleView.InsideWidth > 0",
            "Debug.Print TypeName(ExampleView.AmountBox), \"[\" & ExampleView.AmountBox.Text & \"]\"",
            "ExampleView.AmountBox.Text = \"42\"",
            "Debug.Print ExampleView.AmountBox.Text");

        CollectionAssert.AreEqual(new[] { "True", "TextBox       []", "42" }, printed, string.Join(" | ", printed));
    }

    [TestMethod]
    [HostedRow]
    public async Task AModalForm_IsWaitedFor_UntilItsCloseButtonIsClicked(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);
        var caption = $"ExampleView {Guid.NewGuid():N}";

        // the form says when it is closed: the line after Show comes after it, as Show waits for a modal form, as the designer's ShowModal says it is.
        string[] code = ["Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)", "    Debug.Print \"closing\"", "End Sub"];
        var running = RunWithCodeAsync(hosting.World, code,
            $"ExampleView.Caption = \"{caption}\"",
            "ExampleView.Show",
            "Debug.Print \"shown, and closed\"");

        await hosting.ClickCloseButtonAsync(caption);
        CollectionAssert.AreEqual(new[] { "closing", "shown, and closed" }, await running.WaitAsync(SafetyCap));
    }

    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public async Task AForm_ThroughAnExternalHost_IsHostedThere(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host, external: true);

        var printed = await RunAsync(hosting.World,
            "ExampleView.Caption = \"Remote\"",
            "Debug.Print ExampleView.Caption",
            "ExampleView.Show vbModeless",
            "Debug.Print ExampleView.Visible",
            "ExampleView.AmountBox.Text = \"7\"",
            "Debug.Print ExampleView.AmountBox.Text",
            "ExampleView.Hide",
            "Debug.Print ExampleView.Visible");

        CollectionAssert.AreEqual(new[] { "Remote", "True", "7", "False" }, printed);
    }

    // Observed in Excel: an unloaded form's window is gone; the default instance is made again, with its designer's caption, and a form an Unload leaves is one
    // whose designer's members fail, as MS-VBA's do (-2147418105).
    [TestMethod]
    [HostedRow]
    public async Task AnUnloadedForm_IsGoneWithItsWindow(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);
        var caption = $"ExampleView {Guid.NewGuid():N}";

        var printed = await RunAsync(hosting.World,
            $"ExampleView.Caption = \"{caption}\"",
            "ExampleView.Show vbModeless",
            "Unload ExampleView",
            "Debug.Print ExampleView.Caption; ExampleView.Visible",
            "Dim f As ExampleView",
            "Set f = New ExampleView",
            "f.Caption = \"Another\"",
            "Unload f",
            "On Error Resume Next",
            "Debug.Print f.Caption",
            "Debug.Print Err.Number");

        // the statement that failed under On Error Resume Next prints nothing at all (L51).
        CollectionAssert.AreEqual(new[] { "ExampleViewFalse", "-2147418105" }, printed, string.Join(" | ", printed));
        Assert.IsFalse(hosting.HasWindow(caption), "the unloaded form's window is destroyed");
    }

    // a program that loads a UserForm, lets its state change, closes it, then asks its default instance for that state, as a smart-UI program does (MS-VBA):
    // Hide keeps the form, its controls' state and its variables; Unload lets the default instance go, unlike a Visual Basic 6.0 form's, so the next reference
    // makes another, with a second Initialize, its designer's controls and fresh variables, while a variable that held the first holds it still.
    [TestMethod]
    [HostedRow]
    public async Task AUserFormsDefaultInstance_KeepsItsStateWhileHidden_AndIsANewOneAfterUnload(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);
        string[] code = ["Public Answer As String",
            "Private Sub UserForm_Initialize()", "    Debug.Print \"Initialize\"", "End Sub",
            "Private Sub UserForm_Terminate()", "    Debug.Print \"Terminate\"", "End Sub"];

        var printed = await RunWithCodeAsync(hosting.World, code,
            "Load ExampleView",
            "ExampleView.AmountBox.Text = \"typed\"",
            "ExampleView.Answer = \"ok\"",
            "ExampleView.Hide",
            "Debug.Print ExampleView.AmountBox.Text & \"/\" & ExampleView.Answer",
            "Dim f As ExampleView",
            "Set f = ExampleView",
            "Debug.Print f Is ExampleView",
            "Unload ExampleView",
            "Debug.Print \"[\" & ExampleView.Answer & \"]\"",
            "Debug.Print \"[\" & ExampleView.AmountBox.Text & \"]\"",
            "Debug.Print f Is ExampleView",
            "Debug.Print f.Answer",
            "Unload ExampleView",
            "Debug.Print \"end\"");

        CollectionAssert.AreEqual(new[] { "Initialize", "typed/ok", "True", "Terminate", "Initialize", "[]", "[]", "False", "ok", "Terminate", "end" },
            printed, string.Join(" | ", printed));
    }

    // a control raises its event inside the call that made it - Change while its Text is assigned - and the handler the form's code has for it runs then, inside it.
    [TestMethod]
    [HostedRow]
    public async Task AControlsEvent_RunsTheHandlerNamedAfterIt(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);

        var printed = await RunWithCodeAsync(hosting.World, Handlers, "ExampleView.Show vbModeless", "ExampleView.AmountBox.Text = \"42\"", "Debug.Print \"after\"", "Unload ExampleView");

        CollectionAssert.AreEqual(new[] { "changed to 42", "after" }, printed, string.Join(" | ", printed));
    }

    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public async Task AControlsEvent_ThroughAnExternalHost_RunsTheHandler(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host, external: true);

        var printed = await RunWithCodeAsync(hosting.World, Handlers, "ExampleView.Show vbModeless", "ExampleView.AmountBox.Text = \"7\"", "Debug.Print \"after\"", "Unload ExampleView");

        CollectionAssert.AreEqual(new[] { "changed to 7", "after" }, printed, string.Join(" | ", printed));
    }

    // what an object answers to is asked of it where it lives: in the external host (observed in Excel).
    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public async Task AControl_ThroughAnExternalHost_IsTheExtenderItIsWrappedIn(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host, external: true);

        var printed = await RunWithCodeAsync(hosting.World, Handlers, "Debug.Print TypeOf ExampleView.AmountBox Is MSForms.Control",
            "Debug.Print TypeOf ExampleView.AmountBox Is MSForms.ComboBox", "Dim c As MSForms.Control", "Set c = ExampleView.AmountBox", "Debug.Print c.Name", "Unload ExampleView");

        CollectionAssert.AreEqual(new[] { "True", "False", "AmountBox" }, printed, string.Join(" | ", printed));
    }

    // a modal Show waits; a click on the form while it does is the answer to that call, and runs UserForm_Click inside it - which hides the form, which ends the wait.
    [TestMethod]
    [HostedRow]
    public Task AClickOnAModalForm_RunsItsHandler_WhichCanHideIt(UserFormHost host) => AClickOnAModalForm_RunsItsHandler_WhichCanHideItAsync(host, false);

    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public Task AClickOnAModalForm_RunsItsHandler_WhichCanHideIt_ThroughAnExternalHost(UserFormHost host) => AClickOnAModalForm_RunsItsHandler_WhichCanHideItAsync(host, true);

    private async Task AClickOnAModalForm_RunsItsHandler_WhichCanHideItAsync(UserFormHost host, bool external)
    {
        using var hosting = HostedUserForms.On(host, external);
        var caption = $"ExampleView {Guid.NewGuid():N}";
        string[] code = ["Private Sub UserForm_Click()", "    Debug.Print \"form clicked\"", "    Me.Hide", "End Sub"];

        var running = RunWithCodeAsync(hosting.World, code, $"ExampleView.Caption = \"{caption}\"", "ExampleView.Show", "Debug.Print \"after\"");

        await hosting.ClickAsync(caption);

        CollectionAssert.AreEqual(new[] { "form clicked", "after" }, await running.WaitAsync(SafetyCap));
    }

    // Observed in Excel: Show activates the form; showing another deactivates the first, then activates the other.
    [TestMethod]
    [HostedRow]
    public async Task ShowingAForm_ActivatesIt_AndDeactivatesTheOneBefore(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);
        string[] code =
        [
            "Private Sub UserForm_Activate()", "    Debug.Print \"Activate \"; Me.Caption", "End Sub",
            "Private Sub UserForm_Deactivate()", "    Debug.Print \"Deactivate \"; Me.Caption", "End Sub",
        ];

        var printed = await RunWithCodeAsync(hosting.World, code,
            "ExampleView.Show vbModeless", "DoEvents", "Dim other As ExampleView", "Set other = New ExampleView", "other.Caption = \"Other\"",
            "other.Show vbModeless", "DoEvents", "Unload other", "DoEvents", "Unload ExampleView");

        CollectionAssert.AreEqual(new[] { "Activate ExampleView", "Deactivate ExampleView", "Activate Other" }, printed, string.Join(" | ", printed));
    }

    // observed in Excel: a modeless Show raises no Activate. It is raised at the program's next DoEvents, and not at all for a form hidden before.
    [TestMethod]
    [HostedRow(new[] { "Load ExampleView", "Debug.Print \"loaded\"", "ExampleView.Show vbModeless", "Debug.Print \"shown\"", "DoEvents", "Unload ExampleView" },
        new[] { "Initialize", "loaded", "shown", "Activate", "QueryClose 1", "Terminate" },
        DisplayName = "Activate comes at DoEvents", DiffersInMicrosoftForms = MicrosoftFormsDifferences.ActivateInsideShow)]
    [HostedRow(new[] { "ExampleView.Show vbModeless", "Debug.Print ExampleView.Visible", "ExampleView.Hide", "Debug.Print ExampleView.Visible",
        "Debug.Print UserForms.Count", "Unload ExampleView" },
        new[] { "Initialize", "True", "False", "1", "QueryClose 1", "Terminate" },
        DisplayName = "a form hidden before any DoEvents is not activated", DiffersInMicrosoftForms = MicrosoftFormsDifferences.ActivateInsideShow)]
    public async Task AModelessShow_ReturnsBeforeActivate(UserFormHost host, string[] body, string[] printed)
    {
        using var hosting = HostedUserForms.On(host);
        string[] code =
        [
            "Private Sub UserForm_Initialize()", "    Debug.Print \"Initialize\"", "End Sub",
            "Private Sub UserForm_Activate()", "    Debug.Print \"Activate\"", "End Sub",
            "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)", "    Debug.Print \"QueryClose\"; CloseMode", "End Sub",
            "Private Sub UserForm_Terminate()", "    Debug.Print \"Terminate\"", "End Sub",
        ];

        var actual = await RunWithCodeAsync(hosting.World, code, body);

        CollectionAssert.AreEqual(printed, actual, string.Join(" | ", actual));
    }

    // the close button asks the form (QueryClose, vbFormControlMenu = 0), which unloads it as Unload does - which ends a modal Show; a QueryClose that cancels keeps it.
    [TestMethod]
    [HostedRow]
    public Task TheCloseButton_AsksTheForm_ThenUnloadsIt(UserFormHost host) => TheCloseButton_AsksTheForm_ThenUnloadsItAsync(host, false);

    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public Task TheCloseButton_AsksTheForm_ThenUnloadsIt_ThroughAnExternalHost(UserFormHost host) => TheCloseButton_AsksTheForm_ThenUnloadsItAsync(host, true);

    private async Task TheCloseButton_AsksTheForm_ThenUnloadsItAsync(UserFormHost host, bool external)
    {
        using var hosting = HostedUserForms.On(host, external);
        var caption = $"ExampleView {Guid.NewGuid():N}";
        string[] code =
        [
            "Private Asked As Long",
            "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)", "    Asked = Asked + 1", "    Debug.Print \"QueryClose\"; CloseMode",
            "    If Asked = 1 Then Cancel = True", "End Sub",
            "Private Sub UserForm_Terminate()", "    Debug.Print \"Terminate\"", "End Sub",
        ];

        var running = RunWithCodeAsync(hosting.World, code, $"ExampleView.Caption = \"{caption}\"", "ExampleView.Show", "Debug.Print \"after\"");

        // the close button clicked twice: the window takes the clicks in the order they came. The first QueryClose cancels, so the form stays and Show still
        // waits, and the second is asked of it; had the first unloaded the form, the second would have gone with its window, and the program said so sooner.
        await hosting.ClickCloseButtonAsync(caption, times: 2);
        CollectionAssert.AreEqual(new[] { "QueryClose 0", "QueryClose 0", "Terminate", "after" }, await running.WaitAsync(SafetyCap));
        Assert.IsFalse(hosting.HasWindow(caption), "the unloaded form's window is destroyed");
    }

    // a class that holds the form in a WithEvents variable, assigned once the form is hosted: the close button still asks the form, which ends its Show.
    [TestMethod]
    [HostedRow]
    public Task TheCloseButton_OfAFormAClassHoldsWithEvents_AsksTheForm(UserFormHost host) => TheCloseButton_OfAFormAClassHoldsWithEvents_AsksTheFormAsync(host, false);

    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public Task TheCloseButton_OfAFormAClassHoldsWithEvents_AsksTheForm_ThroughAnExternalHost(UserFormHost host) => TheCloseButton_OfAFormAClassHoldsWithEvents_AsksTheFormAsync(host, true);

    private async Task TheCloseButton_OfAFormAClassHoldsWithEvents_AsksTheFormAsync(UserFormHost host, bool external)
    {
        using var hosting = HostedUserForms.On(host, external);
        var caption = $"ExampleView {Guid.NewGuid():N}";
        string[] code =
        [
            "Public Event Closed()",
            "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)", "    Debug.Print \"QueryClose\"; CloseMode", "    RaiseEvent Closed", "End Sub",
        ];
        (string Name, string Source)[] classes =
        [
            ("Owner", ModuleWorkspace.ClassModule(
                "Owner",
                "Private WithEvents Held As ExampleView",
                "Public Sub Run()", "    Set Held = ExampleView", "    Held.Show", "    Debug.Print \"shown\"", "End Sub",
                "Private Sub Held_Closed()", "    Debug.Print \"Closed\"", "End Sub")),
        ];

        var running = ModuleWorkspace.RunAsync(
            classes, Program($"ExampleView.Caption = \"{caption}\"", "Dim o As New Owner", "o.Run"),
            new ModuleWorkspace.WorkspaceLibraries(["MSForms"], Shipped, Outside: hosting.World), [ExampleView(code)]);

        await hosting.ClickCloseButtonAsync(caption);
        CollectionAssert.AreEqual(new[] { "QueryClose 0", "Closed", "shown" }, await running.WaitAsync(TimeSpan.FromSeconds(30)));
    }

    // a control added at run time, held by a WithEvents variable, and a handler named after it - which MS-VBA does not run (observed in Excel)
    private static readonly string[] Dynamic =
    [
        "Public WithEvents Chk As MSForms.CheckBox",
        "Private Sub Chk_Click()", "    Debug.Print \"ChkClick\"", "End Sub",
        "Private Sub Chk_Change()", "    Debug.Print \"ChkChange\"", "End Sub",
        "Private Sub Dyn1_Click()", "    Debug.Print \"Dyn1Click\"", "End Sub",
        "Public Sub AddCheck()", "    Set Chk = Me.Controls.Add(\"Forms.CheckBox.1\", \"Dyn1\", True)", "End Sub",
    ];

    // Observed in Excel: what Controls.Add and Controls.Remove do, as MS-VBA has it. ExampleView has 13 controls of its designer's.
    [TestMethod]
    [HostedRow(new[] { "Debug.Print ExampleView.Controls.Count", "ExampleView.AddCheck", "Debug.Print ExampleView.Controls.Count", "Debug.Print TypeName(ExampleView.Chk)", "Debug.Print ExampleView.Chk.Name" },
        new[] { "13", "14", "CheckBox", "Dyn1" }, DisplayName = "Add, and what it returns")]
    [HostedRow(new[] { "ExampleView.AddCheck", "ExampleView.Chk.Value = True" }, new[] { "ChkChange", "ChkClick" },
        DisplayName = "its events, to the WithEvents variable's handlers, not to one named after it")]
    [HostedRow(new[] { "ExampleView.AddCheck", "Set ExampleView.Chk = Nothing", "ExampleView.Controls(\"Dyn1\").Value = True", "Debug.Print ExampleView.Controls(\"Dyn1\").Value" },
        new[] { "True" }, DisplayName = "nothing to handle them once the variable lets go")]
    [HostedRow(new[] { "ExampleView.AddCheck", "Debug.Print TypeName(ExampleView.Controls(\"Dyn1\"))", "Debug.Print ExampleView.Controls(\"Dyn1\") Is ExampleView.Chk" },
        new[] { "CheckBox", "True" }, DisplayName = "the same object, by its name")]
    [HostedRow(new[] { "ExampleView.AddCheck", "ExampleView.Controls.Remove \"Dyn1\"", "Debug.Print Err.Number", "Debug.Print ExampleView.Controls.Count",
        "Debug.Print ExampleView.Chk Is Nothing", "Debug.Print ExampleView.Chk.Name", "Debug.Print Err.Number" },
        new[] { "0", "13", "False", "-2147418113" }, DisplayName = "Remove, and the object it leaves")]
    [HostedRow(new[] { "ExampleView.Controls.Remove \"AmountBox\"", "Debug.Print Err.Number", "Debug.Print ExampleView.Controls.Count" },
        new[] { "444", "13" }, DisplayName = "a control of the designer's cannot be removed")]
    [HostedRow(new[] { "ExampleView.Controls.Remove 0", "Debug.Print Err.Number", "Debug.Print ExampleView.Controls.Count" },
        new[] { "444", "13" }, DisplayName = "by its position either")]
    [HostedRow(new[] { "ExampleView.AddCheck", "ExampleView.AddCheck", "Debug.Print Err.Number", "Debug.Print ExampleView.Controls.Count" },
        new[] { "0", "15" }, DisplayName = "a name a control has is no error", DiffersInRDForms = RDFormsDifferences.NameTwice)]
    [HostedRow(new[] { "ExampleView.Controls.Add \"Forms.Nope.1\"", "Debug.Print Err.Number" }, new[] { "-2147221005" }, DisplayName = "a class that is not registered")]
    [HostedRow(new[] { "Dim c As Object", "Set c = ExampleView.Controls.Add(\"Forms.CheckBox.1\")", "Debug.Print c.Name", "Set c = ExampleView.Controls.Add(\"Forms.CheckBox.1\")", "Debug.Print c.Name" },
        new[] { "CheckBox1", "CheckBox2" }, DisplayName = "named after its class")]
    [HostedRow(new[] { "Dim c As Object", "Set c = ExampleView.Controls.Add(\"Forms.CommandButton.1\", \"Go\")", "Debug.Print TypeName(c)", "Debug.Print ExampleView.Controls(\"Go\").Name",
        "ExampleView.Controls.Remove \"Go\"", "Debug.Print ExampleView.Controls.Count" }, new[] { "CommandButton", "Go", "13" }, DisplayName = "any class of Microsoft Forms")]
    [HostedRow(new[] { "ExampleView.AddCheck", "Unload ExampleView", "Debug.Print ExampleView.Controls.Count" }, new[] { "13" }, DisplayName = "gone with the form")]
    [HostedRow(new[] { "Debug.Print ExampleView.AmountBox.Left > 0", "ExampleView.AmountBox.Left = 3", "Debug.Print ExampleView.AmountBox.Left", "Debug.Print Err.Number" },
        new[] { "True", "3", "0" }, DisplayName = "the extender's members of a designer's control, which its class does not declare")]
    [HostedRow(new[] { "Debug.Print TypeOf ExampleView.AmountBox Is MSForms.Control", "Debug.Print TypeOf ExampleView.AmountBox Is MSForms.TextBox",
        "Debug.Print TypeOf ExampleView.AmountBox Is MSForms.ComboBox", "Debug.Print TypeOf ExampleView.Controls(0) Is MSForms.Control" },
        new[] { "True", "True", "False", "True" }, DisplayName = "a control is the extender it is wrapped in, and its own class")]
    [HostedRow(new[] { "Dim c As MSForms.Control", "Set c = ExampleView.AmountBox", "Debug.Print TypeName(c)", "Debug.Print c Is ExampleView.AmountBox", "Debug.Print c.Name",
        "Dim t As MSForms.TextBox", "Set t = c", "Debug.Print TypeName(t)" },
        new[] { "TextBox", "True", "AmountBox", "TextBox" }, DisplayName = "a variable of the extender's class holds the control")]
    [HostedRow(new[] { "Dim c As MSForms.Control", "Set c = ExampleView", "Debug.Print Err.Number", "Dim d As Object", "Set d = CreateObject(\"Scripting.Dictionary\")",
        "Debug.Print TypeOf d Is MSForms.Control" },
        new[] { "13", "False" }, DisplayName = "a form, and an object of another library, are none")]
    // MVVM's SelectedItemText binding applies to a ComboBox's Text only where the two differ: an empty control's Text is "", which Microsoft Forms returns as a
    // null String (it read "0", the text of the number a number's default is, and the binding applied where MS-VBA's does not).
    [HostedRow(new[] { "Debug.Print \"[\" & ExampleView.ComboBox1.Text & \"]\"", "Dim c As Variant", "c = CallByName(ExampleView.ComboBox1, \"Text\", VbGet)",
        "Debug.Print VarType(c) & \" \" & Len(c)", "Dim v As Variant", "v = \"\"", "Debug.Print v <> c" }, new[] { "[]", "8 0", "False" },
        DisplayName = "an empty ComboBox's Text is \"\"")]
    [HostedRow(new[] { "Dim a(0 To 1) As Variant", "a(0) = \"x\"", "a(1) = \"y\"", "ExampleView.ComboBox1.List = a", "Dim c As Variant",
        "c = CallByName(ExampleView.ComboBox1, \"Text\", VbGet)", "Debug.Print \"[\" & c & \"]\" & VarType(c)", "Debug.Print ExampleView.ComboBox1.ListIndex",
        "Debug.Print \"[\" & ExampleView.ComboBox1.Value & \"]\"" }, new[] { "[]8", "-1", "[]" }, DisplayName = "and still is once it has a List")]
    public async Task ControlsAddedAtRunTime_AreWhatMSVBAMakesThem(UserFormHost host, string[] body, string[] printed)
    {
        using var hosting = HostedUserForms.On(host);

        var actual = await RunWithCodeAsync(hosting.World, Dynamic, ["On Error Resume Next", .. body]);
        CollectionAssert.AreEqual(printed, actual, string.Join(" | ", actual));
    }

    // the handlers of the extender's events of two controls, AmountBox (the first in the tab order) and ComboBox1, as the Excel oracle's FocusForm has them; and Go,
    // which moves the focus as the program does, then lets the form take in what that posted (DoEvents), as the oracle's Go does.
    private static readonly string[] Focus =
    [
        "Public CancelExit As Boolean",
        "Public CancelUpdate As Boolean",
        "Private Sub UserForm_Initialize()", "    Debug.Print \"Initialize\"", "End Sub",
        "Private Sub UserForm_Activate()", "    Debug.Print \"Activate\"", "End Sub",
        "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)", "    Debug.Print \"QueryClose\"; CloseMode", "End Sub",
        "Private Sub UserForm_Terminate()", "    Debug.Print \"Terminate\"", "End Sub",
        "Private Sub AmountBox_Enter()", "    Debug.Print \"AmountEnter\"", "End Sub",
        "Private Sub AmountBox_Exit(ByVal Cancel As MSForms.ReturnBoolean)", "    Debug.Print \"AmountExit\"", "    If CancelExit Then Cancel = True", "End Sub",
        "Private Sub AmountBox_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)", "    Debug.Print \"AmountBeforeUpdate\"", "    If CancelUpdate Then Cancel = True", "End Sub",
        "Private Sub AmountBox_AfterUpdate()", "    Debug.Print \"AmountAfterUpdate\"", "End Sub",
        "Private Sub AmountBox_Change()", "    Debug.Print \"AmountChange\"", "End Sub",
        "Private Sub ComboBox1_Enter()", "    Debug.Print \"ComboEnter\"", "End Sub",
        "Private Sub ComboBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean)", "    Debug.Print \"ComboExit\"", "End Sub",
        "Public Sub Go(ByVal name As String)", "    Me.Controls(name).SetFocus", "    DoEvents", "End Sub",
    ];

    // Observed in Excel: the extender's events as the focus moves, in the order Excel raises them - by Microsoft Forms itself, and by the host when the form is unloaded.
    [TestMethod]
    [HostedRow(new[] { "ExampleView.Show vbModeless", "DoEvents", "Debug.Print ExampleView.ActiveControl.Name", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "AmountBox", "QueryClose 1", "AmountExit", "Terminate" },
        DisplayName = "Show enters the first control before Activate, Unload exits it after QueryClose", DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter)]
    [HostedRow(new[] { "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"AmountBox\"", "ExampleView.Go \"ComboBox1\"", "ExampleView.Go \"AmountBox\"", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "AmountExit", "ComboEnter", "ComboExit", "AmountEnter", "QueryClose 1", "AmountExit", "Terminate" },
        DisplayName = "a move exits one control and enters the next", DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter)]
    [HostedRow(new[] { "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"AmountBox\"", "ExampleView.AmountBox.Text = \"5\"", "ExampleView.Go \"ComboBox1\"", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "AmountChange", "AmountBeforeUpdate", "AmountAfterUpdate", "AmountExit", "ComboEnter", "QueryClose 1",
            "ComboExit", "Terminate" },
        DisplayName = "a changed control is updated before it is exited", DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter)]
    [HostedRow(new[] { "ExampleView.CancelExit = True", "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"AmountBox\"", "ExampleView.Go \"ComboBox1\"",
        "Debug.Print ExampleView.ActiveControl.Name",
        "ExampleView.CancelExit = False", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "AmountExit", "AmountBox", "QueryClose 1", "AmountExit", "Terminate" },
        DisplayName = "Exit cancelled keeps the focus", DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter)]
    [HostedRow(new[] { "ExampleView.CancelUpdate = True", "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"AmountBox\"", "ExampleView.AmountBox.Text = \"5\"", "ExampleView.Go \"ComboBox1\"",
        "Debug.Print ExampleView.ActiveControl.Name", "Debug.Print ExampleView.AmountBox.Text", "ExampleView.CancelUpdate = False", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "AmountChange", "AmountBeforeUpdate", "AmountBox", "5", "QueryClose 1", "AmountBeforeUpdate", "AmountAfterUpdate",
            "AmountExit", "Terminate" },
        DisplayName = "BeforeUpdate cancelled keeps the focus, and the update pending", DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter)]
    [HostedRow(new[] { "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"AmountBox\"", "ExampleView.Hide", "DoEvents",
        "ExampleView.Show vbModeless", "DoEvents", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "Activate", "QueryClose 1", "AmountExit", "Terminate" },
        DisplayName = "Hide and Show again enter and exit nothing", DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter)]
    [HostedRow(new[] { "Load ExampleView", "ExampleView.Go \"AmountBox\"", "ExampleView.Go \"ComboBox1\"", "Debug.Print Err.Number", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "AmountExit", "ComboEnter", "0", "QueryClose 1", "ComboExit", "Terminate" },
        DisplayName = "a form that is not shown", DiffersInRDForms = RDFormsDifferences.NoFocusUnlessShown)]
    [HostedRow(new[] { "ExampleView.CancelExit = True", "ExampleView.Show vbModeless", "DoEvents", "Unload ExampleView", "Debug.Print Err.Number" },
        new[] { "Initialize", "AmountEnter", "Activate", "QueryClose 1", "AmountExit", "Terminate", "0" },
        DisplayName = "Exit cancelled at Unload changes nothing", DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter)]
    [HostedRow(new[] { "ExampleView.CancelUpdate = True", "ExampleView.Show vbModeless", "DoEvents", "ExampleView.AmountBox.Text = \"5\"", "Unload ExampleView", "Debug.Print Err.Number" },
        new[] { "Initialize", "AmountEnter", "Activate", "AmountChange", "QueryClose 1", "AmountBeforeUpdate", "AmountBeforeUpdate", "AmountExit", "Terminate", "0" },
        DisplayName = "BeforeUpdate cancelled at Unload is asked once more, then not made", DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter)]
    [HostedRow(new[] { "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Hide", "ExampleView.Go \"ComboBox1\"", "Debug.Print ExampleView.ActiveControl.Name", "Debug.Print \"shown\"",
        "ExampleView.Show vbModeless", "DoEvents", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "AmountExit", "ComboEnter", "ComboBox1", "shown", "Activate", "QueryClose 1", "ComboExit", "Terminate" },
        DisplayName = "the focus moves on a hidden form too", DiffersInRDForms = RDFormsDifferences.NoFocusUnlessShown)]
    [HostedRow(new[] { "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"ComboBox1\"", "ExampleView.AmountBox.Text = \"7\"", "DoEvents", "ExampleView.Go \"AmountBox\"",
        "ExampleView.Go \"ComboBox1\"", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "AmountExit", "ComboEnter", "AmountChange", "ComboExit", "AmountEnter", "AmountExit", "ComboEnter", "QueryClose 1",
            "ComboExit", "Terminate" },
        DisplayName = "a change while the focus is elsewhere, pumped at once, is no update", DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter)]
    [HostedRow(new[] { "Load ExampleView", "ExampleView.AmountBox.Text = \"1\"", "DoEvents", "Debug.Print \"pumped\"", "ExampleView.Show vbModeless", "DoEvents", "Unload ExampleView" },
        new[] { "Initialize", "AmountChange", "pumped", "AmountEnter", "Activate", "QueryClose 1", "AmountExit", "Terminate" },
        DisplayName = "nothing is entered before Show, and a change pumped before it is no update", DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter)]
    [HostedRow(new[] { "ExampleView.CancelExit = True", "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Controls(\"ComboBox1\").SetFocus", "Debug.Print Err.Number",
        "Debug.Print Err.Description", "Err.Clear", "Debug.Print ExampleView.ActiveControl.Name", "ExampleView.CancelExit = False", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "AmountExit", "-2147467259", "Unspecified error.", "AmountBox", "QueryClose 1", "AmountExit", "Terminate" },
        DisplayName = "the SetFocus whose move Exit cancels fails", DiffersInRDForms = RDFormsDifferences.CancelledSetFocus)]
    [HostedRow(new[] { "ExampleView.CancelUpdate = True", "ExampleView.Show vbModeless", "DoEvents", "ExampleView.AmountBox.Text = \"5\"", "ExampleView.Controls(\"ComboBox1\").SetFocus",
        "Debug.Print Err.Number", "Debug.Print Err.Description", "Err.Clear", "ExampleView.CancelUpdate = False", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "AmountChange", "AmountBeforeUpdate", "-2147467259", "Unspecified error.", "QueryClose 1", "AmountBeforeUpdate",
            "AmountAfterUpdate", "AmountExit", "Terminate" },
        DisplayName = "the SetFocus whose move BeforeUpdate cancels fails", DiffersInRDForms = RDFormsDifferences.CancelledSetFocus)]
    public async Task TheExtendersEvents_FollowTheFocus_AsMSVBARaisesThem(UserFormHost host, string[] body, string[] printed)
    {
        using var hosting = HostedUserForms.On(host);

        var actual = await RunWithCodeAsync(hosting.World, Focus, ["On Error Resume Next", .. body]);
        CollectionAssert.AreEqual(printed, actual, string.Join(" | ", actual));
    }

    // Observed in Excel: the same changes as in the test above, with nothing pumped between the program's statements - which MS-VBA does not do until DoEvents, a modal Show
    // or the program's end, and Microsoft Forms then counts the change as the focused control's.
    // MS-VBA dispatches no message while a program runs: a change Microsoft Forms posts, nothing pumped, is the next focused control's update (E09, E12, against E14, E15).
    [TestMethod]
    [HostedRow(new[] { "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"ComboBox1\"", "ExampleView.AmountBox.Text = \"7\"", "ExampleView.Go \"AmountBox\"", "ExampleView.Go \"ComboBox1\"",
        "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "AmountExit", "ComboEnter", "AmountChange", "ComboExit", "AmountEnter", "AmountBeforeUpdate",
            "AmountAfterUpdate", "AmountExit", "ComboEnter", "QueryClose 1", "ComboExit", "Terminate" },
        DisplayName = "a change while the focus is elsewhere is updated when the control is next exited", DiffersInRDForms = RDFormsDifferences.ChangeElsewhere)]
    [HostedRow(new[] { "Load ExampleView", "Debug.Print \"afterLoad\"", "ExampleView.AmountBox.Text = \"1\"", "Debug.Print \"afterText\"", "ExampleView.Show vbModeless",
        "DoEvents", "Debug.Print \"afterShow\"", "Unload ExampleView" },
        new[] { "Initialize", "afterLoad", "AmountChange", "afterText", "AmountEnter", "AmountBeforeUpdate", "AmountAfterUpdate", "Activate", "afterShow", "QueryClose 1",
            "AmountExit", "Terminate" },
        DisplayName = "a change before Show, not pumped, is updated when Show enters the control",
        DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter + " It also raises no BeforeUpdate and AfterUpdate for the change made before Show.")]
    public async Task TheExtendersEvents_OfAChangeNothingPumped_AreMSVBAs(UserFormHost host, string[] body, string[] printed)
    {
        using var hosting = HostedUserForms.On(host);

        var actual = await RunWithCodeAsync(hosting.World, Focus, ["On Error Resume Next", .. body]);
        CollectionAssert.AreEqual(printed, actual, string.Join(" | ", actual));
    }

    // Observed in Excel: the Cancel argument is an object of Microsoft Forms' that says it is an IReturnBoolean, and has no class to say otherwise.
    [TestMethod]
    [HostedRow]
    [Ignore("TypeName of a server's object names the class the runtime binds it as (the parameter's ReturnBoolean), or the class whose default interface the object answers to; MS-VBA names the interface an object without class information says it is (IReturnBoolean). Follow-up.")]
    public async Task TheCancelArgument_IsNamedAsTheObjectSaysItIs(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);
        string[] code = ["Private Sub AmountBox_Exit(ByVal Cancel As MSForms.ReturnBoolean)", "    Debug.Print TypeName(Cancel)", "End Sub"];

        CollectionAssert.AreEqual(new[] { "IReturnBoolean" }, await RunWithCodeAsync(hosting.World, code, "ExampleView.Show vbModeless", "DoEvents", "Unload ExampleView"));
    }

    // the Cancel argument is Microsoft Forms' object, in the external host, which the handler's assignment reaches across the process; the SetFocus whose move is
    // cancelled fails, as Excel's does. The program has no recorded run of its own: it is made of the runs above, with their DoEvents after Show.
    [TestMethod]
    [HostedRow(DiffersInRDForms = RDFormsDifferences.ChangeElsewhere)]
    [TestCategory(TestCategories.Slow)]
    public async Task AChangeNothingPumped_ThroughAnExternalHost_IsTheNextUpdate(UserFormHost host)
    {
        // E09 where the forms are: the external host holds their messages while the program runs, and DoEvents (Go's) dispatches them.
        using var hosting = HostedUserForms.On(host, external: true);

        var actual = await RunWithCodeAsync(hosting.World, Focus, "On Error Resume Next", "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"ComboBox1\"",
            "ExampleView.AmountBox.Text = \"7\"", "ExampleView.Go \"AmountBox\"", "ExampleView.Go \"ComboBox1\"", "Unload ExampleView");

        CollectionAssert.AreEqual(new[]
        {
            "Initialize", "AmountEnter", "Activate", "AmountExit", "ComboEnter", "AmountChange", "ComboExit", "AmountEnter", "AmountBeforeUpdate",
            "AmountAfterUpdate", "AmountExit", "ComboEnter", "QueryClose 1", "ComboExit", "Terminate",
        }, actual, string.Join(" | ", actual));
    }

    // the forms of a world, which let its external host start when the first one is created, and not before.
    private sealed class StartedByTheFirstForm(RDCore.External.Forms.IFormHost forms, Action starting) : RDCore.External.Forms.IFormHost
    {
        public bool IsAvailable => forms.IsAvailable;

        public bool HostsVisualBasic6Forms => forms.HostsVisualBasic6Forms;

        public object Create(RDCore.External.Forms.FormDefinition form)
        {
            starting();
            return forms.Create(form);
        }

        public void Show(object form, bool modal, object? owner = null) => forms.Show(form, modal, owner);

        public void Hide(object form) => forms.Hide(form);

        public bool IsShown(object form) => forms.IsShown(form);

        public string GetCaption(object form) => forms.GetCaption(form);

        public void SetCaption(object form, string caption) => forms.SetCaption(form, caption);

        public RDCore.External.Forms.FormBounds GetBounds(object form) => forms.GetBounds(form);

        public void SetBounds(object form, RDCore.External.Forms.FormBounds bounds) => forms.SetBounds(form, bounds);

        public void Leave(object form) => forms.Leave(form);

        public void Destroy(object form) => forms.Destroy(form);

        public void Hold(bool running) => forms.Hold(running);

        public void DoEvents() => forms.DoEvents();
    }

    [TestMethod]
    [TestCategory(TestCategories.Slow)]
    public async Task AChangeNothingPumped_ThroughAnExternalHostTheFirstFormStarts_IsTheNextUpdate()
    {
        // the host the run got ready as it started is not up when the program creates its first form, which starts it: the program runs, and the forms'
        // messages wait all the same.
        RequireMicrosoftForms();
        using var canStart = new ManualResetEventSlim(false);
        using var host = ExternalHosts.New(() => canStart.IsSet);

        var world = ExternalHosts.WorldOf(host, servers => new StartedByTheFirstForm(servers, canStart.Set));
        var actual = await RunWithCodeAsync(world, Focus, "On Error Resume Next", "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"ComboBox1\"",
            "ExampleView.AmountBox.Text = \"7\"", "ExampleView.Go \"AmountBox\"", "ExampleView.Go \"ComboBox1\"", "Unload ExampleView");

        CollectionAssert.AreEqual(new[]
        {
            "Initialize", "AmountEnter", "Activate", "AmountExit", "ComboEnter", "AmountChange", "ComboExit", "AmountEnter", "AmountBeforeUpdate",
            "AmountAfterUpdate", "AmountExit", "ComboEnter", "QueryClose 1", "ComboExit", "Terminate",
        }, actual, string.Join(" | ", actual));
    }

    [TestMethod]
    [HostedRow(DiffersInRDForms = RDFormsDifferences.CancelledSetFocus)]
    [TestCategory(TestCategories.Slow)]
    public async Task TheExtendersEvents_ThroughAnExternalHost_AreCancelled(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host, external: true);

        var actual = await RunWithCodeAsync(hosting.World, Focus, "On Error Resume Next",
            "ExampleView.CancelExit = True", "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"ComboBox1\"", "Debug.Print Err.Number", "Err.Clear",
            "Debug.Print ExampleView.ActiveControl.Name", "ExampleView.CancelExit = False",
            "ExampleView.CancelUpdate = True", "ExampleView.AmountBox.Text = \"5\"", "ExampleView.Go \"ComboBox1\"", "Debug.Print Err.Number", "Err.Clear",
            "Debug.Print ExampleView.ActiveControl.Name", "ExampleView.CancelUpdate = False",
            "ExampleView.Go \"ComboBox1\"", "Debug.Print Err.Number", "Unload ExampleView");

        CollectionAssert.AreEqual(new[]
        {
            "Initialize", "AmountEnter", "Activate", "AmountExit", "-2147467259", "AmountBox", "AmountChange", "AmountBeforeUpdate", "-2147467259", "AmountBox",
            "AmountBeforeUpdate", "AmountAfterUpdate", "AmountExit", "ComboEnter", "0", "QueryClose 1", "ComboExit", "Terminate",
        }, actual, string.Join(" | ", actual));
    }

    // a sink a program connects to a control itself, as MVVM's ControlEventsPunk does: shlwapi's ConnectToConnectionPoint, IDispatch, and members by the dispatch
    // identifiers of VBA's extender (and Change's, 2). Kind 0 connects IDispatch's point, 1 Microsoft Forms' ControlEvents'.
    private static readonly (string Name, string Source) Punk = ("Punk", ModuleWorkspace.ClassModule("Punk",
        "Option Explicit",
        "Private Type GUID", "    Data1 As Long", "    Data2 As Integer", "    Data3 As Integer", "    Data4(0 To 7) As Byte", "End Type",
        "Private Declare PtrSafe Function ConnectToConnectionPoint Lib \"shlwapi\" Alias \"#168\" (ByVal Punk As stdole.IUnknown, ByRef riidEvent As GUID, ByVal fConnect As Long, ByVal PunkTarget As stdole.IUnknown, ByRef pdwCookie As Long, Optional ByVal ppcpOut As LongPtr) As Long",
        "Public Tag As String",
        "Public CancelExit As Boolean",
        "Public CancelUpdate As Boolean",
        "Private Target As Object",
        "Private Cookie As Long",
        "Private Iid As GUID",
        "Public Function Connect(ByVal t As Object, ByVal kind As Long) As Long",
        "    Set Target = t",
        "    If kind = 0 Then",
        "        Iid.Data1 = &H20400: Iid.Data4(0) = &HC0: Iid.Data4(7) = &H46",
        "    Else",
        "        Iid.Data1 = &H9A4BBF53: Iid.Data2 = &H4E46: Iid.Data3 = &H101B: Iid.Data4(0) = &H8B: Iid.Data4(1) = &HBD: Iid.Data4(3) = &HAA: Iid.Data4(5) = &H3E: Iid.Data4(6) = &H3B: Iid.Data4(7) = &H29",
        "    End If",
        "    Connect = ConnectToConnectionPoint(Me, Iid, 1, t, Cookie, 0)",
        "End Function",
        "Public Function Disconnect() As Long", "    Disconnect = ConnectToConnectionPoint(Me, Iid, 0, Target, Cookie, 0)", "End Function",
        "Public Property Get CookieValue() As Long", "    CookieValue = Cookie", "End Property",
        "Public Sub OnAfterUpdate()", "Attribute OnAfterUpdate.VB_UserMemId = -2147384832", "    Debug.Print Tag & \"AfterUpdate\"", "End Sub",
        "Public Sub OnBeforeUpdate(ByVal Cancel As MSForms.IReturnBoolean)", "Attribute OnBeforeUpdate.VB_UserMemId = -2147384831", "    Debug.Print Tag & \"BeforeUpdate\"",
        "    If CancelUpdate Then Cancel.Value = True", "End Sub",
        "Public Sub OnEnter()", "Attribute OnEnter.VB_UserMemId = -2147384830", "    Debug.Print Tag & \"Enter\"", "End Sub",
        "Public Sub OnExit(ByVal Cancel As MSForms.IReturnBoolean)", "Attribute OnExit.VB_UserMemId = -2147384829", "    Debug.Print Tag & \"Exit\"",
        "    If CancelExit Then Cancel.Value = True", "End Sub",
        "Public Sub OnEnter82()", "Attribute OnEnter82.VB_UserMemId = -2147384318", "    Debug.Print Tag & \"Enter82\"", "End Sub",
        "Public Sub OnChange()", "Attribute OnChange.VB_UserMemId = 2", "    Debug.Print Tag & \"Change\"", "End Sub"));

    // Observed in Excel: what a connected sink is called for, and when, and what ConnectToConnectionPoint returns.
    [TestMethod]
    [HostedRow(new[] { "Dim p As New Punk", "p.Tag = \"P:\"", "Debug.Print p.Connect(ExampleView.AmountBox, 0)", "Debug.Print p.CookieValue <> 0", "ExampleView.Show vbModeless", "DoEvents",
        "ExampleView.Go \"ComboBox1\"", "ExampleView.Go \"AmountBox\"", "ExampleView.AmountBox.Text = \"5\"", "ExampleView.Go \"ComboBox1\"", "Debug.Print p.Disconnect",
        "ExampleView.Go \"AmountBox\"", "Unload ExampleView" },
        new[] { "Initialize", "0", "True", "AmountEnter", "P:Enter", "Activate", "AmountExit", "P:Exit", "ComboEnter", "ComboExit", "AmountEnter", "P:Enter", "AmountChange",
            "P:Change", "AmountBeforeUpdate", "P:BeforeUpdate", "AmountAfterUpdate", "P:AfterUpdate", "AmountExit", "P:Exit", "ComboEnter", "0", "ComboExit", "AmountEnter",
            "QueryClose 1", "AmountExit", "Terminate" },
        DisplayName = "the extender's events and the control's own, after the form's handler, until it is disconnected", DiffersInRDForms = RDFormsDifferences.ConnectedSink)]
    [HostedRow(new[] { "Dim p As New Punk", "p.Tag = \"P:\"", "Debug.Print p.Connect(ExampleView.AmountBox, 1)", "Debug.Print p.CookieValue", "ExampleView.Show vbModeless", "DoEvents",
        "ExampleView.Go \"ComboBox1\"", "Unload ExampleView" },
        new[] { "Initialize", "-2147467262", "0", "AmountEnter", "Activate", "AmountExit", "ComboEnter", "QueryClose 1", "ComboExit", "Terminate" },
        DisplayName = "an interface other than IDispatch is E_NOINTERFACE", DiffersInRDForms = RDFormsDifferences.ActivateBeforeEnter)]
    [HostedRow(new[] { "Dim p As New Punk", "p.Tag = \"P:\"", "Debug.Print p.Connect(ExampleView.Controls(\"AmountBox\"), 0)", "p.CancelExit = True", "ExampleView.Show vbModeless", "DoEvents",
        "ExampleView.Go \"ComboBox1\"", "Debug.Print Err.Number", "Err.Clear", "Debug.Print ExampleView.ActiveControl.Name", "p.CancelExit = False", "Unload ExampleView" },
        new[] { "Initialize", "0", "AmountEnter", "P:Enter", "Activate", "AmountExit", "P:Exit", "-2147467259", "AmountBox", "QueryClose 1", "AmountExit", "P:Exit", "Terminate" },
        DisplayName = "the sink cancels Exit", DiffersInRDForms = RDFormsDifferences.ConnectedSink)]
    [HostedRow(new[] { "Dim p As New Punk", "p.Tag = \"P:\"", "Debug.Print p.Connect(ExampleView.AmountBox, 0)", "p.CancelUpdate = True", "ExampleView.Show vbModeless", "DoEvents",
        "ExampleView.AmountBox.Text = \"5\"", "ExampleView.Go \"ComboBox1\"", "Debug.Print Err.Number", "Err.Clear", "p.CancelUpdate = False", "Unload ExampleView" },
        new[] { "Initialize", "0", "AmountEnter", "P:Enter", "Activate", "AmountChange", "P:Change", "AmountBeforeUpdate", "P:BeforeUpdate", "-2147467259", "QueryClose 1",
            "AmountBeforeUpdate", "P:BeforeUpdate", "AmountAfterUpdate", "P:AfterUpdate", "AmountExit", "P:Exit", "Terminate" },
        DisplayName = "the sink cancels BeforeUpdate", DiffersInRDForms = RDFormsDifferences.ConnectedSink)]
    [HostedRow(new[] { "Dim p As New Punk", "Dim q As New Punk", "p.Tag = \"P:\"", "q.Tag = \"Q:\"", "Debug.Print p.Connect(ExampleView.AmountBox, 0)",
        "Debug.Print q.Connect(ExampleView.AmountBox, 0)", "Debug.Print p.CookieValue <> q.CookieValue", "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"ComboBox1\"",
        "Unload ExampleView" },
        new[] { "Initialize", "0", "0", "True", "AmountEnter", "P:Enter", "Q:Enter", "Activate", "AmountExit", "P:Exit", "Q:Exit", "ComboEnter", "QueryClose 1", "ComboExit",
            "Terminate" },
        DisplayName = "two sinks, in the order they were connected", DiffersInRDForms = RDFormsDifferences.ConnectedSink)]
    [HostedRow(new[] { "Dim p As New Punk", "p.Tag = \"P:\"", "ExampleView.Show vbModeless", "DoEvents", "Debug.Print p.Connect(ExampleView.AmountBox, 0)", "ExampleView.Go \"ComboBox1\"",
        "Set p = Nothing", "ExampleView.Go \"AmountBox\"", "Unload ExampleView" },
        new[] { "Initialize", "AmountEnter", "Activate", "0", "AmountExit", "P:Exit", "ComboEnter", "ComboExit", "AmountEnter", "P:Enter", "QueryClose 1", "AmountExit", "P:Exit",
            "Terminate" },
        DisplayName = "the connection holds the sink the program let go of", DiffersInRDForms = RDFormsDifferences.ConnectedSink)]
    [HostedRow(new[] { "Dim p As New Punk", "Dim c As Collection", "Set c = New Collection", "Debug.Print p.Connect(c, 0)", "Debug.Print Err.Number", "Debug.Print p.CookieValue" },
        new[] { "-2147467262", "0", "0" },
        DisplayName = "an object that has no connection points is E_NOINTERFACE")]
    [HostedRow(new[] { "Dim p As New Punk", "Debug.Print p.Connect(ExampleView.AmountBox, 0)", "Debug.Print p.Disconnect", "Debug.Print p.Disconnect", "Unload ExampleView" },
        new[] { "Initialize", "0", "0", "0", "QueryClose 1", "Terminate" },
        DisplayName = "disconnecting, twice")]
    public async Task ASinkConnectedToAControl_IsCalledAsMSVBACallsIt(UserFormHost host, string[] body, string[] printed)
    {
        using var hosting = HostedUserForms.On(host);

        var actual = await ModuleWorkspace.RunAsync(
            [Punk], Program(["On Error Resume Next", .. body]), new ModuleWorkspace.WorkspaceLibraries(["MSForms", "stdole"], Shipped, Outside: hosting.World), [ExampleView(Focus)]);
        CollectionAssert.AreEqual(printed, actual, string.Join(" | ", actual));
    }

    // MVVM's ControlEventsPunk keeps the interface and the cookie in the fields of a record (`This`), which ConnectToConnectionPoint reads and writes by reference.
    // Its events have no recorded run of their own: they are a connected sink's, with the DoEvents after Show that those runs have.
    private static readonly (string Name, string Source) RecordPunk = ("RecordPunk", ModuleWorkspace.ClassModule("RecordPunk",
        "Option Explicit",
        "Private Type GUID", "    Data1 As Long", "    Data2 As Integer", "    Data3 As Integer", "    Data4(0 To 7) As Byte", "End Type",
        "Private Type TState", "    RefIID As GUID", "    Target As Object", "    Cookie As Long", "End Type",
        "Private This As TState",
        "Private Declare PtrSafe Function ConnectToConnectionPoint Lib \"shlwapi\" Alias \"#168\" (ByVal Punk As stdole.IUnknown, ByRef riidEvent As GUID, ByVal fConnect As Long, ByVal PunkTarget As stdole.IUnknown, ByRef pdwCookie As Long, Optional ByVal ppcpOut As LongPtr) As Long",
        "Public Function Connect(ByVal t As Object) As Long",
        "    Set This.Target = t",
        "    This.RefIID.Data1 = &H20400: This.RefIID.Data4(0) = &HC0: This.RefIID.Data4(7) = &H46",
        "    Connect = ConnectToConnectionPoint(Me, This.RefIID, 1, This.Target, This.Cookie, 0&)",
        "End Function",
        "Public Function Disconnect() As Long", "    Disconnect = ConnectToConnectionPoint(Me, This.RefIID, 0, This.Target, This.Cookie, 0&)", "End Function",
        "Public Property Get CookieValue() As Long", "    CookieValue = This.Cookie", "End Property",
        "Public Sub OnEnter()", "Attribute OnEnter.VB_UserMemId = -2147384830", "    Debug.Print \"R:Enter\"", "End Sub"));

    [TestMethod]
    [HostedRow(DiffersInRDForms = RDFormsDifferences.ConnectedSink)]
    public async Task ASinkThatKeepsItsStateInARecord_IsConnected_AndDisconnected(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);

        var actual = await ModuleWorkspace.RunAsync([RecordPunk], Program(["On Error Resume Next", "Dim p As New RecordPunk", "Debug.Print p.Connect(ExampleView.AmountBox)",
            "Debug.Print p.CookieValue <> 0", "ExampleView.Show vbModeless", "DoEvents", "ExampleView.Go \"ComboBox1\"", "Debug.Print p.Disconnect", "ExampleView.Go \"AmountBox\"",
            "Debug.Print Err.Number", "Unload ExampleView"]),
            new ModuleWorkspace.WorkspaceLibraries(["MSForms", "stdole"], Shipped, Outside: hosting.World), [ExampleView(Focus)]);
        CollectionAssert.AreEqual(new[] { "Initialize", "0", "True", "AmountEnter", "R:Enter", "Activate", "AmountExit", "ComboEnter", "0", "ComboExit", "AmountEnter",
            "0", "QueryClose 1", "AmountExit", "Terminate" }, actual, string.Join(" | ", actual));
    }

    // no recorded run of its own: a connected sink's, with the DoEvents after Show that those runs have.
    // the dispatch identifier an event is raised with crosses from the external host with it, and the sink's Cancel is Microsoft Forms' object there.
    [TestMethod]
    [HostedRow(DiffersInRDForms = RDFormsDifferences.ConnectedSink)]
    [TestCategory(TestCategories.Slow)]
    public async Task ASinkConnectedToAControl_ThroughAnExternalHost_IsCalledByTheIdentifierTheEventIsRaisedWith(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host, external: true);

        var actual = await ModuleWorkspace.RunAsync(
            [Punk],
            Program("On Error Resume Next", "Dim p As New Punk", "p.Tag = \"P:\"", "Debug.Print p.Connect(ExampleView.AmountBox, 0)", "p.CancelExit = True",
                "ExampleView.Show vbModeless", "DoEvents", "ExampleView.AmountBox.Text = \"5\"", "ExampleView.Go \"ComboBox1\"", "Debug.Print Err.Number", "Err.Clear", "p.CancelExit = False",
                "Debug.Print p.Disconnect", "Unload ExampleView"),
            new ModuleWorkspace.WorkspaceLibraries(["MSForms", "stdole"], Shipped, Outside: hosting.World), [ExampleView(Focus)]);

        CollectionAssert.AreEqual(new[]
        {
            "Initialize", "0", "AmountEnter", "P:Enter", "Activate", "AmountChange", "P:Change", "AmountBeforeUpdate", "P:BeforeUpdate", "AmountAfterUpdate", "P:AfterUpdate",
            "AmountExit", "P:Exit", "-2147467259", "0", "QueryClose 1", "AmountExit", "Terminate",
        }, actual, string.Join(" | ", actual));
    }

    // observed in Excel: a change of Width or Height raises Resize inside the assignment, on a form that is hidden too.
    [TestMethod]
    [HostedRow]
    public Task AWidthOrHeightSetFromCode_RunsUserFormResize_InsideTheAssignment(UserFormHost host) => AWidthOrHeightSetFromCode_RunsUserFormResizeAsync(host, false);

    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public Task AWidthOrHeightSetFromCode_RunsUserFormResize_ThroughAnExternalHost(UserFormHost host) => AWidthOrHeightSetFromCode_RunsUserFormResizeAsync(host, true);

    private async Task AWidthOrHeightSetFromCode_RunsUserFormResizeAsync(UserFormHost host, bool external)
    {
        using var hosting = HostedUserForms.On(host, external);

        var printed = await RunWithCodeAsync(hosting.World, Resizes,
            "Debug.Print \"before\"", "ExampleView.Width = 300", "Debug.Print \"width\"", "ExampleView.Height = 220", "Debug.Print \"height\"");

        CollectionAssert.AreEqual(new[] { "before", "Resize", "width", "Resize", "height" }, printed, string.Join(" | ", printed));
    }

    // the inside is the new one: the width, less the window's borders.
    [TestMethod]
    [HostedRow]
    public async Task AResizeHandler_ReadsTheSizeThatWasSet(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);
        string[] code =
        [
            "Private Sub UserForm_Resize()", "    Debug.Print Me.Width & \" \" & (Me.InsideWidth > Me.Width - 20 And Me.InsideWidth < Me.Width)", "End Sub",
        ];

        var printed = await RunWithCodeAsync(hosting.World, code, "ExampleView.Width = 400.1");

        CollectionAssert.AreEqual(new[] { "400.1 True" }, printed, string.Join(" | ", printed));
    }

    // observed in Excel: no Resize for the size the form has, for less than a pixel more, or for a new place.
    [TestMethod]
    [HostedRow]
    public async Task TheSizeItHas_OrANewPlace_RunsNoResize(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);

        var printed = await RunWithCodeAsync(hosting.World, Resizes,
            "ExampleView.Width = 300", "ExampleView.Width = ExampleView.Width", "ExampleView.Width = 300.1", "ExampleView.Left = 50", "ExampleView.Top = 50",
            "Debug.Print \"after\"");

        CollectionAssert.AreEqual(new[] { "Resize", "after" }, printed, string.Join(" | ", printed));
    }

    // observed in Excel: a size set in Resize raises another inside the first. What the handler sets is compared with the size it was raised for.
    [TestMethod]
    [HostedRow]
    public async Task AResizeHandlerThatSetsAnotherSize_RunsOnceMore(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);
        string[] code =
        [
            "Private Runs As Long",
            "Private Sub UserForm_Resize()", "    Runs = Runs + 1", "    Debug.Print \"Resize \" & Me.Width",
            "    If Runs = 1 Then", "        Me.Width = Me.Width", "        Me.Width = 350", "        Debug.Print \"set\"", "    End If",
            "End Sub",
        ];

        var printed = await RunWithCodeAsync(hosting.World, code, "ExampleView.Width = 300", "ExampleView.Width = 350", "Debug.Print \"after\"");

        CollectionAssert.AreEqual(new[] { "Resize 300", "Resize 350", "set", "after" }, printed, string.Join(" | ", printed));
    }

    // observed in Excel: Load and Show raise no Resize.
    [TestMethod]
    [HostedRow]
    public async Task LoadingAndShowingAForm_RunsNoResize(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);

        var printed = await RunWithCodeAsync(hosting.World, Resizes,
            "Load ExampleView", "ExampleView.Width = ExampleView.Width", "ExampleView.Show vbModeless", "DoEvents", "Debug.Print \"shown\"",
            "ExampleView.Width = 300", "Unload ExampleView");

        CollectionAssert.AreEqual(new[] { "shown", "Resize" }, printed, string.Join(" | ", printed));
    }

    // observed in Excel: a size set in Initialize raises Resize there.
    [TestMethod]
    [HostedRow]
    public async Task AWidthSetInInitialize_RunsUserFormResizeThere(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);
        string[] code = ["Private Sub UserForm_Initialize()", "    Me.Width = 300", "    Debug.Print \"set\"", "End Sub", .. Resizes];

        var printed = await RunWithCodeAsync(hosting.World, code, "ExampleView.Show vbModeless", "Debug.Print \"shown\"", "Unload ExampleView");

        CollectionAssert.AreEqual(new[] { "Resize", "set", "shown" }, printed, string.Join(" | ", printed));
    }

    [TestMethod]
    [TestCategory(TestCategories.Slow)]
    [HostedRow(VBExecutionEngine.Interpreter)]
    [HostedRow(VBExecutionEngine.Compiled)]
    public async Task UserFormResize_RunsInEitherEngine(UserFormHost host, VBExecutionEngine engine)
    {
        using var hosting = HostedUserForms.On(host);
        string[] printed = [];

        await ModuleWorkspace.InspectAsync([], Program("ExampleView.Width = 300", "Debug.Print \"after\""), (_, result, _) =>
        {
            printed = [.. result.Output.Select(line => line.Trim())];
            return Task.CompletedTask;
        }, libraries: new ModuleWorkspace.WorkspaceLibraries(["MSForms"], Shipped, Outside: hosting.World), engine: engine, forms: [ExampleView(Resizes)]);

        CollectionAssert.AreEqual(new[] { "Resize", "after" }, printed, string.Join(" | ", printed));
    }

    // observed in Excel for a size set by Main: an error that UserForm_Resize leaves ends the program, whatever On Error the code that sets the size has. A
    // form shown modal is hidden for it.
    [TestMethod]
    [TestCategory(TestCategories.Slow)]
    // the modeless row has no recorded run: its DoEvents is the one that raises Activate (FMU1).
    [HostedRow("ExampleView.Width = 300", "Resize", DisplayName = "a size set by Main")]
    [HostedRow("ExampleView.Show vbModal", "Activate | Resize", DisplayName = "a size set in UserForm_Activate, shown modal")]
    [HostedRow("ExampleView.Show vbModeless: DoEvents", "Activate | Resize", DisplayName = "a size set in UserForm_Activate, shown modeless")]
    public async Task AnErrorInUserFormResize_EndsTheProgram(UserFormHost host, string raises, string expected)
    {
        string[] code =
        [
            "Private Sub UserForm_Activate()", "    On Error Resume Next", "    Debug.Print \"Activate\"", "    Me.Width = 300", "    Debug.Print \"set\"",
            "    Me.Hide", "End Sub",
            "Private Sub UserForm_Resize()", "    Debug.Print \"Resize\"", "    Err.Raise 1000", "End Sub",
        ];
        foreach (var engine in new[] { VBExecutionEngine.Interpreter, VBExecutionEngine.Compiled })
        {
            using var hosting = HostedUserForms.On(host);
            await ModuleWorkspace.InspectAsync([], Program("On Error Resume Next", raises, "Debug.Print \"after\""), (_, result, _) =>
            {
                Assert.AreEqual(expected, string.Join(" | ", result.Output.Select(line => line.Trim())), engine.ToString());
                Assert.AreEqual((ExecutionOutcome.RuntimeError, 1000), (result.Outcome, result.ErrorNumber), $"{engine}: {result.ErrorMessage}");
                return Task.CompletedTask;
            }, libraries: new ModuleWorkspace.WorkspaceLibraries(["MSForms"], Shipped, Outside: hosting.World), engine: engine, forms: [ExampleView(code)]);
        }
    }

    // Move moves and sizes the form's window; a side it is not given stays as it is. The sides are multiples of 3 points, a whole number of pixels at the
    // usual DPIs.
    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public Task Move_MovesAndSizesTheFormsWindow(UserFormHost host) => Move_MovesAndSizesTheFormsWindowAsync(host, false);

    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public Task Move_MovesAndSizesTheFormsWindow_ThroughAnExternalHost(UserFormHost host) => Move_MovesAndSizesTheFormsWindowAsync(host, true);

    private async Task Move_MovesAndSizesTheFormsWindowAsync(UserFormHost host, bool external)
    {
        using var hosting = HostedUserForms.On(host, external);
        const string Bounds = "Debug.Print ExampleView.Left & \" \" & ExampleView.Top & \" \" & ExampleView.Width & \" \" & ExampleView.Height";

        var printed = await RunAsync(hosting.World,
            "ExampleView.Move 90, 60, 300, 210",
            Bounds,
            "ExampleView.Move 93",
            Bounds);

        CollectionAssert.AreEqual(new[] { "90 60 300 210", "93 60 300 210" }, printed, string.Join(" | ", printed));
    }

    // Move gives the window its place and its size at once: one Resize for a new size, whose handler reads all four as given, inside the call; none for a new
    // place alone.
    [TestMethod]
    [HostedRow]
    public Task Move_RunsUserFormResizeOnce_ForANewSizeOnly(UserFormHost host) => Move_RunsUserFormResizeOnceAsync(host, false);

    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public Task Move_RunsUserFormResizeOnce_ForANewSizeOnly_ThroughAnExternalHost(UserFormHost host) => Move_RunsUserFormResizeOnceAsync(host, true);

    private async Task Move_RunsUserFormResizeOnceAsync(UserFormHost host, bool external)
    {
        using var hosting = HostedUserForms.On(host, external);
        string[] code =
        [
            "Private Sub UserForm_Resize()", "    Debug.Print \"Resize \" & Me.Left & \" \" & Me.Top & \" \" & Me.Width & \" \" & Me.Height", "End Sub",
        ];

        var printed = await RunWithCodeAsync(hosting.World, code,
            "ExampleView.Move 90, 60, 300, 210", "Debug.Print \"sized\"", "ExampleView.Move 93", "Debug.Print \"moved\"");

        CollectionAssert.AreEqual(new[] { "Resize 90 60 300 210", "sized", "moved" }, printed, string.Join(" | ", printed));
    }

    // a form that places and sizes itself, as programs written for Excel do: it is shown there, and Resize runs for the size alone.
    [TestMethod]
    [HostedRow]
    public Task AFormThatPlacesAndSizesItselfInInitialize_IsShownThere_AfterOneResize(UserFormHost host) => AFormThatPlacesAndSizesItselfInInitializeAsync(host, false);

    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public Task AFormThatPlacesAndSizesItselfInInitialize_IsShownThere_AfterOneResize_ThroughAnExternalHost(UserFormHost host)
        => AFormThatPlacesAndSizesItselfInInitializeAsync(host, true);

    private async Task AFormThatPlacesAndSizesItselfInInitializeAsync(UserFormHost host, bool external)
    {
        using var hosting = HostedUserForms.On(host, external);
        string[] code =
        [
            "Private Sub UserForm_Initialize()", "    Me.StartUpPosition = 0", "    Me.Left = 99", "    Me.Top = 51", "    Me.Width = 300", "    Debug.Print \"set\"", "End Sub",
            "Private Sub UserForm_Resize()", "    Debug.Print \"Resize \" & Me.StartUpPosition & \" \" & Me.Left & \" \" & Me.Top & \" \" & Me.Width", "End Sub",
        ];

        var printed = await RunWithCodeAsync(hosting.World, code,
            "ExampleView.Show vbModeless", "DoEvents", "Debug.Print \"shown \" & ExampleView.Left & \" \" & ExampleView.Top & \" \" & ExampleView.Width", "Unload ExampleView");

        CollectionAssert.AreEqual(new[] { "Resize 0 99 51 300", "set", "shown 99 51 300" }, printed, string.Join(" | ", printed));
    }
}
