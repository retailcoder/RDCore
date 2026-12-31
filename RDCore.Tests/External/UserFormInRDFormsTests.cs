using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Threading;
using NSubstitute;
using RDCore.External.Automation;
using RDCore.External.Forms;
using RDCore.External.Forms.RDForms;
using RDCore.Forms.Avalonia.Rendering;
using RDCore.Forms.Model;
using RDCore.SDK.Workspace.Forms;
using RDCore.Tests.Cli;
using System.Buffers.Binary;
using System.Globalization;
using FormDefinition = RDCore.External.Forms.FormDefinition;
using FormModel = RDCore.Forms.Model.FormDefinition;

namespace RDCore.Tests.External;

/// <summary>
/// A UserForm that RDForms hosts in the place of Microsoft Forms, on any platform: its designer's files are read as they are, and its program has Microsoft
/// Forms' names, points, values and events.
/// </summary>
[TestClass]
public sealed class UserFormInRDFormsTests
{
    private const int ClassNotRegistered = unchecked((int)0x80040154);

    // a form of every class of Microsoft Forms' controls, as Microsoft Forms stores it: Caption1 (Label), Entry (TextBox), Choices (ComboBox), Items (ListBox),
    // Toggle1 (CheckBox), Option1 (OptionButton), Go (CommandButton), and Outer (Frame), which holds OuterEntry (TextBox).
    private static ReadOnlyMemory<byte> AllControls => UnattendedRunTests.Fixture("AllControls.storage");

    internal static (string Name, string Source, FormDescriptor Designer) View(string caption, params string[] code)
    {
        const string header = "VERSION 5.00\r\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} View \r\n";
        var designer = header + $"   Caption         =   \"{caption}\"\r\n   ClientHeight    =   6000\r\n   ClientLeft      =   45\r\n   ClientTop       =   330\r\n"
            + "   ClientWidth     =   9000\r\n   OleObjectBlob   =   \"View.frx\":0000\r\n   StartUpPosition =   1  'CenterOwner\r\nEnd\r\n"
            + "Attribute VB_Name = \"View\"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\n"
            + "Attribute VB_PredeclaredId = True\r\nAttribute VB_Exposed = False\r\n";

        // the companion's header of 24 bytes, whose bytes 4 to 7 are the length of the storage after it.
        var companion = new byte[24 + AllControls.Length];
        BinaryPrimitives.WriteInt32LittleEndian(companion.AsSpan(4), AllControls.Length);
        AllControls.CopyTo(companion.AsMemory(24));
        return ("View", designer + "Option Explicit\r\n" + string.Join("\r\n", code) + "\r\n", FormDesigner.Read(designer, companion)!);
    }

    private static (IAutomationServer Automation, IFormHost Forms) Composed(MicrosoftFormsHost host, IFormHost? microsoftForms = null)
        => RDFormsHosting.Compose(UnavailableAutomationServer.Instance, microsoftForms ?? UnavailableFormHost.Instance,
            new FormsOptions { MSForms = host, Headless = true });

    internal static ModuleWorkspace.WorkspaceLibraries Libraries
    {
        get
        {
            var (automation, forms) = Composed(MicrosoftFormsHost.RDForms);
            return new(["MSForms"], UnattendedRunTests.Shipped, Outside: new RDCore.External.ExternalWorld(automation, RDCore.External.Native.UnavailableNativeLibraryHost.Instance) { Forms = forms });
        }
    }

    private static Task<string[]> RunAsync(string[] code, params string[] main)
        => ModuleWorkspace.RunAsync([], Program(main), Libraries, [View("View", code)]);

    internal static string Program(params string[] main)
        => string.Join("\r\n", ["Attribute VB_Name = \"Program\"", "Option Explicit", "Public Sub Main()", .. main, "End Sub", ""]);

    // where the form's designer leaves them all, the controls cover one another.
    private static readonly string[] Placed =
    [
        "Private Sub UserForm_Initialize()", "    Entry.Move 300, 10, 100, 20", "    Toggle1.Move 300, 40, 100, 20", "    Go.Move 300, 70, 100, 24", "End Sub",
    ];

    // what a program that shows the form modal prints, while its user acts on it, then closes it.
    private static async Task<string[]> RunAsTheUserActsAsync(string caption, Action<Window> act, params string[] code)
    {
        RDFormsUI.Start(RDFormsPlatform.Headless, string.Empty);
        var user = new RDFormsProgram();
        var acting = RDFormsUI.Run(user, () => Window.WindowOpenedEvent.AddClassHandler<Window>((window, _) =>
        {
            if (window.Title == caption)
            {
                Dispatcher.UIThread.Post(() => ActThenClose(window), DispatcherPriority.Background);
            }
        }));
        try
        {
            return await ModuleWorkspace.RunAsync([], Program("    View.Show", "    Debug.Print \"closed\""), Libraries, [View(caption, [.. code.TakeWhile(line => line.Contains(" WithEvents ", StringComparison.Ordinal)), .. Placed,
                    .. code.SkipWhile(line => line.Contains(" WithEvents ", StringComparison.Ordinal))])])
                .WaitAsync(TimeSpan.FromSeconds(30));
        }
        finally
        {
            RDFormsUI.Run(user, acting.Dispose);
        }

        void ActThenClose(Window window)
        {
            try
            {
                act(window);
            }
            finally
            {
                // as a user closes it: Window.Close raises nothing and leaves the modal Show waiting.
                ((RDFormsFormWindow)window).UnloadRequestHandler!(0);
            }
        }
    }

    // where the middle of a control is, in the window.
    private static Point MiddleOf(Window window, string control)
    {
        var view = ((RDFormsFormWindow)window).View;
        var shown = view.ControlOf(view.Form.Find(control)!)!;
        return shown.TranslatePoint(new Point(shown.Bounds.Width / 2, shown.Bounds.Height / 2), window)!.Value;
    }

    private static void Click(Window window, string control)
    {
        var at = MiddleOf(window, control);
        window.MouseDown(at, MouseButton.Left);

        // the press moves the focus, and what that runs can unload the form: the desktop sends nothing more to a window that is closed.
        if (window.IsVisible)
        {
            window.MouseUp(at, MouseButton.Left);
        }

        Dispatcher.UIThread.RunJobs();
    }

    // the lines, without the space MS-VBA prints around a number.
    private static void AssertPrinted(string[] expected, string[] printed)
        => Assert.AreEqual(string.Join(" | ", expected), string.Join(" | ", printed.Select(line => line.Trim().Replace("  ", " ", StringComparison.Ordinal))));

    [TestMethod]
    public async Task AUserForm_RunsItsInitialize_AndItsControlsAreMicrosoftForms()
    {
        var printed = await RunAsync(["Private Sub UserForm_Initialize()", "    Entry.Text = \"made\"", "    Debug.Print \"Initialize\"", "End Sub"],
            "Dim box As MSForms.TextBox",
            "Load View",
            "Set box = View.Entry",
            "Debug.Print box.Text & \" \" & box.Value & \" \" & box",
            "Debug.Print TypeName(View.Entry) & \" \" & TypeName(View.Go) & \" \" & TypeName(View.Controls(\"Outer\"))",
            "Debug.Print TypeOf View.Entry Is MSForms.TextBox; TypeOf View.Entry Is MSForms.Control; TypeOf View.Entry Is MSForms.ComboBox",
            "Debug.Print View.Controls(\"Entry\") Is View.Entry",
            "Unload View");

        AssertPrinted(["Initialize", "made made made", "TextBox CommandButton Frame", "TrueTrueFalse", "True"], printed);
    }

    // the sizes the form's designer stores, in points.
    [TestMethod]
    public async Task ItsPositionsAndSizes_AreInPoints()
    {
        var printed = await RunAsync([],
            "Load View",
            "Debug.Print View.Outer.Width; View.Outer.Height; View.Toggle1.Width",
            "Debug.Print View.InsideWidth; View.InsideHeight",
            "View.Entry.Left = 30: View.Entry.Move , 15, 90",
            "Debug.Print View.Entry.Left; View.Entry.Top; View.Entry.Width; TypeName(View.Entry.Left)",
            "View.Width = 300: View.Height = 210",
            "Debug.Print View.Width; View.Height",
            "Unload View");

        AssertPrinted(["216 144 108", "450 300", "30 15 90 Single", "300 210"], printed);
    }

    [TestMethod]
    public async Task ANewSize_RunsResizeOnce_InsideTheAssignment()
    {
        var printed = await RunAsync(["Private Sub UserForm_Resize()", "    Debug.Print \"Resize\"; Me.Width; Me.Height", "End Sub"],
            "View.Show vbModeless", "View.Move 0, 0, 300, 210", "Debug.Print \"sized\"", "View.Left = 30", "Debug.Print \"moved\"", "Unload View");

        AssertPrinted(["Resize 300 210", "sized", "moved"], printed);
    }

    // the designer's size is 600.8 by 400.8 pixels. Resize is for another number of pixels, and what is written is read back (the rows of FormSizeTests and
    // FormHostingTests, which Microsoft Forms runs).
    [TestMethod]
    public void ASideThatIsWritten_IsReadBack_AndOnlyAnotherSizeRunsResize()
    {
        var host = new RDFormsFormHost(new RDFormsAutomationServer(RDFormsPlatform.Headless));
        var form = host.Create(Definition(AllControls) with { ClientLeft = 10, ClientTop = 10, ClientWidth = 450.6, ClientHeight = 300.6 });
        try
        {
            var sizes = new List<float>();
            var sink = Substitute.For<IAutomationEventSink>();
            sink.When(heard => heard.OnEvent(Arg.Is<AutomationEvent>(raised => raised.Name == FormWindowEvents.Resize))).Do(_ => sizes.Add((float)host.GetBounds(form).Width));
            host.Server.Advise(form, sink);
            var designed = host.GetBounds(form);

            host.SetBounds(form, designed);
            host.SetBounds(form, designed with { Left = 99, Top = 51 });
            host.SetBounds(form, host.GetBounds(form) with { Width = -10 });
            Assert.AreEqual(designed with { Left = 99, Top = 51 }, host.GetBounds(form), "no size was given");
            Assert.AreEqual(0, sizes.Count, "no size was given");

            host.SetBounds(form, host.GetBounds(form) with { Width = 300 });
            host.SetBounds(form, host.GetBounds(form) with { Width = 300.1 });
            CollectionAssert.AreEqual(new[] { 300f }, sizes, "0.1 point is no other pixel");
            Assert.AreEqual(300.1f, (float)host.GetBounds(form).Width);
        }
        finally
        {
            host.Destroy(form);
        }
    }

    // Change, then Click, when the code changes a value; BeforeUpdate and AfterUpdate are for the user's.
    [TestMethod]
    [DataRow("View.Entry.Text = \"a\"", new[] { "Entry_Change" }, DisplayName = "a TextBox")]
    [DataRow("View.Toggle1.Value = True", new[] { "Toggle1_Change", "Toggle1_Click" }, DisplayName = "a CheckBox")]
    [DataRow("View.Option1.Value = True: View.Option1.Value = False", new[] { "Option1_Change", "Option1_Click", "Option1_Change" }, DisplayName = "an OptionButton")]
    [DataRow("View.Items.AddItem \"a\": View.Items.ListIndex = 0", new[] { "Items_Change", "Items_Click" }, DisplayName = "a ListBox")]
    [DataRow("View.Choices.AddItem \"a\": View.Choices.ListIndex = 0", new[] { "Choices_Change", "Choices_Click" }, DisplayName = "a ComboBox")]
    [DataRow("View.Choices.Text = \"typed\"", new[] { "Choices_Change" }, DisplayName = "a ComboBox's text")]
    public async Task AValueThatTheCodeChanges_RunsItsHandlers_InOrder(string change, string[] expected)
    {
        var printed = await RunAsync(HandlersOf("Entry", "Toggle1", "Option1", "Items", "Choices"), "Load View", change, "Debug.Print \"done\"", "Unload View");

        AssertPrinted([.. expected, "done"], printed);
    }

    // the handlers of a control's events that take no argument, and of the two that can be cancelled: each prints its name.
    private static string[] HandlersOf(params string[] controls) => [.. controls.SelectMany(control => new[]
        {
            ("Change", ""), ("Click", ""), ("Enter", ""), ("AfterUpdate", ""),
            ("BeforeUpdate", "ByVal Cancel As MSForms.ReturnBoolean"), ("Exit", "ByVal Cancel As MSForms.ReturnBoolean"),
        }
        .Where(handled => (control, handled.Item1) is not ("Entry" or "OuterEntry", "Click"))
        .SelectMany(handled => new[] { $"Private Sub {control}_{handled.Item1}({handled.Item2})", $"    Debug.Print \"{control}_{handled.Item1}\"", "End Sub" }))];

    [TestMethod]
    public async Task AList_TakesItsItems_AndGivesTheOneSelected()
    {
        var printed = await RunAsync([],
            "Load View",
            "View.Items.AddItem \"a\": View.Items.AddItem \"c\": View.Items.AddItem \"b\", 1",
            "Debug.Print View.Items.ListCount; View.Items.ListIndex; TypeName(View.Items.ListCount)",
            "View.Items.ListIndex = 1",
            "Debug.Print View.Items.Text & \" \" & View.Items.Value & \" \" & View.Items.List(2) & \" \" & View.Items.List(0, 0)",
            "View.Items.RemoveItem 0",
            "Debug.Print View.Items.ListCount; View.Items.ListIndex",
            "View.Items.Clear",
            "Debug.Print View.Items.ListCount",
            "Unload View");

        AssertPrinted(["3 -1 Long", "b b c a", "2 0", "0"], printed);
    }

    // a caption is literal, and its access key is a property of its own.
    [TestMethod]
    public async Task ACaption_IsWhatItWasGiven_WithItsAccessKeyApart()
    {
        var printed = await RunAsync([],
            "Load View",
            "View.Go.Caption = \"Save & go\": View.Go.Accelerator = \"g\"",
            "Debug.Print View.Go.Caption & \"|\" & View.Go.Accelerator",
            "View.Go.Caption = \"Go\"",
            "Debug.Print View.Go.Caption & \"|\" & View.Go.Accelerator",
            "View.Caption = \"This & that\"",
            "Debug.Print View.Caption",
            "Unload View");

        AssertPrinted(["Save & go|g", "Go|g", "This & that"], printed);
    }

    // a member RDForms has nothing for, one whose value it would make up, and one Microsoft Forms does not declare, are the same error.
    [TestMethod]
    [DataRow("Debug.Print o.Entry.CurTargetX")]
    [DataRow("Debug.Print o.Outer.SpecialEffect")]
    [DataRow("Debug.Print o.Items.List(0, 1)")]
    [DataRow("Debug.Print o.Items.SelectedIndex")]
    [DataRow("Debug.Print o.Entry.ToolTipText")]
    [DataRow("Debug.Print o.Nobody")]
    [DataRow("o.Items.ListCount = 3")]
    public async Task AMemberThatIsNotThere_IsError438(string use)
    {
        var printed = await RunAsync([], "Dim o As Object", "Set o = View", "o.Items.AddItem \"a\"", "On Error Resume Next", use, "Debug.Print Err.Number", "Unload View");

        AssertPrinted(["438"], printed);
    }

    [TestMethod]
    public async Task ControlsAdd_MakesAControl_ThatItsVariableHears()
    {
        var printed = await RunAsync(
            [
                "Public WithEvents Added As MSForms.CheckBox",
                "Private Sub Added_Change()", "    Debug.Print \"Change\"", "End Sub",
                "Private Sub Added_Click()", "    Debug.Print \"Click\"", "End Sub",
                "Public Sub AddOne()", "    Set Added = Me.Controls.Add(\"Forms.CheckBox.1\")", "End Sub",
            ],
            "Dim count As Long",
            "count = View.Controls.Count",
            "View.AddOne",
            "Debug.Print View.Added.Name; View.Controls.Count - count; View.Added.Visible",
            "View.Added.Value = True",
            "View.Controls.Remove \"CheckBox1\"",
            "Debug.Print View.Controls.Count - count",
            "On Error Resume Next",
            "View.Controls.Add \"Forms.Nope.1\"",
            "Debug.Print Err.Number",
            "Unload View");

        AssertPrinted(["CheckBox1 1 True", "Change", "Click", "0", "-2147221005"], printed);
    }

    // as Me.Controls, which is typed, and as an Object.
    [TestMethod]
    [DataRow("Me.Controls")]
    [DataRow("late")]
    public async Task ForEach_GoesThroughTheControls(string controls)
    {
        var printed = await RunAsync(
            [
                "Public Sub HideBoxes()", "    Dim c As MSForms.Control, late As Object, n As Long", "    Set late = Me.Controls",
                $"    For Each c In {controls}", "        n = n + 1", "        If TypeOf c Is MSForms.TextBox Then c.Visible = False", "    Next",
                "    Debug.Print n = Me.Controls.Count; Entry.Visible; Go.Visible", "End Sub",
            ],
            "View.HideBoxes", "Unload View");

        AssertPrinted(["TrueFalseTrue"], printed);
    }

    // the close button asks the form, which can refuse; Unload Me in a handler ends the Show that waits.
    [TestMethod]
    [DoNotParallelize]
    public async Task AModalForm_WaitsForItsUser_WhoClicksAButton()
    {
        var printed = await RunAsTheUserActsAsync("The user clicks", window => Click(window, "Go"),
            "Private Sub UserForm_Activate()", "    Debug.Print \"Activate\"", "End Sub",
            "Private Sub Go_Click()", "    Debug.Print \"Go\"", "    Unload Me", "End Sub",
            "Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)", "    Debug.Print \"QueryClose\"; CloseMode", "End Sub",
            "Private Sub UserForm_Terminate()", "    Debug.Print \"Terminate\"", "End Sub");

        AssertPrinted(["Activate", "Go", "QueryClose 1", "Terminate", "closed"], printed);
    }

    // a check box that its user clicks: Change, Click, BeforeUpdate, AfterUpdate, then Exit as the form closes.
    [TestMethod]
    [DoNotParallelize]
    public async Task ACheckBoxThatTheUserClicks_IsUpdatedAtOnce()
    {
        var printed = await RunAsTheUserActsAsync("The user checks", window => Click(window, "Toggle1"), HandlersOf("Toggle1"));

        AssertPrinted(["Toggle1_Enter", "Toggle1_Change", "Toggle1_Click", "Toggle1_BeforeUpdate", "Toggle1_AfterUpdate", "Toggle1_Exit", "closed"], printed);
    }

    // a text is updated as the focus leaves it, before its Exit.
    [TestMethod]
    [DoNotParallelize]
    public async Task ATextThatTheUserTypes_IsUpdatedAsTheFocusLeavesIt()
    {
        var printed = await RunAsTheUserActsAsync("The user types", window =>
            {
                Click(window, "Entry");
                window.KeyTextInput("a");
                Click(window, "Toggle1");
            }, HandlersOf("Entry"));

        AssertPrinted(["Entry_Enter", "Entry_Change", "Entry_BeforeUpdate", "Entry_AfterUpdate", "Entry_Exit", "closed"], printed);
    }

    // Cancel is an object with a Value: an Exit it cancels keeps the focus, and does not update the text again.
    [TestMethod]
    [DoNotParallelize]
    public async Task AnExitThatIsCancelled_KeepsTheFocus_AndTheTextIsUpdatedOnce()
    {
        var printed = await RunAsTheUserActsAsync("The user stays", window =>
            {
                Click(window, "Entry");
                window.KeyTextInput("a");
                Click(window, "Toggle1");
                Click(window, "Toggle1");
            },
            "Private Sub Entry_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)", "    Debug.Print \"BeforeUpdate\"", "End Sub",
            "Private Sub Entry_Exit(ByVal Cancel As MSForms.ReturnBoolean)", "    Static asked As Long", "    asked = asked + 1", "    Cancel = asked = 1",
            "    Debug.Print \"Exit \" & Cancel.Value", "End Sub",
            "Private Sub Toggle1_Enter()", "    Debug.Print \"Toggle1_Enter\"", "End Sub");

        AssertPrinted(["BeforeUpdate", "Exit True", "Exit False", "Toggle1_Enter", "closed"], printed);
    }

    // no MS-VBA row says what these do: the unload under way is not started again, nor is an event that waits for its handler, and each other event is raised once.
    [TestMethod]
    [DoNotParallelize]
    [DataRow("Entry_Change", "Change QueryClose BeforeUpdate AfterUpdate Exit Terminate")]
    [DataRow("Entry_BeforeUpdate", "Change BeforeUpdate QueryClose Exit Terminate")]
    [DataRow("Entry_AfterUpdate", "Change BeforeUpdate AfterUpdate QueryClose Exit Terminate")]
    [DataRow("Entry_Exit", "Change BeforeUpdate AfterUpdate Exit QueryClose Terminate")]
    [DataRow("UserForm_QueryClose", "Change BeforeUpdate AfterUpdate Exit QueryClose Terminate")]
    public async Task UnloadMe_InAHandler_UnloadsTheFormOnce(string handler, string expected)
    {
        var printed = await RunAsTheUserActsAsync($"Unloaded in {handler}", window =>
            {
                Click(window, "Entry");
                foreach (var act in new Action[] { () => window.KeyTextInput("a"), () => Click(window, "Toggle1") })
                {
                    if (window.IsVisible)
                    {
                        act();
                    }
                }
            },
            [.. new[]
            {
                ("Entry", "Change", ""), ("Entry", "BeforeUpdate", "ByVal Cancel As MSForms.ReturnBoolean"), ("Entry", "AfterUpdate", ""),
                ("Entry", "Exit", "ByVal Cancel As MSForms.ReturnBoolean"), ("UserForm", "QueryClose", "Cancel As Integer, CloseMode As Integer"), ("UserForm", "Terminate", ""),
            }.SelectMany(raised => new[]
            {
                $"Private Sub {raised.Item1}_{raised.Item2}({raised.Item3})", $"    Debug.Print \"{raised.Item2}\"",
                handler == $"{raised.Item1}_{raised.Item2}" ? "    Unload Me" : "", "End Sub",
            })]);

        AssertPrinted([.. expected.Split(' '), "closed"], printed);
    }

    // a tab that the user clicks: the event has the page's index, which Microsoft Forms declares too.
    [TestMethod]
    [DoNotParallelize]
    public async Task ATabThatTheUserClicks_RunsTheMultiPagesClick_WithItsIndex()
    {
        var printed = await RunAsTheUserActsAsync("The user turns the page", window =>
            {
                Click(window, "Go");
                window.KeyPress(Key.Tab, RawInputModifiers.Control, PhysicalKey.Tab, null);
                Dispatcher.UIThread.RunJobs();
            },
            "Private WithEvents Pages1 As MSForms.MultiPage",
            "Private Sub Go_Click()", "    Set Pages1 = Me.Controls.Add(\"Forms.MultiPage.1\")", "    Pages1.SetFocus", "End Sub",
            "Private Sub Pages1_Click(ByVal Index As Long)", "    Debug.Print \"Click\"; Index", "End Sub");

        AssertPrinted(["Click 1", "closed"], printed);
    }

    // an event raised with other parameters than its library declares is refused, by its name: none that RDForms raises on a UserForm is.
    [TestMethod]
    public void EveryEventThatIsRaised_HasTheParametersMicrosoftFormsDeclares()
    {
        var host = new RDFormsFormHost(new RDFormsAutomationServer(RDFormsPlatform.Headless));
        var form = host.Create(Definition(AllControls));
        try
        {
            var refused = RDFormsUI.Run(host.Server.Program, () =>
            {
                var hosted = RDFormsAutomationServer.HandleOf(form).Form;
                foreach (var progId in new[] { "Image", "MultiPage", "TabStrip", "ToggleButton", "SpinButton", "ScrollBar" })
                {
                    _ = host.Server.Invoke(hosted.Controls, "Add", AutomationInvocation.Method, [$"Forms.{progId}.1"], [false], CultureInfo.InvariantCulture);
                }

                var messages = new List<string>();
                var raised = 0;
                foreach (var component in hosted.Model.Components.ToList())
                {
                    // a tab's click is of the control's window, not of its class.
                    EventDefinition[] ofTabs = component.Class == ComponentClasses.MultiPage || component.Class == ComponentClasses.TabStrip ? [Events.TabClick] : [];
                    foreach (var definition in component.Class.Events.Where(definition => definition.IsRaised).Union(ofTabs))
                    {
                        raised++;
                        try
                        {
                            hosted.Raise(component, definition, [.. definition.Parameters.Select(ValueOf)]);
                        }
                        catch (AutomationException refusal)
                        {
                            messages.Add(refusal.Message);
                        }
                    }
                }

                Assert.AreNotEqual(0, raised);
                return messages;
            });

            Assert.AreEqual(string.Empty, string.Join(Environment.NewLine, refused));
        }
        finally
        {
            host.Destroy(form);
        }

        static FormValue ValueOf(EventParameter parameter) => parameter.TypeName switch
        {
            "Integer" => FormValue.FromInteger(0),
            "Long" => FormValue.FromLong(0),
            "Single" => FormValue.FromSingle(0),
            "Boolean" => FormValue.FromBoolean(false),
            "String" => FormValue.FromString(string.Empty),
            _ => FormValue.Nothing,
        };
    }

    // KeyAscii is an object too, and 0 in it stops the character; the mouse is in points.
    [TestMethod]
    [DoNotParallelize]
    public async Task AKeyThatAHandlerStops_IsNotTyped_AndTheMouseIsInPoints()
    {
        var printed = await RunAsTheUserActsAsync("The user presses", window =>
            {
                Click(window, "Entry");
                window.KeyTextInput("a");
                window.KeyTextInput("b");
                window.MouseDown(new Point(599, 399), MouseButton.Left);
            },
            "Private Sub Entry_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)", "    If KeyAscii = 97 Then KeyAscii = 0", "End Sub",
            "Private Sub UserForm_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)",
            "    Debug.Print Entry.Text; X; Y", "End Sub");

        AssertPrinted(["b 449.25 299.25", "closed"], printed);
    }

    private static FormDefinition Definition(ReadOnlyMemory<byte> state) => new("View", state) { Caption = "View" };

    [TestMethod]
    [DataRow(MicrosoftFormsHost.Off)]
    [DataRow(MicrosoftFormsHost.Native)]
    public void AUserForm_WithRDFormsNotSetToHostIt_IsNotHostedByIt(MicrosoftFormsHost host)
    {
        var (_, forms) = Composed(host);

        Assert.AreEqual(ClassNotRegistered, Assert.ThrowsExactly<AutomationException>(() => forms.Create(Definition(AllControls))).HResult);
        Assert.IsTrue(forms.HostsVisualBasic6Forms, "the two settings are apart");
    }

    [TestMethod]
    public void AUserForm_SetToMicrosoftForms_IsMadeByThem()
    {
        var made = new object();
        var native = NSubstitute.Substitute.For<IFormHost>();
        NSubstitute.SubstituteExtensions.Returns(native.Create(NSubstitute.Arg.Any<FormDefinition>()), made);

        Assert.AreSame(made, Composed(MicrosoftFormsHost.Native, native).Forms.Create(Definition(AllControls)));
    }

    [TestMethod]
    public void VisualBasicFormsTurnedOff_LeavesTheUserFormsToRDForms()
    {
        var (automation, forms) = RDFormsHosting.Compose(UnavailableAutomationServer.Instance, UnavailableFormHost.Instance,
            new FormsOptions { VB = VisualBasicFormsHost.Off, MSForms = MicrosoftFormsHost.RDForms, Headless = true });

        var form = forms.Create(Definition(AllControls));
        try
        {
            Assert.AreEqual("MSForms.UserForm", automation.ClassNameOf(form));
            Assert.IsFalse(forms.HostsVisualBasic6Forms);
            _ = Assert.ThrowsExactly<AutomationException>(() => forms.Create(Definition(default) with { Kind = FormDesignerKind.VisualBasic6 }));
        }
        finally
        {
            forms.Destroy(form);
        }
    }

    [TestMethod]
    [OSCondition(ConditionMode.Exclude, OperatingSystems.Windows)]
    public void OffWindows_AUserFormIsHosted_WithNoSetting()
    {
        var (automation, forms) = RDFormsHosting.Compose(UnavailableAutomationServer.Instance, UnavailableFormHost.Instance, new FormsOptions { Headless = true });
        var form = forms.Create(Definition(AllControls));
        try
        {
            Assert.AreEqual("MSForms.UserForm", automation.ClassNameOf(form));
        }
        finally
        {
            forms.Destroy(form);
        }
    }

    // the error names the control, and the setting that has Microsoft Forms host the form.
    [TestMethod]
    public void AnActiveXControl_IsRefused_ByItsName()
    {
        var root = new ComponentInstance(ComponentClasses.Form, "View");
        root.UnmodelledContents.Add(new UnmodelledComponent("{12345678-1234-1234-1234-123456789ABC}", "Chart1", 0, string.Empty));

        var refused = Assert.ThrowsExactly<AutomationException>(() => RDFormsUserForm.RequireHostable("View", root));

        StringAssert.Contains(refused.Message, "Chart1");
        StringAssert.Contains(refused.Message, "Forms:MSForms");
    }

    // the option buttons of a container are one group in RDForms, which is what one name for them all is.
    [TestMethod]
    [DataRow("", "", false, DisplayName = "no group name")]
    [DataRow("size", "Size", false, DisplayName = "one group name")]
    [DataRow("size", "colour", true, DisplayName = "two group names")]
    [DataRow("size", "", true, DisplayName = "a group name on one of them")]
    public void OptionButtonsOfSeveralGroups_AreRefused(string first, string second, bool refused)
    {
        var form = new FormModel(new ComponentInstance(ComponentClasses.Form, "View"));
        foreach (var (name, group) in new[] { ("Option1", first), ("Option2", second) })
        {
            var button = form.AddControl(ComponentClasses.OptionButton, name);
            if (group.Length > 0)
            {
                button.UnmodelledProperties.Add(new UnmodelledProperty("GroupName", group));
            }
        }

        if (refused)
        {
            StringAssert.Contains(Assert.ThrowsExactly<AutomationException>(() => RDFormsUserForm.RequireHostable("View", form.Root)).Message, "GroupName");
        }
        else
        {
            RDFormsUserForm.RequireHostable("View", form.Root);
        }
    }

    [TestMethod]
    public void AStateThatCannotBeRead_IsAnErrorThatNamesTheForm()
    {
        var (_, forms) = Composed(MicrosoftFormsHost.RDForms);

        var failure = Assert.ThrowsExactly<AutomationException>(() => forms.Create(Definition(new byte[] { 1, 2, 3 })));

        StringAssert.Contains(failure.Message, "View");
    }
}
