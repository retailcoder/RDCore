using System.IO.Abstractions.TestingHelpers;
using System.Text.RegularExpressions;
using RDCore.Parsing;
using RDCore.SDK.Client;
using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Model.Source;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Model.Symbols.Abstract;
using RDCore.SDK.Runtime.Libraries;
using RDCore.SDK.Semantics.Refactoring;
using RDCore.SDK.Workspace;
using RDCore.SDK.Workspace.Forms;
using RDCore.Symbols;
using RDCore.Tests.Cli;
using RDCore.Tests.Runtime.Libraries;

namespace RDCore.Tests.Symbols;

/// <summary>
/// The code that has another meaning once a form is ported to RDForms (<see cref="FormPorter"/>): a member, a type, a ProgID or an event handler that the port
/// map has another name, value or unit for, however the code reaches it, in the form's module or in another that may use the form. It is rewritten where what it
/// is of is shown to be the form's, and refuses the form elsewhere. The same names stand when they are bound to something else.
/// </summary>
[TestClass]
public sealed class FormPortCodeTests
{
    private static readonly Uri Root = new("file://rdcore-test");

    internal static Uri ModuleOf(string name) => SymbolUri.Module(Root, name);

    // what the port reads of a UserForm whose ListBox List1 has the given SelectionMode, MSForms' MultiSelect: which map rows' NeverRaisedWhen hold for its
    // controls.
    internal static Func<string, RDCore.Forms.Porting.EventSuppression, bool> SuppressionsOfAList1(RDCore.Forms.Model.SelectionMode selectionMode)
    {
        var root = new RDCore.Forms.Model.ComponentInstance(RDCore.Forms.Model.ComponentClasses.Form, "Dialog");
        new RDCore.Forms.Model.ComponentInstance(RDCore.Forms.Model.ComponentClasses.ListBox, "List1")
            .Set(RDCore.Forms.Model.Properties.SelectionMode, selectionMode).SetContainer(root);
        return FormPorter.SuppressionsOf(new RDCore.Forms.Model.FormDefinition(root));
    }

    private static string Lines(params string[] lines) => string.Join("\r\n", lines) + "\r\n";

    // the VB library a VB6 project sees, and the one a VBA project's UserForm reference gives it.
    private static readonly Lazy<IReadOnlyList<Symbol>> Libraries = new(() => [.. new LibrarySymbolProvider(Root,
        LibrarySymbolProvider.Load(ShippedLibrariesTests.Platform, [new RDCoreReference { Name = "MSForms" }], SupportedLanguages.VB6), true).ProvideSymbols()]);

    // the modules of a project, by their file names, and what their names are bound to.
    internal static (WorkspaceComposition Composition, IReadOnlyList<ParsedModule> Modules) Compose(params (string File, string Source)[] files)
        => Compose([.. files.Select(file => (file.File, file.Source, ReadOnlyMemory<byte>.Empty))]);

    // designers gives a file the designer its parse has, in place of the one its text and companion declare.
    internal static (WorkspaceComposition Composition, IReadOnlyList<ParsedModule> Modules) Compose(
        IReadOnlyList<(string File, string Source, ReadOnlyMemory<byte> Companion)> files, Func<string, FormDescriptor?>? designers = null)
    {
        var modules = files.SelectMany(file =>
        {
            var uri = new Uri(Path.Combine(Path.GetTempPath(), "rdcore-form-porter", file.File));
            var parse = new ModuleParser().Parse(uri, file.Source) with
            {
                Designer = designers?.Invoke(file.File) ?? FormDesigner.Read(file.File, file.Source, file.Companion, out _),
            };
            return parse.SyntaxTree is null
                ? []
                : ParsedModules.Of(Root, uri, parse, Path.GetFileNameWithoutExtension(file.File), ModuleKinds.Of(null, file.Source, file.File));
        }).ToArray();
        return (WorkspaceSymbolResolver.ComposeWithScopes(Root, modules.Select(module => (module.Uri, module.Kind, module.Parse)), new IntrinsicSymbolResolver(),
            true, libraries: Libraries.Value), modules);
    }

    private static string Board(params string[] code) => Lines([
        "VERSION 5.00",
        "Begin VB.Form Board ",
        "   Caption         =   \"Board\"",
        "   Begin VB.CommandButton cmdOK ",
        "      Height          =   330",
        "   End",
        "   Begin VB.Label Cell ",
        "      Index           =   0",
        "   End",
        "   Begin VB.CheckBox Check1 ",
        "      Height          =   330",
        "   End",
        "   Begin VB.CheckBox Many ",
        "      Index           =   0",
        "   End",
        "   Begin VB.OptionButton Option1 ",
        "      Height          =   330",
        "   End",
        "   Begin VB.Image Image1 ",
        "      Height          =   330",
        "   End",
        "   Begin VB.TextBox Text1 ",
        "      Height          =   330",
        "   End",
        "   Begin VB.ComboBox Combo1 ",
        "      Height          =   330",
        "   End",
        "   Begin VB.ListBox List1 ",
        "      Height          =   330",
        "   End",
        "   Begin VB.OptionButton Opt ",
        "      Index           =   0",
        "   End",
        "End",
        "Attribute VB_Name = \"Board\"",
        "Attribute VB_PredeclaredId = True",
        "Option Explicit",
        .. code]);

    private static string Other(params string[] code) => Lines([
        "VERSION 5.00",
        "Begin VB.Form Other ",
        "   Caption         =   \"Other\"",
        "   Begin VB.TextBox Text2 ",
        "      Height          =   330",
        "   End",
        "   Begin VB.TextBox Text3 ",
        "      Index           =   0",
        "   End",
        "End",
        "Attribute VB_Name = \"Other\"",
        "Attribute VB_PredeclaredId = True",
        "Option Explicit",
        .. code]);

    private static string UserForm(params string[] code) => Lines([
        "VERSION 5.00",
        "Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Dialog ",
        "   Caption         =   \"Dialog\"",
        "End",
        "Attribute VB_Name = \"Dialog\"",
        "Attribute VB_PredeclaredId = True",
        "Option Explicit",
        .. code]);

    private static readonly string Widget = Lines("VERSION 1.0 CLASS", "BEGIN", "  MultiUse = -1  'True", "END", "Attribute VB_Name = \"Widget\"", "Public Left As Long");

    private static string[] Procedure(string statements)
        => ["Public Sub Run(ByVal ctl As Object, ByRef n As Long, ByVal s As String)", .. statements.Split(" | "), "End Sub"];

    // what the refusal says is written at each place, in order; empty when the form is ported.
    private static string RefusedFor(string form, params (string File, string Source)[] files)
    {
        var port = Port(form, files);
        if (port.Refusal is null)
        {
            return string.Empty;
        }

        Assert.AreEqual("portForm.codeNotPorted", port.Refusal.Code, port.Refusal.Message);
        Assert.IsTrue(port.Edit.DocumentChanges is null || !port.Edit.DocumentChanges.Any(), "a refusal edits nothing");
        return string.Join(", ", Regex.Matches(port.Refusal.Message, @"\d+ \(([^)]*)\)").Select(match => match.Groups[1].Value));
    }

    private static FormPort Port(string form, params (string File, string Source)[] files)
    {
        var (composition, modules) = Compose(files);
        var file = new Uri(Path.Combine(Path.GetTempPath(), "rdcore-form-porter", $"{form}.frm"));
        return FormPorter.Port(
            new FormPortRequest(ModuleOf(form), file, files.Single(each => each.File == $"{form}.frm").Source, false, _ => false, null), composition, modules);
    }

    // the statements between the header of Run and its end, in the files the port leaves.
    private static async Task<string> Rewritten(string form, string module, params (string File, string Source)[] files)
    {
        var folder = Path.Combine(Path.GetTempPath(), "rdcore-form-porter");
        var port = Port(form, files);
        Assert.IsFalse(port.IsRefused, port.Refusal?.Message);
        var fileSystem = new MockFileSystem(files.ToDictionary(file => Path.Combine(folder, file.File), file => new MockFileData(file.Source)));
        var applied = await new WorkspaceEditFiles(fileSystem, ModuleFileText.DefaultAnsiCodePage).ApplyAsync(port.Edit, _ => null, CancellationToken.None);
        Assert.IsTrue(applied.Applied, applied.FailureReason);
        var lines = fileSystem.File.ReadAllText(Path.Combine(folder, module)).Split("\r\n").ToList();
        var start = lines.FindIndex(line => line.StartsWith("Public Sub Run(", StringComparison.Ordinal)) + 1;
        return string.Join(" | ", lines.Skip(start).TakeWhile(line => line != "End Sub"));
    }

    private static Task<string> RewrittenInBoard(string statements, params string[] more)
        => Rewritten("Board", "Board.rdform", ("Board.frm", Board([.. Procedure(statements), .. more])));

    // a form with a control of each class that has a member RDForms renames.
    private static string Pad(params string[] code) => Lines([
        "VERSION 5.00",
        "Begin VB.Form Pad ",
        "   Caption         =   \"Pad\"",
        .. new[] { "CommandButton cmdOK", "CheckBox Check1", "OptionButton Option1", "ListBox List1", "ComboBox Combo1", "FileListBox File1", "PictureBox Picture1",
            "Shape Shape1", "Line Line1" }.SelectMany(control => new[] { $"   Begin VB.{control} ", "   End" }),
        "End",
        "Attribute VB_Name = \"Pad\"",
        "Attribute VB_PredeclaredId = True",
        "Option Explicit",
        .. code]);

    // a member RDForms has under another name, its values the same, takes that name wherever its object is shown to be the form or a control of it.
    [TestMethod]
    [DataRow("List1.ListIndex = 0", "List1.SelectedIndex = 0")]
    [DataRow("n = Me.List1.ListIndex + Combo1.ListCount", "n = Me.List1.SelectedIndex + Combo1.ItemCount", DisplayName = "two on one line")]
    [DataRow("With List1 | .ListIndex = .ListCount - 1 | End With", "With List1 | .SelectedIndex = .ItemCount - 1 | End With")]
    [DataRow("For n = 0 To List1.ListCount - 1 | Next", "For n = 0 To List1.ItemCount - 1 | Next")]
    [DataRow("Dim l As ListBox | Set l = List1 | l.ListIndex = 0", "Dim l As RDForms.ListBox | Set l = List1 | l.SelectedIndex = 0")]
    [DataRow("n = List1.MultiSelect + File1.MultiSelect", "n = List1.SelectionMode + File1.SelectionMode")]
    [DataRow("n = Combo1.Style", "n = Combo1.DropDownStyle")]
    [DataRow("n = cmdOK.Style + Check1.Style + Option1.Style", "n = cmdOK.ButtonStyle + Check1.ButtonStyle + Option1.ButtonStyle")]
    [DataRow("Check1.Alignment = vbRightJustify | n = Option1.Alignment", "Check1.CheckAlign = vbRightJustify | n = Option1.CheckAlign")]
    [DataRow("Shape1.BorderStyle = 3 | Shape1.BorderWidth = 2", "Shape1.LineStyle = 3 | Shape1.LineWidth = 2")]
    [DataRow("Line1.BorderStyle = 3 | Line1.BorderWidth = 2", "Line1.LineStyle = 3 | Line1.LineWidth = 2")]
    [DataRow("Picture1.DrawWidth = 2", "Picture1.LineWidth = 2")]
    [DataRow("DrawWidth = 2 | Me.DrawWidth = 2 | Pad.DrawWidth = 2", "LineWidth = 2 | Me.LineWidth = 2 | Pad.LineWidth = 2", DisplayName = "the form's own")]
    [DataRow("cmdOK.Left = DrawWidth + n", "cmdOK.Left = (LineWidth + n) / 15", DisplayName = "first in a length")]
    [DataRow("cmdOK.Left = List1.ListIndex", "cmdOK.Left = List1.SelectedIndex / 15", DisplayName = "a length")]
    public async Task AMemberRDFormsRenames_TakesItsNewName(string statements, string written)
        => Assert.AreEqual(written, await Rewritten("Pad", "Pad.rdform", ("Pad.frm", Pad(Procedure(statements)))));

    [TestMethod]
    public async Task AMemberRDFormsRenames_OfAParameterOfTheLibrarysClass_TakesItsNewName()
        => Assert.AreEqual("Private Sub Fill(ByVal lst As RDForms.ListBox) | lst.SelectedIndex = 0 | End Sub",
            await BoardAfterPort("Private Sub Fill(ByVal lst As ListBox) | lst.ListIndex = 0 | End Sub"));

    [TestMethod]
    public async Task AMemberRDFormsRenames_TakesItsNewNameInAnotherModule()
        => Assert.AreEqual("Pad.List1.SelectedIndex = 0 | Pad.LineWidth = 2", await Rewritten("Pad", "Helpers.bas", ("Pad.frm", Pad()),
            ("Helpers.bas", Lines(["Attribute VB_Name = \"Helpers\"", "Option Explicit", .. Procedure("Pad.List1.ListIndex = 0 | Pad.DrawWidth = 2")]))));

    // an object that may be another class's or another form's, and a new name the form's code already has: LineWidth would be the program's own variable.
    [TestMethod]
    [DataRow("Me.Controls(\"List1\").ListIndex = 0", "", "ListIndex")]
    [DataRow("Dim c As Control | Set c = List1 | c.ListIndex = 0", "", "ListIndex")]
    [DataRow("n = CallByName(List1, \"ListIndex\", VbGet)", "", "CallByName")]
    [DataRow("ctl.Style = 1", "", "Style")]
    [DataRow("ctl.Text = s", "", "Text")]
    [DataRow("Me.Controls(\"Combo1\").Text = s", "", "Text")]
    [DataRow("n = CallByName(Combo1, \"Text\", VbGet)", "", "CallByName")]
    [DataRow("Screen.ActiveForm.DrawWidth = 2", "", "DrawWidth")]
    [DataRow("Dim LineWidth As Long | DrawWidth = 2", "", "DrawWidth", DisplayName = "a local has the new name")]
    [DataRow("Me.DrawWidth = 2", "Private LineWidth As Long", "DrawWidth", DisplayName = "a variable of the form has the new name")]
    public void AMemberRDFormsRenames_RefusesTheForm_WhereTheNewNameMayBeAnothers(string statements, string declaration, string written)
        => Assert.AreEqual(written, RefusedFor("Pad", ("Pad.frm", Pad([declaration, .. Procedure(statements)]))));

    [TestMethod]
    [DataRow("s = Text1.Text & Combo1.Text & List1.Text", "s = Text1.Value & Combo1.Value & List1.Value")]
    [DataRow("With Text1 | .Text = s | End With", "With Text1 | .Value = s | End With")]
    public async Task AText_TakesItsNewName(string statements, string written) => Assert.AreEqual(written, await RewrittenInBoard(statements));

    [TestMethod]
    public async Task AText_TakesItsNewNameInAnotherModule()
        => Assert.AreEqual("Board.Text1.Value = s", await Rewritten("Board", "Helpers.bas", ("Board.frm", Board()),
            ("Helpers.bas", Lines(["Attribute VB_Name = \"Helpers\"", "Option Explicit", .. Procedure("Board.Text1.Text = s")]))));

    private static readonly string LineWidthModule =Lines("Attribute VB_Name = \"Module1\"", "Option Explicit", "Public Const LineWidth = 3");

    // the ported form's LineWidth would be read, or assigned, in place of the project's.
    [TestMethod]
    [DataRow("Me.DrawWidth = LineWidth", DisplayName = "given to the renamed member")]
    [DataRow("Picture1.DrawWidth = LineWidth", DisplayName = "given to a control's renamed member")]
    [DataRow("LineWidth = 5", DisplayName = "no renamed member is written")]
    public void ANewNameOfTheForm_WrittenAloneAndDeclaredOutsideIt_RefusesTheForm(string statements)
        => Assert.AreEqual("LineWidth", RefusedFor("Pad", ("Pad.frm", Pad(Procedure(statements))), ("Module1.bas", LineWidthModule)));

    [TestMethod]
    public void ANewNameOfTheForm_WrittenAloneAndNotDeclared_RefusesTheForm()
        => Assert.AreEqual("LineWidth", RefusedFor("Pad", ("Pad.frm", Pad(Procedure("n = LineWidth")))));

    [TestMethod]
    [DataRow("Dim LineWidth As Long | Me.DrawWidth = LineWidth", "Dim LineWidth As Long | Me.LineWidth = LineWidth", DisplayName = "a local of the name")]
    [DataRow("Me.DrawWidth = 2", "Me.LineWidth = 2", DisplayName = "the project's name is not written")]
    public async Task ANewNameOfTheForm_ThatTheFormDoesNotTake_IsPorted(string statements, string written)
        => Assert.AreEqual(written, await Rewritten("Pad", "Pad.rdform", ("Pad.frm", Pad(Procedure(statements))), ("Module1.bas", LineWidthModule)));

    [TestMethod]
    public async Task ANewNameOfTheForm_WrittenAloneInAnotherModule_IsNotTheForms()
        => Assert.AreEqual("n = LineWidth", await Rewritten("Pad", "Helpers.bas", ("Pad.frm", Pad()),
            ("Helpers.bas", Lines(["Attribute VB_Name = \"Helpers\"", "Option Explicit", .. Procedure("n = LineWidth")]))));

    [TestMethod]
    [DataRow("File1.ListIndex = 0 | n = File1.ListCount", DisplayName = "a FileListBox's, which keep their names")]
    [DataRow("Dim b As Basket | Set b = New Basket | b.ListIndex = 5", DisplayName = "a class of the project's")]
    [DataRow("Dim ListIndex As Long | ListIndex = 5", DisplayName = "a variable")]
    [DataRow("Style = 1", DisplayName = "a variable that is not declared")]
    public async Task ANameThatOnlyLooksLikeARenamedMember_Stands(string statements)
        => Assert.AreEqual(statements, await Rewritten("Pad", "Pad.rdform", ("Pad.frm", Pad(Procedure(statements))),
            ("Basket.cls", Widget.Replace("Widget", "Basket").Replace("Left", "ListIndex"))));

    // a late-bound member may be the form's only where the form, or a control of it, has one of that name: Other has TextBoxes alone.
    [TestMethod]
    [DataRow("ctl.Style = 1", "")]
    [DataRow("n = CallByName(ctl, \"Style\", VbGet)", "")]
    [DataRow("ctl.Left = 5", "Left")]
    [DataRow("Me.Controls.Add \"VB.ComboBox\", \"x\" | ctl.Style = 1", "Style", DisplayName = "the form adds controls")]
    [DataRow("Dim c As Object | Set c = Me.Controls | ctl.Style = 1", "Style", DisplayName = "its Controls assigned")]
    [DataRow("Debug.Print TypeName(Controls) | ctl.Style = 1", "Style", DisplayName = "its Controls passed")]
    [DataRow("With Me.Controls | n = .Count | End With | ctl.Style = 1", "Style", DisplayName = "its Controls in a With")]
    [DataRow("n = Me.Controls.Count | ctl.Style = 1", "", DisplayName = "its Controls counted")]
    [DataRow("Me.Controls(0).Tag = s | Me.Controls(\"Text2\").Tag = s | ctl.Style = 1", "", DisplayName = "one of its Controls")]
    [DataRow("Dim c As Object | For Each c In Me.Controls | c.Tag = s | Next | ctl.Style = 1", "", DisplayName = "each of its Controls")]
    public void ALateBoundMember_RefusesTheForm_WhereItMayHaveOne(string statements, string written)
        => Assert.AreEqual(written, RefusedFor("Other", ("Other.frm", Other(Procedure(statements)))));

    [TestMethod]
    public void AFormsControlsReturned_MayBeAddedTo()
        => Assert.AreEqual("Style", RefusedFor("Other", ("Other.frm",
            Other([.. Procedure("ctl.Style = 1"), "Public Function All() As Object", "    Set All = Me.Controls", "End Function"]))));

    [TestMethod]
    [DataRow("ctl.Style = 1", "")]
    [DataRow("Other.Controls.Add \"VB.ComboBox\", \"x\" | ctl.Style = 1", "Style", DisplayName = "it adds controls to the form")]
    [DataRow("Dim c As Object | Set c = Other.Controls | ctl.Style = 1", "Style", DisplayName = "it holds the form's Controls")]
    [DataRow("n = Other.Controls.Count | ctl.Style = 1", "", DisplayName = "it counts the form's Controls")]
    public void ALateBoundMemberOfAnotherModule_RefusesTheForm_WhereItMayHaveOne(string statements, string written)
        => Assert.AreEqual(written, RefusedFor("Other", ("Other.frm", Other()),
            ("Helpers.bas", Lines(["Attribute VB_Name = \"Helpers\"", "Option Explicit", .. Procedure(statements)]))));

    // the statements of a UserForm with the controls its .frx would give it, as the port leaves them; what it refuses, when it does. inOther is the code of a
    // second UserForm, Other, with the same controls.
    private static string PortedInUserForm(string statements, string? inOther = null)
    {
        static FormDescriptor Designed(string name)
            => new(name, FormDesignerKind.MSForms, new FormControlClass("MSForms", "UserForm"), new Dictionary<string, string>(),
                [.. new[] { "ListBox", "ComboBox", "MultiPage", "TabStrip", "CheckBox", "OptionButton", "ToggleButton", "TextBox", "CommandButton" }
                    .Select(type => new FormControlDescriptor($"{type}1", new FormControlClass("MSForms", type), null, null, []))]);

        var designer = Designed("Dialog");
        var source = UserForm(Procedure(statements));
        List<(string File, string Source, ReadOnlyMemory<byte> Companion)> files = [("Dialog.frm", source, ReadOnlyMemory<byte>.Empty)];
        if (inOther is not null)
        {
            files.Add(("Other.frm", UserForm(Procedure(inOther)).Replace("Dialog", "Other"), ReadOnlyMemory<byte>.Empty));
        }

        var (composition, modules) = Compose(files, file => file == "Dialog.frm" ? designer : Designed("Other"));
        var uses = FormPortCode.UsesOf(RDCore.Forms.Porting.FormsPortMap.MSForms, ModuleOf("Dialog"), designer, source, true, modules, composition);
        if (uses.Where(use => use.Edits is null).ToList() is { Count: > 0 } refused)
        {
            return "refused: " + string.Join(", ", refused.Select(use => use.Written));
        }

        var edits = FormCodeEdits.Of(uses.SelectMany(use => use.Edits!)).Values.SelectMany(file => file).Select(edit => new RefactorTextEdit
        {
            Range = new SourceRange(edit.Range.Start.Line, edit.Range.Start.Character, edit.Range.End.Line, edit.Range.End.Character),
            NewText = edit.NewText,
        }).ToList();
        var lines = DeclarationEdits.ApplyTo(source, edits).Split("\r\n").ToList();
        return string.Join(" | ",
            lines.SkipWhile(line => !line.StartsWith("Public Sub Run(", StringComparison.Ordinal)).Skip(1).TakeWhile(line => line != "End Sub"));
    }

    [TestMethod]
    [DataRow("ListBox1.ListIndex = 0 | n = ListBox1.ListCount", "ListBox1.SelectedIndex = 0 | n = ListBox1.ItemCount")]
    [DataRow("ComboBox1.ListIndex = ComboBox1.ListCount - 1", "ComboBox1.SelectedIndex = ComboBox1.ItemCount - 1")]
    [DataRow("ComboBox1.Style = fmStyleDropDownList", "ComboBox1.DropDownStyle = fmStyleDropDownList")]
    [DataRow("ListBox1.MultiSelect = fmMultiSelectMulti", "ListBox1.SelectionMode = fmMultiSelectMulti")]
    [DataRow("MultiPage1.Value = 1 | MultiPage1.Style = fmTabStyleNone", "MultiPage1.SelectedIndex = 1 | MultiPage1.TabStyle = fmTabStyleNone")]
    [DataRow("n = TabStrip1.Value + TabStrip1.Style", "n = TabStrip1.SelectedIndex + TabStrip1.TabStyle")]
    [DataRow("CommandButton1.ControlTipText = s", "CommandButton1.ToolTipText = s")]
    [DataRow("s = TextBox1.Text & ComboBox1.Text & ListBox1.Text", "s = TextBox1.Value & ComboBox1.Value & ListBox1.Value")]
    // MSForms names the caption's side, and RDForms the box's.
    [DataRow("CheckBox1.Alignment = fmAlignmentLeft | CheckBox1.Alignment = fmAlignmentRight", "CheckBox1.CheckAlign = 1 | CheckBox1.CheckAlign = 0")]
    [DataRow("OptionButton1.Alignment = 0 | OptionButton1.Alignment = 1", "OptionButton1.CheckAlign = 1 | OptionButton1.CheckAlign = 0")]
    public void AUserFormsMemberThatRDFormsRenames_TakesItsNewName(string statements, string written)
        => Assert.AreEqual(written, PortedInUserForm(statements));

    [TestMethod]
    [DataRow("n = CheckBox1.Alignment", "Alignment")]
    [DataRow("CheckBox1.Alignment = n", "Alignment")]
    [DataRow("CheckBox1.Alignment = 2", "Alignment")]
    [DataRow("Dim fmAlignmentLeft As Long | CheckBox1.Alignment = fmAlignmentLeft", "Alignment", DisplayName = "a variable of a constant's name")]
    [DataRow("ToggleButton1.Alignment = 0", "Alignment")]
    [DataRow("s = ComboBox1.Value", "Value")]
    public void AUserFormsMemberWhoseValuesDiffer_RefusesTheForm(string statements, string written)
        => Assert.AreEqual("refused: " + written, PortedInUserForm(statements));

    // MSForms' Value of a TextBox is a Variant and RDForms' a String, which VBA compares otherwise with a Variant or an Object.
    [TestMethod]
    [DataRow("Dim v As Variant | If TextBox1.Value > v Then n = 1")]
    [DataRow("Dim v As Variant | If v = TextBox1.Value Then n = 1", DisplayName = "the other side first")]
    [DataRow("If TextBox1.Value <> ctl Then n = 1", DisplayName = "an Object")]
    [DataRow("If (TextBox1.Value) < CommandButton1 Then n = 1", DisplayName = "an object of a class, in parentheses")]
    [DataRow("Dim v As Variant | With TextBox1 | If .Value >= v Then n = 1 | End With")]
    [DataRow("Dim v As Variant | Select Case TextBox1.Value | Case v | n = 1 | End Select", DisplayName = "a Select Case of it")]
    [DataRow("Dim v As Variant | Select Case v | Case Is <= TextBox1.Value | n = 1 | End Select", DisplayName = "a Case clause of it")]
    public void ATextBoxsValueComparedWithWhatIsNotTyped_RefusesTheForm(string statements)
        => Assert.AreEqual("refused: Value", PortedInUserForm(statements));

    [TestMethod]
    [DataRow("s = TextBox1.Value")]
    [DataRow("If TextBox1.Value = \"x\" Then n = 1")]
    [DataRow("If n < TextBox1.Value Then s = s & TextBox1.Value")]
    [DataRow("Select Case TextBox1.Value | Case s | n = 1 | End Select")]
    [DataRow("Dim v As Variant | v = TextBox1.Value", DisplayName = "assigned to a Variant")]
    [DataRow("Dim v As Variant | If CheckBox1.Value = v Then n = 1", DisplayName = "a CheckBox's")]
    public void ATextBoxsValue_IsPortedAsItIsWritten(string statements) => Assert.AreEqual(statements, PortedInUserForm(statements));

    [TestMethod]
    public void AnotherUserFormsTextBoxValue_IsNotTheForms()
        => Assert.AreEqual("n = 1", PortedInUserForm("n = 1", "Dim v As Variant | If TextBox1.Value > v Then n = 1"));

    // an event's name, such as ViewScroll, is none of the form's scope: the project's own name of that spelling stands.
    [TestMethod]
    [DataRow("n = ScaleWidth", "refused: ScaleWidth")]
    [DataRow("Appearance = 1", "refused: Appearance")]
    [DataRow("ViewScroll = 1", "ViewScroll = 1", DisplayName = "a new name of the form's event")]
    public void ANewNameOfAUserFormsMember_WrittenAlone_RefusesTheForm_AndAnEventsDoesNot(string statements, string written)
        => Assert.AreEqual(written, PortedInUserForm(statements));

    // a form with the scroll bars given, by their VB classes: an HScrollBar is HBar, and a VScrollBar VBar.
    private static string Sliders(string bars, params string[] code) => Lines([
        "VERSION 5.00",
        "Begin VB.Form Sliders ",
        .. bars.Split(' ', StringSplitOptions.RemoveEmptyEntries).SelectMany(bar => new[] { $"   Begin VB.{bar} {bar[0]}Bar ", "   End" }),
        "End",
        "Attribute VB_Name = \"Sliders\"",
        "Attribute VB_PredeclaredId = True",
        "Option Explicit",
        .. code]);

    private const string Both = "HScrollBar VScrollBar";

    // RDForms has one class for VB's two scroll bars: a variable of either takes it, and a test of one where the form has no other.
    [TestMethod]
    [DataRow(Both, "Dim h As HScrollBar, v As VB.VScrollBar | Set h = HBar", "Dim h As RDForms.ScrollBar, v As RDForms.ScrollBar | Set h = HBar")]
    [DataRow("HScrollBar", "If TypeOf ctl Is HScrollBar Then n = 1", "If TypeOf ctl Is RDForms.ScrollBar Then n = 1")]
    [DataRow("VScrollBar", "If TypeOf ctl Is VB.VScrollBar Then n = 1", "If TypeOf ctl Is RDForms.ScrollBar Then n = 1")]
    public async Task AScrollBarsClass_IsRDFormsScrollBar(string bars, string statements, string written)
        => Assert.AreEqual(written, await Rewritten("Sliders", "Sliders.rdform", ("Sliders.frm", Sliders(bars, Procedure(statements)))));

    // where the one class would answer otherwise than VB's two: a test of a bar the form may have the other of, a bar whose ProgID says its orientation, and
    // a string that is, or lists, a name TypeName no longer gives.
    [TestMethod]
    [DataRow(Both, "If TypeOf ctl Is HScrollBar Then n = 1", "HScrollBar")]
    [DataRow(Both, "If TypeOf ctl Is VB.VScrollBar Then n = 1", "VB.VScrollBar")]
    [DataRow("HScrollBar", "If TypeOf ctl Is VScrollBar Then n = 1", "VScrollBar", DisplayName = "a class none of its bars has")]
    [DataRow("HScrollBar", "Me.Controls.Add \"VB.Label\", \"x\" | If TypeOf ctl Is HScrollBar Then n = 1", "HScrollBar", DisplayName = "it adds controls")]
    [DataRow("", "Me.Controls.Add \"VB.HScrollBar\", \"x\"", "\"VB.HScrollBar\"")]
    [DataRow("", "Me.Controls.Add \"VB.VScrollBar\", \"x\"", "\"VB.VScrollBar\"")]
    [DataRow("HScrollBar", "If TypeName(ctl) = \"HScrollBar\" Then n = 1", "\"HScrollBar\"")]
    [DataRow("VScrollBar", "Select Case VBA.TypeName(Me.Controls(0)) | Case \"VScrollBar\" | n = 1 | End Select", "\"VScrollBar\"")]
    [DataRow("HScrollBar", "n = InStr(\"TextBox,HScrollBar\", TypeName(ctl))", "\"TextBox,HScrollBar\"", DisplayName = "a list of names")]
    public void AUseThatTellsTheTwoScrollBarsApart_RefusesTheForm(string bars, string statements, string written)
        => Assert.AreEqual(written, RefusedFor("Sliders", ("Sliders.frm", Sliders(bars, Procedure(statements)))));

    [TestMethod]
    [DataRow("HScrollBar", "If TypeName(ctl) = \"VScrollBar\" Then n = 1", DisplayName = "a name none of its bars has")]
    [DataRow(Both, "s = \"HScrollBar\"", DisplayName = "no TypeName is asked for")]
    [DataRow(Both, "s = TypeName(ctl) | s = \"HScrollBar1\"", DisplayName = "a longer name")]
    [DataRow(Both, "Dim w As Widget | s = TypeName(w) | s = \"HScrollBar\"", DisplayName = "the TypeName of a class of the project's")]
    public async Task AStringThatNamesNoBarOfTheForm_Stands(string bars, string statements)
        => Assert.AreEqual(statements, await Rewritten("Sliders", "Sliders.rdform", ("Sliders.frm", Sliders(bars, Procedure(statements))),
            ("Widget.cls", Widget)));

    [TestMethod]
    public void ATypeNameThatAnotherModuleGives_RefusesTheForm_WhereItIsCompared()
        => Assert.AreEqual("\"HScrollBar\"", RefusedFor("Sliders",
            ("Sliders.frm", Sliders("HScrollBar", Procedure("If Kind(ctl) = \"HScrollBar\" Then n = 1"))),
            ("Helpers.bas", Lines("Attribute VB_Name = \"Helpers\"", "Public Function Kind(ByVal c As Object) As String", "    Kind = TypeName(c)",
                "End Function"))));

    // Sliders asks for a TypeName of its own, and Other compares its own controls'.
    [TestMethod]
    public async Task AnotherFormThatComparesItsOwnControls_Stands()
        => Assert.AreEqual("If TypeName(Me.Controls(0)) = \"HScrollBar\" Then n = 1", await Rewritten("Sliders", "Other.frm",
            ("Sliders.frm", Sliders("HScrollBar", Procedure("s = TypeName(ctl)"))),
            ("Other.frm", Other(Procedure("If TypeName(Me.Controls(0)) = \"HScrollBar\" Then n = 1")))));

    // a position or a size is in twips for a VB6 form's code and in pixels for an RDForms form's, whichever way the code reaches the control.
    [TestMethod]
    [DataRow("cmdOK.Left = n", "cmdOK.Left = n / 15")]
    [DataRow("n = Me.cmdOK.Top", "n = CSng(Me.cmdOK.Top * 15)")]
    [DataRow("Cell(0).Width = n", "Cell(0).Width = n / 15")]
    [DataRow("Left = n", "Left = n / 15")]
    [DataRow("n = Width", "n = CSng(Width * 15)")]
    [DataRow("Me!cmdOK.Left = n", "Me!cmdOK.Left = n / 15")]
    [DataRow("Me.Controls(0).Left = n", "Me.Controls(0).Left = n / 15")]
    [DataRow("With Cell(0) | .Left = .Top + n | End With", "With Cell(0) | .Left = (CSng(.Top * 15) + n) / 15 | End With")]
    [DataRow("With Me | With .cmdOK | .Left = n | End With | End With", "With Me | With .cmdOK | .Left = n / 15 | End With | End With")]
    [DataRow("Dim c As VB.Label | Set c = Cell(0) | c.Left = n", "Dim c As RDForms.Label | Set c = Cell(0) | c.Left = n / 15")]
    [DataRow("Dim c As Object | Set c = cmdOK | c.Left = n", "Dim c As Object | Set c = cmdOK | c.Left = n / 15")]
    [DataRow("Dim c As Object | For Each c In Me.Controls | c.Left = n | Next", "Dim c As Object | For Each c In Me.Controls | c.Left = n / 15 | Next")]
    public async Task APositionOrASize_IsConverted(string statements, string written) => Assert.AreEqual(written, await RewrittenInBoard(statements));

    // how the conversion is written: a literal gives a literal, a division takes the factor, a copy stands, and what an operation needs is in parentheses.
    [TestMethod]
    [DataRow("120", "8")]
    [DataRow("36", "2.4")]
    [DataRow("100", "100 / 15")]
    [DataRow("-n", "(-n) / 15")]
    [DataRow("n + 1", "(n + 1) / 15")]
    [DataRow("(n + 1)", "((n + 1)) / 15")]
    [DataRow("n * 20", "n * 20 / 15")]
    [DataRow("(n - 1) / 2", "(n - 1) / 30")]
    [DataRow("1200 / n", "1200 / (n * 15#)")]
    [DataRow("1200 / (n + 1)", "1200 / (((n + 1)) * 15#)")]
    [DataRow("n \\ 2", "(n \\ 2) / 15")]
    [DataRow("Cell(0).Left", "Cell(0).Left")]
    [DataRow("cmdOK.Left", "cmdOK.Left")]
    [DataRow("cmdOK.Left + Cell(n).Left", "(CSng(cmdOK.Left * 15) + CSng(Cell(n).Left * 15)) / 15")]
    [DataRow("(ScaleWidth - cmdOK.Width) / 2", "(ScaleWidth - CSng(cmdOK.Width * 15)) / 30")]
    public async Task ALengthGiven_IsWritten(string value, string written)
        => Assert.AreEqual($"cmdOK.Left = {written}", await RewrittenInBoard($"cmdOK.Left = {value}"));

    [TestMethod]
    [DataRow("cmdOK.Move 150", "cmdOK.Move 10")]
    [DataRow("cmdOK.Move n, , n * 2", "cmdOK.Move n / 15, , n * 2 / 15")]
    [DataRow("cmdOK.Move Height:=n, Left:=150", "cmdOK.Move Height:=n / 15, Left:=10")]
    [DataRow("Call cmdOK.Move(n, Cell(0).Top)", "Call cmdOK.Move(n / 15, Cell(0).Top)")]
    [DataRow("Me.Move 150, 150", "Me.Move 10, 10")]
    public async Task MovesArguments_AreConverted(string statement, string written) => Assert.AreEqual(written, await RewrittenInBoard(statement));

    // an Object parameter is given only the form's own controls when the procedure is private and each call of it passes one.
    [TestMethod]
    [DataRow("Place cmdOK, 5", "Private Sub Place(ByVal target As Object, ByVal edge As Long)", "")]
    [DataRow("Through cmdOK, 5", "Private Sub Place(ByVal target As Object, ByVal edge As Long)", "")]
    [DataRow("Place ctl, 5", "Private Sub Place(ByVal target As Object, ByVal edge As Long)", "Left")]
    [DataRow("Place cmdOK, 5", "Public Sub Place(ByVal target As Object, ByVal edge As Long)", "Left")]
    [DataRow("Place cmdOK, 5", "Private Sub Place(ByRef target As Object, ByVal edge As Long)", "Left")]
    [DataRow("Debug.Print 1", "Private Sub Place(ByVal target As Object, ByVal edge As Long)", "Left", DisplayName = "never called")]
    public void AParameterOfAPrivateProcedure_IsTheForms_WhenEachCallGivesItOne(string call, string header, string refused)
    {
        string[] code = [.. Procedure(call), header, "    target.Left = edge", "End Sub", .. call.StartsWith("Through", StringComparison.Ordinal)
            ? new[] { "Private Sub Through(ByVal target As Object, ByVal edge As Long)", "    Place target, edge", "End Sub" } : []];

        Assert.AreEqual(refused, RefusedFor("Board", ("Board.frm", Board(code))));
    }

    // a call's arguments are matched to the parameters the procedure writes: a class module's implicit Me is not one of them.
    [TestMethod]
    [DataRow("A cmdOK, 5", "Private Sub A(ByVal t As Object, ByVal e As Long) | B t, e | End Sub | Private Sub B(ByVal t As Object, ByVal e As Long) | C t, e | End Sub"
        + " | Private Sub C(ByVal t As Object, ByVal e As Long) | t.Left = e | End Sub", "", DisplayName = "three procedures")]
    [DataRow("A 5, cmdOK", "Private Sub A(ByVal e As Long, ByVal t As Object) | B e, t | End Sub | Private Sub B(ByVal e As Long, ByVal t As Object) | t.Left = e | End Sub",
        "", DisplayName = "the object in second place")]
    [DataRow("A cmdOK", "Private Sub A(ByVal t As Object) | t.Left = 5 | B 5, t | End Sub | Private Sub B(ByVal e As Long, ByRef t As Object) | Debug.Print e | End Sub",
        "Left", DisplayName = "a ByRef parameter after a ByVal one")]
    [DataRow("A cmdOK", "Private Sub A(ByVal t As Object) | t.Left = 5 | B t, 5 | End Sub | Private Sub B(ByRef t As Object, ByVal e As Long) | Debug.Print e | End Sub",
        "Left", DisplayName = "a ByRef parameter before a ByVal one")]
    [DataRow("A cmdOK", "Private Sub A(ByVal t As Object) | t.Left = 5 | B t:=t | End Sub | Private Sub B(ByVal t As Object) | Debug.Print 1 | End Sub",
        "Left", DisplayName = "an object given by name")]
    [DataRow("A cmdOK", "Private Sub A(ByVal t As Object) | Dim result As VB.Label | Set result = Cell(0) | B result, 5 | End Sub"
        + " | Private Sub B(ByVal t As Object, ByVal e As Long) | t.Left = e | End Sub", "", DisplayName = "a local of a class of the library")]
    public void AnObjectPassedOn_IsTheForms_WhenEachProcedureTakesItByValue(string call, string procedures, string refused)
        => Assert.AreEqual(refused, RefusedFor("Board", ("Board.frm", Board([.. Procedure(call), .. procedures.Split(" | ")]))));

    // a procedure of a standard module has no implicit Me: its first parameter is the first argument.
    [TestMethod]
    [DataRow("ByVal", "")]
    [DataRow("ByRef", "Left")]
    public void AnObjectPassedToAStandardModule_IsTheForms_OnlyWhenItIsGivenByValue(string passing, string refused)
        => Assert.AreEqual(refused, RefusedFor("Board", ("Board.frm", Board(Procedure("A cmdOK").Concat(
                ["Private Sub A(ByVal t As Object)", "    t.Left = 5", "    Helpers.Keep t", "End Sub"]).ToArray())),
            ("Helpers.bas", Lines("Attribute VB_Name = \"Helpers\"", "Option Explicit", $"Public Sub Keep({passing} t As Object)", "    Debug.Print 1", "End Sub"))));

    [TestMethod]
    [DataRow("ctl.Left = 5", "Left")]
    [DataRow("With ctl | .Left = 5 | End With", "Left")]
    [DataRow("Dim c As Object | Set c = cmdOK | Set c = ctl | c.Left = 5", "Left")]
    [DataRow("CallByName cmdOK, \"Left\", VbLet, 5", "CallByName")]
    [DataRow("CallByName cmdOK, s, VbLet, 5", "CallByName")]
    public void APositionOfWhatMayNotBeTheForms_RefusesTheForm(string statements, string written)
        => Assert.AreEqual(written, RefusedFor("Board", ("Board.frm", Board(Procedure(statements)))));

    // a control's length is in its container's scale: where the code gives one another, the factor is not known. The form's own are in twips in every scale.
    [TestMethod]
    [DataRow("ScaleMode = vbPixels | cmdOK.Left = 5", "ScaleMode, Left")]
    [DataRow("Scale (0, 0)-(10, 10) | cmdOK.Left = 5", "Scale, Left")]
    [DataRow("ScaleMode = vbPixels | Me.Left = 5", "")]
    [DataRow("ScaleMode = vbPixels", "")]
    public void AChangeOfScale_RefusesTheForm_WhenItsControlsArePlaced(string statements, string written)
        => Assert.AreEqual(written, RefusedFor("Board", ("Board.frm", Board(Procedure(statements)))));

    [TestMethod]
    [DataRow("cmdOK.Left = 5", "Left")]
    [DataRow("Me.Left = 5", "")]
    public void AFormDesignedInAnotherScale_IsRefused_WhenItsControlsArePlaced(string statements, string written)
        => Assert.AreEqual(written, RefusedFor("Board", ("Board.frm", Board(Procedure(statements)).Replace("   Caption         =   \"Board\"", "   ScaleMode       =   3"))));

    // a value RDForms writes otherwise: a CheckBox's is True, False or Null, and is the control's own when the code names the control for it.
    [TestMethod]
    [DataRow("Check1.Value = 1", "Value")]
    [DataRow("Check1 = 1", "Check1")]
    [DataRow("n = Me.Check1", "Check1")]
    [DataRow("Many(0) = 1", "Many")]
    [DataRow("Me!Check1 = 1", "Check1")]
    [DataRow("Me.Controls(\"Check1\") = 1", "Check1")]
    [DataRow("Image1.Stretch = True", "Stretch")]
    public void AValueRDFormsWritesOtherwise_RefusesTheForm(string statements, string written)
        => Assert.AreEqual(written, RefusedFor("Board", ("Board.frm", Board(Procedure(statements)))));

    [TestMethod]
    [DataRow("Dim x As VB.Label", "Dim x As RDForms.Label")]
    [DataRow("Dim x As TextBox, y As Long", "Dim x As RDForms.TextBox, y As Long")]
    [DataRow("If TypeOf ctl Is CheckBox Then n = 1", "If TypeOf ctl Is RDForms.CheckBox Then n = 1")]
    [DataRow("If TypeOf ctl Is VB.CheckBox Then n = 1", "If TypeOf ctl Is RDForms.CheckBox Then n = 1")]
    [DataRow("Me.Controls.Add \"VB.Label\", \"x\"", "Me.Controls.Add \"RDForms.Label\", \"x\"")]
    [DataRow("Me.Controls.Add s, \"x\"", "Me.Controls.Add s, \"x\"")]
    [DataRow("s = \"VB.Label\"", "s = \"VB.Label\"")]
    public async Task AClassOfTheLibrary_IsRDForms(string statements, string written) => Assert.AreEqual(written, await RewrittenInBoard(statements));

    [TestMethod]
    [DataRow("Private Sub cmdOK_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)", "")]
    [DataRow("Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)", "")]
    [DataRow("Private Sub Text1_DblClick()", "Text1_DblClick")]
    [DataRow("Private Sub cmdOK_Click()", "")]
    [DataRow("Private Sub Form_Load()", "")]
    [DataRow("Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)", "")]
    [DataRow("Private Sub Nobody_MouseMove()", "")]
    public void AHandlerOfAnEventThatPortsToAnother_RefusesTheForm_AndAnyOtherDoesNot(string header, string written)
        => Assert.AreEqual(written, RefusedFor("Board", ("Board.frm", Board(header, "End Sub"))));

    [TestMethod]
    [DataRow("s = Left(s, 2) & Left$(s, 1)")]
    [DataRow("cmdOK.Caption = s")]
    [DataRow("n = Me.ScaleWidth")]
    [DataRow("Option1.Value = True")]
    [DataRow("Dim Width As Long | Width = 5")]
    [DataRow("Dim w As Widget | Set w = New Widget | w.Left = 5")]
    [DataRow("Dim r As Rect | r.Left = 5")]
    [DataRow("Set ctl = Check1 | Check1.Caption = s")]
    [DataRow("With Check1 | .Caption = s | End With")]
    [DataRow("CallByName cmdOK, \"Caption\", VbLet, s")]
    [DataRow("Dim Check1 As Long | Check1 = 1")]
    [DataRow("Option1 = True")]
    [DataRow("Many(0).Caption = s")]
    [DataRow("Me.Controls(\"Check1\").Caption = s")]
    [DataRow("Dim c As New Collection | c.Add s")]
    [DataRow("Dim x As MSForms.Label | Set x = ctl | x.Left = 5")]
    [DataRow("Dim x As MSForms.CheckBox | Set x = ctl | x.Value = 1")]
    [DataRow("Dim x As MSForms.Label")]
    [DataRow("Dim x As Shape")]
    public async Task CodeThatMeansTheSameWithRDForms_RefusesNothing(string statements)
        => Assert.AreEqual(statements, await Rewritten("Board", "Board.rdform",
            ("Board.frm", Board(["Private Type Rect", "    Left As Long", "End Type", .. Procedure(statements)])), ("Widget.cls", Widget), ("Shape.cls", Widget.Replace("Widget", "Shape"))));

    [TestMethod]
    [DataRow("Board.Left = n", "Board.Left = n / 15")]
    [DataRow("n = Board.cmdOK.Left", "n = CSng(Board.cmdOK.Left * 15)")]
    [DataRow("With Board.cmdOK | .Left = n | End With", "With Board.cmdOK | .Left = n / 15 | End With")]
    [DataRow("Dim b As Board | Set b = New Board | n = CLng(b.Cell(0).Left)", "Dim b As Board | Set b = New Board | n = CLng(CSng(b.Cell(0).Left * 15))")]
    public async Task CodeOfAnotherModule_IsRewritten_WhereItIsOfTheForm(string statements, string written)
        => Assert.AreEqual(written, await Rewritten("Board", "Helpers.bas", ("Board.frm", Board()),
            ("Helpers.bas", Lines(["Attribute VB_Name = \"Helpers\"", "Option Explicit", .. Procedure(statements)]))));

    [TestMethod]
    [DataRow("ctl.Left = 5", "Left")]
    [DataRow("Board.Check1 = 1", "Check1")]
    [DataRow("Other.Left = 5", "")]
    [DataRow("Other.Text2.Left = 5", "")]
    [DataRow("Other.Text3(0).Left = 5", "")]
    [DataRow("With Other | With ctl.Item(.Left) | End With | End With", "")]
    [DataRow("With Other | .Left = 5 | .Text2.Top = 5 | End With", "")]
    [DataRow("Dim o As Other | Set o = New Other | o.Left = 5", "")]
    [DataRow("Board.Show", "")]
    public void CodeOfAnotherModule_RefusesTheForm_WhereItMayBeOfIt(string statements, string written)
        => Assert.AreEqual(written, RefusedFor("Board", ("Board.frm", Board()), ("Other.frm", Other()),
            ("Helpers.bas", Lines(["Attribute VB_Name = \"Helpers\"", "Option Explicit", .. Procedure(statements)]))));

    [TestMethod]
    [DataRow("Left = 5 | Me.Top = 5 | Text2.Left = 5 | Me.Text2.Width = 5")]
    [DataRow("Dim t As VB.TextBox | Set t = Text2 | t.Left = 5")]
    [DataRow("Dim o As Object | Set o = Me.Controls(0) | o.Left = 5")]
    [DataRow("With Me.Controls.Add(\"VB.Label\", \"x\") | .Left = 5 | End With")]
    [DataRow("Place Text2")]
    [DataRow("Dim t As VB.TextBox | Set t = Text2 | Place t")]
    public async Task CodeOfAnotherForm_StandsForItself(string statements)
        => Assert.AreEqual(statements, await Rewritten("Board", "Other.frm", ("Board.frm", Board()), ("Other.frm", Other([.. Procedure(statements),
            .. statements.Contains("Place ", StringComparison.Ordinal) ? new[] { "Private Sub Place(ByVal target As Object)", "    target.Left = 5", "End Sub" } : []]))));

    [TestMethod]
    [DataRow("Dim t As VB.TextBox | Set t = ctl | t.Left = 5", "VB.TextBox, Left")]
    [DataRow("Dim t As VB.CommandButton | Set t = Board.cmdOK | t.Left = 5", "VB.CommandButton, Left")]
    [DataRow("ctl.Left = 5", "Left")]
    public void CodeOfAnotherForm_RefusesTheForm_WhereItMayHoldAControlOfIt(string statements, string written)
        => Assert.AreEqual(written, RefusedFor("Board", ("Board.frm", Board()), ("Other.frm", Other(Procedure(statements)))));

    [TestMethod]
    [DataRow("Private Sub UserForm_Initialize() | End Sub", "UserForm_Initialize")]
    [DataRow("Public Sub Run(ByVal x As Object) | Set x = New MSForms.DataObject | End Sub", "MSForms.DataObject")]
    [DataRow("Public Sub Run() | Me.Width = 100 | End Sub", "Width")]
    [DataRow("Public Sub Run() | Dim x As MSForms.Label | End Sub", "MSForms.Label")]
    [DataRow("Public Sub Run() | Me.Controls.Add \"Forms.Label.1\" | End Sub", "\"Forms.Label.1\"")]
    [DataRow("Public Function Class() As String | Class = \"ThunderDFrame\" | End Function", "\"ThunderDFrame\"")]
    [DataRow("Public Sub Run() | Me.Caption = \"x\" | End Sub", "")]
    public void AUserFormsCode_IsReadByItsOwnLibrarysMap(string code, string written)
        => Assert.AreEqual(written, RefusedFor("Dialog", ("Dialog.frm", UserForm(code.Split(" | ")))));

    [TestMethod]
    public void TheRefusal_NamesEachFileAndLine_CountedFromOne()
    {
        var board = Board(Procedure("Check1.Value = 1 | Image1.Stretch = True"));
        var helpers = Lines("Attribute VB_Name = \"Helpers\"", "Public Sub Run()", "    Board.Check1.Value = 1", "End Sub");

        var refusal = Port("Board", ("Board.frm", board), ("Helpers.bas", helpers)).Refusal!;

        var first = Array.IndexOf(board.Split("\r\n"), "Check1.Value = 1") + 1;
        StringAssert.EndsWith(refusal.Message, $"Board.frm {first} (Value), {first + 1} (Stretch); Helpers.bas 3 (Value)");
    }

    // an expression nested too deeply to be analyzed holds names that are bound to nothing.
    [TestMethod]
    public void AnExpressionThatIsNotAnalyzed_RefusesTheForm()
    {
        var deep = $"n = {new string('(', 2600)}cmdOK.Left{new string(')', 2600)}";

        Assert.IsTrue(Port("Board", ("Board.frm", Board(Procedure(deep)))).IsRefused);
    }

    // the code after Option Explicit in the module the port leaves, its lines joined with " | ".
    private static async Task<string> CodeAfterPort(string form, string module, IReadOnlyList<(string File, string Source, ReadOnlyMemory<byte> Companion)> files)
    {
        var folder = Path.Combine(Path.GetTempPath(), "rdcore-form-porter");
        var (composition, modules) = Compose(files);
        var frm = files.Single(each => each.File == $"{form}.frm");
        var port = FormPorter.Port(new FormPortRequest(ModuleOf(form), new Uri(Path.Combine(folder, frm.File)), frm.Source, false, _ => false,
            frm.Companion.IsEmpty ? null : frm.Companion.ToArray()), composition, modules);
        Assert.IsFalse(port.IsRefused, port.Refusal?.Message);
        var fileSystem = new MockFileSystem(files.ToDictionary(file => Path.Combine(folder, file.File), file => new MockFileData(file.Source)));
        foreach (var companion in files.Where(file => !file.Companion.IsEmpty))
        {
            fileSystem.AddFile(Path.Combine(folder, Path.ChangeExtension(companion.File, ".frx")), new MockFileData(companion.Companion.ToArray()));
        }

        var applied = await new WorkspaceEditFiles(fileSystem, ModuleFileText.DefaultAnsiCodePage).ApplyAsync(port.Edit, _ => null, CancellationToken.None);
        Assert.IsTrue(applied.Applied, applied.FailureReason);
        var lines = fileSystem.File.ReadAllText(Path.Combine(folder, module)).Split("\r\n").ToList();
        return string.Join(" | ", lines.Skip(lines.IndexOf("Option Explicit") + 1).TakeWhile(line => line.Length > 0));
    }

    private static Task<string> BoardAfterPort(string code, params (string File, string Source)[] others)
        => CodeAfterPort("Board", "Board.rdform", [("Board.frm", Board(code.Split(" | ")), default), .. others.Select(other => (other.File, other.Source, ReadOnlyMemory<byte>.Empty))]);

    // MVVM's ExampleView, a UserForm with TextBox1, ComboBox1 and OptionButton1 among its controls, and its .frx.
    private static (string File, string Source, ReadOnlyMemory<byte> Companion) ExampleView(string code)
        => ("ExampleView.frm", UnattendedRunTests.ExampleView(string.Join("\r\n", code.Split(" | ")) + "\r\n").Source, UnattendedRunTests.Fixture("ExampleView.frx"));

    private static string ExampleViewRefusedFor(string code)
    {
        var form = ExampleView(code);
        var (composition, modules) = Compose([form]);
        var port = FormPorter.Port(new FormPortRequest(ModuleOf("ExampleView"), new Uri(Path.Combine(Path.GetTempPath(), "rdcore-form-porter", form.File)),
            form.Source, false, _ => false, form.Companion.ToArray()), composition, modules);
        Assert.AreEqual("portForm.codeNotPorted", port.Refusal?.Code, port.Refusal?.Message);
        return string.Join(", ", Regex.Matches(port.Refusal!.Message, @"\d+ \(([^)]*)\)").Select(match => match.Groups[1].Value));
    }

    // a VB6 handler whose event RDForms raises under another name: one that every raise stands for is renamed; one that a condition tells apart is kept,
    // under a name no RDForms event reaches, and a handler of the RDForms event calls it where the condition holds, on the control the handler is of, or the
    // element of the array that raised it.
    [TestMethod]
    [DataRow("Private Sub Text1_Change() | Debug.Print 1 | End Sub", "Private Sub Text1_Changed() | Debug.Print 1 | End Sub", DisplayName = "a TextBox's Change")]
    [DataRow("Private Sub Check1_Click() | Debug.Print 1 | End Sub", "Private Sub Check1_Changed() | Debug.Print 1 | End Sub", DisplayName = "a CheckBox's Click")]
    [DataRow("Private Sub List1_Click() | Debug.Print 1 | End Sub", "Private Sub List1_Click() | Debug.Print 1 | End Sub", DisplayName = "a ListBox's Click, which RDForms raises: as it is")]
    [DataRow("Private Sub Many_Click(Index As Integer) | Debug.Print Index | End Sub", "Private Sub Many_Changed(Index As Integer) | Debug.Print Index | End Sub",
        DisplayName = "a CheckBox array's Click, with its index")]
    [DataRow("Private Sub Option1_Click() | Debug.Print 1 | End Sub",
        "Private Sub Option1_Click_Legacy() | Debug.Print 1 | End Sub | Private Sub Option1_Changed() |     If Option1.Value Then Option1_Click_Legacy | End Sub",
        DisplayName = "an OptionButton's Click, where its Value is True")]
    [DataRow("Private Sub Opt_Click(Index As Integer) | Debug.Print Index | End Sub",
        "Private Sub Opt_Click_Legacy(Index As Integer) | Debug.Print Index | End Sub | Private Sub Opt_Changed(Index As Integer) |     If Opt(Index).Value Then Opt_Click_Legacy Index | End Sub",
        DisplayName = "an OptionButton array's Click: the element that raised it, and its index passed on")]
    [DataRow("Private Sub Combo1_Click() | Debug.Print 2 | End Sub | Private Sub Combo1_Change() | Debug.Print 1 | End Sub",
        "Private Sub Combo1_Click_Legacy() | Debug.Print 2 | End Sub | Private Sub Combo1_SelectionChanged() |     If Combo1.SelectedIndex <> -1 Then Combo1_Click_Legacy | End Sub"
        + " | Private Sub Combo1_Change_Legacy() | Debug.Print 1 | End Sub | Private Sub Combo1_Changed() |     If Combo1.SelectedIndex = -1 Then Combo1_Change_Legacy | End Sub",
        DisplayName = "a ComboBox's Click and Change: a pick, and typed text")]
    [DataRow("Private Sub Option1_Click() | Debug.Print 1 | End Sub | Public Sub Poke() | Option1_Click | Call Me.Option1_Click | End Sub",
        "Private Sub Option1_Click_Legacy() | Debug.Print 1 | End Sub | Private Sub Option1_Changed() |     If Option1.Value Then Option1_Click_Legacy | End Sub"
        + " | Public Sub Poke() | Option1_Click_Legacy | Call Me.Option1_Click_Legacy | End Sub",
        DisplayName = "a kept handler called by name in its module")]
    [DataRow("Private Sub Check1_Click() | Debug.Print 1 | End Sub | Public Sub Poke() | Check1_Click | Me.Check1_Click | Call Check1_Click | End Sub",
        "Private Sub Check1_Changed() | Debug.Print 1 | End Sub | Public Sub Poke() | Check1_Changed | Me.Check1_Changed | Call Check1_Changed | End Sub",
        DisplayName = "a renamed handler called by name in its module")]
    [DataRow("Private Sub Check1_Change() | Debug.Print 1 | End Sub | Private Sub Form_Click() | Debug.Print 2 | End Sub",
        "Private Sub Check1_Change() | Debug.Print 1 | End Sub | Private Sub Form_Click() | Debug.Print 2 | End Sub",
        DisplayName = "an event VB6 raises on no CheckBox, and the form's Click, as they are")]
    public async Task AVisualBasic6Handler_IsRenamed_OrCalledFromTheRDFormsEventsHandler(string code, string ported)
        => Assert.AreEqual(ported, await BoardAfterPort(code));

    [TestMethod]
    [DataRow("Board.Check1_Click", "Board.Check1_Changed")]
    [DataRow("Call Board.Check1_Click", "Call Board.Check1_Changed")]
    [DataRow("With Board | .Check1_Click | End With", "With Board | .Check1_Changed | End With")]
    [DataRow("Dim b As Board | Set b = New Board | b.Check1_Click", "Dim b As Board | Set b = New Board | b.Check1_Changed")]
    [DataRow("Dim w As Widget | w.Check1_Click", "Dim w As Widget | w.Check1_Click")]
    public async Task ARenamedHandler_CalledFromAnotherModule_IsCalledByItsNewName_WhereItIsBoundToIt(string statements, string written)
        => Assert.AreEqual(written, await Rewritten("Board", "Helpers.bas", ("Board.frm", Board("Public Sub Check1_Click()", "End Sub")),
            ("Helpers.bas", Lines(["Attribute VB_Name = \"Helpers\"", "Option Explicit", .. Procedure(statements)])),
            ("Widget.cls", Widget + "Public Sub Check1_Click()\r\nEnd Sub\r\n")));

    // where the port cannot tell what calls a handler it would rename, or the name of the RDForms event's handler is taken, it refuses the form at the handler.
    [TestMethod]
    [DataRow("Private Sub Text1_Change() | End Sub | Private Sub Text1_Changed() | End Sub", "Text1_Change", DisplayName = "a procedure has the new name")]
    [DataRow("Private Text1_Changed As Long | Private Sub Text1_Change() | End Sub", "Text1_Change", DisplayName = "a variable has the new name")]
    [DataRow("Private Sub Option1_Click() | End Sub | Public Sub Run() | Option1_Changed 1 | End Sub", "Option1_Click",
        DisplayName = "the new name is written for something else")]
    [DataRow("Private Sub Check1_Click() | End Sub | Public Sub Run() | CallByName Me, \"Check1_Click\", VbMethod | End Sub", "\"Check1_Click\"",
        DisplayName = "a renamed handler named by a string")]
    [DataRow("Private Sub Option1_Click() | End Sub | Private Sub Option1_Click_Legacy() | End Sub", "Option1_Click", DisplayName = "a procedure has the kept name")]
    [DataRow("Private Sub Option1_Click() | End Sub | Public Sub Run() | CallByName Me, \"Option1_Click\", VbMethod | End Sub", "\"Option1_Click\"",
        DisplayName = "a kept handler named by a string")]
    public void AHandlerThePortCannotMove_RefusesTheForm(string code, string written)
        => Assert.AreEqual(written, RefusedFor("Board", ("Board.frm", Board(code.Split(" | ")))));

    [TestMethod]
    public void ARenamedHandler_CalledLateBoundFromAnotherModule_RefusesTheForm()
        => Assert.AreEqual("Check1_Click", RefusedFor("Board", ("Board.frm", Board("Public Sub Check1_Click()", "End Sub")),
            ("Helpers.bas", Lines(["Attribute VB_Name = \"Helpers\"", "Option Explicit", .. Procedure("Dim f As Object | Set f = Board | f.Check1_Click")]))));

    // the RDForms event's handler takes Index first, and the guard reads the array by its name: an array named Index would be the parameter there.
    [TestMethod]
    public void AControlArrayNamedLikeAParameterOfTheNewHandler_RefusesTheForm()
    {
        var form = Lines("VERSION 5.00", "Begin VB.Form Pad ", "   Begin VB.OptionButton Index ", "      Index           =   0", "   End", "End",
            "Attribute VB_Name = \"Pad\"", "Option Explicit", "Private Sub Index_Click(Index As Integer)", "End Sub");

        Assert.AreEqual("Index_Click", RefusedFor("Pad", ("Pad.frm", form)));
    }

    // a UserForm's handlers of Change, Click, BeforeUpdate, AfterUpdate, Exit and Enter: a ReturnBoolean Cancel is a Boolean, ByRef; BeforeUpdate is called
    // before Exit, and Exit not once Cancel is True; Change before Click, whatever order the module writes them in.
    [TestMethod]
    [DataRow("Private Sub TextBox1_Change() | End Sub", "Private Sub TextBox1_Changed() | End Sub", DisplayName = "Change")]
    [DataRow("Private Sub TextBox1_Enter() | End Sub", "Private Sub TextBox1_GotFocus() | End Sub", DisplayName = "Enter")]
    [DataRow("Private Sub TextBox1_AfterUpdate() | End Sub", "Private Sub TextBox1_Validated() | End Sub", DisplayName = "a TextBox's AfterUpdate")]
    [DataRow("Private Sub OptionButton1_AfterUpdate() | End Sub", "Private Sub OptionButton1_Changed() | End Sub", DisplayName = "an OptionButton's AfterUpdate")]
    [DataRow("Private Sub TextBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean) | Cancel = True | End Sub",
        "Private Sub TextBox1_Validate(Cancel As Boolean) | Cancel = True | End Sub", DisplayName = "Exit")]
    [DataRow("Private Sub TextBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean) | End Sub | Private Sub TextBox1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean) | Cancel = True | End Sub",
        "Private Sub TextBox1_Exit_Legacy(Cancel As Boolean) | End Sub | Private Sub TextBox1_BeforeUpdate_Legacy(Cancel As Boolean) | Cancel = True | End Sub"
        + " | Private Sub TextBox1_Validate(Cancel As Boolean) |     If TextBox1.Modified Then TextBox1_BeforeUpdate_Legacy Cancel |     If Not Cancel Then TextBox1_Exit_Legacy Cancel | End Sub",
        DisplayName = "BeforeUpdate with Exit")]
    [DataRow("Private Sub OptionButton1_Click() | End Sub | Private Sub OptionButton1_Change() | End Sub",
        "Private Sub OptionButton1_Click_Legacy() | End Sub | Private Sub OptionButton1_Change_Legacy() | End Sub"
        + " | Private Sub OptionButton1_Changed() |     OptionButton1_Change_Legacy |     If OptionButton1.Value Then OptionButton1_Click_Legacy | End Sub",
        DisplayName = "two handlers on one event")]
    [DataRow("Private Sub ComboBox1_Click() | End Sub", "Private Sub ComboBox1_Click_Legacy() | End Sub"
        + " | Private Sub ComboBox1_SelectionChanged() |     If ComboBox1.SelectedIndex <> -1 Then ComboBox1_Click_Legacy | End Sub", DisplayName = "a ComboBox's Click")]
    public async Task AUserFormsHandler_IsRenamed_OrCalledFromTheRDFormsEventsHandler(string code, string ported)
        => Assert.AreEqual(ported, await CodeAfterPort("ExampleView", "ExampleView.rdform", [ExampleView(code)]));

    [TestMethod]
    [DataRow("Private Sub TextBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean) | Cancel.Value = True | End Sub", "Cancel", DisplayName = "a member of Cancel")]
    [DataRow("Private Sub TextBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean) | Check Cancel | End Sub | Private Sub Check(ByVal c As Variant) | End Sub",
        "Cancel", DisplayName = "Cancel given to a procedure")]
    [DataRow("Private Sub TextBox1_Change() | End Sub | Private Sub TextBox1_Changed() | End Sub", "TextBox1_Change", DisplayName = "the new name is taken")]
    public void AUserFormsHandlerThePortCannotMove_RefusesTheForm(string code, string written) => Assert.AreEqual(written, ExampleViewRefusedFor(code));

    // Excel raises no Click for a ListBox whose MultiSelect is not 0: its handler never ran, and the port keeps it under a name RDForms' Click does not reach,
    // called by nothing.
    [TestMethod]
    [DataRow(true, "List1_Click_Legacy", DisplayName = "multi-select: kept, called by nothing")]
    [DataRow(false, "List1_Click_Legacy, Private Sub List1_SelectionChanged()", DisplayName = "single-select: kept, called on SelectionChanged")]
    public void AUserFormListBoxsClick_IsKeptUnderANameRDFormsClickDoesNotReach(bool multiSelect, string moved)
    {
        var designer = new FormDescriptor("Dialog", FormDesignerKind.MSForms, new FormControlClass("MSForms", "UserForm"), new Dictionary<string, string>(),
            [new FormControlDescriptor("List1", new FormControlClass("MSForms", "ListBox"), null, null, [])]);
        var source = UserForm("Private Sub List1_Click()", "End Sub");
        var (composition, modules) = Compose([("Dialog.frm", source, ReadOnlyMemory<byte>.Empty)], _ => designer);

        var uses = FormPortCode.UsesOf(RDCore.Forms.Porting.FormsPortMap.MSForms, ModuleOf("Dialog"), designer, source, true, modules, composition,
            SuppressionsOfAList1(multiSelect ? RDCore.Forms.Model.SelectionMode.Multiple : RDCore.Forms.Model.SelectionMode.Single));

        Assert.IsTrue(uses.All(use => use.Edits is not null), "a moved handler is ported, not refused");
        Assert.AreEqual(moved, string.Join(", ", uses.SelectMany(use => use.Edits!).Select(edit => edit.Instead ?? edit.After.Trim().Split('\n')[0].Trim())));
    }

    [TestMethod]
    public void AModuleWithASyntaxError_RefusesTheForm_WhoseUsesAreNotAllKnown()
    {
        var port = Port("Board", ("Board.frm", Board()), ("Helpers.bas", Lines("Attribute VB_Name = \"Helpers\"", "Public Sub Run(", "End Sub")));

        Assert.AreEqual("portForm.notChecked", port.Refusal?.Code);
        StringAssert.Contains(port.Refusal!.Message, "Helpers");
    }
}
