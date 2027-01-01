using static RDCore.Tests.Symbols.FormPortCodeTests;
using Companioned = (string File, string Source, System.ReadOnlyMemory<byte> Companion);

namespace RDCore.Tests.Symbols;

/// <summary>
/// What the port writes for a control, or a variable of its class, that the code names alone, where RDForms has another name for its default value or other
/// values of it: the value's own member where the place reads the value, the object itself where the place takes an object, and the object with a warning
/// where neither is known. The places are the same for each class.
/// </summary>
[TestClass]
public sealed class FormPortObjectUseTests
{
    // what the places give the object to.
    private const string Places = "Public Sub TakesObject(ByVal b As Object) | End Sub | Public Sub TakesText(ByVal t As String) | End Sub"
        + " | Public Sub KeepsAny(ByVal v As Variant) | Dim o As Object | Debug.Print TypeName(v) | Set o = v | End Sub"
        + " | Public Sub PassesAny(ByVal v As Variant) | KeepsAny v | End Sub | Public Sub Repeats(ByVal v As Variant) | If v Is Nothing Then Repeats v | End Sub"
        + " | Public Sub ReadsAny(ByVal v As Variant) | Debug.Print v | End Sub | Public Sub PassesToARead(ByVal v As Variant) | ReadsAny v | End Sub"
        + " | Public Sub TakesMany(ParamArray v() As Variant) | End Sub";

    private static readonly Companioned Holder = ClassModule("Holder", "Public Property Let Content(ByVal v As Variant) | End Property"
        + " | Public Property Let Text(ByVal v As String) | End Property | Public Sub Attach(ByVal v As Variant) | Debug.Print TypeName(v) | End Sub");

    private static readonly Companioned Base = ClassModule("Base", "Public Sub Attach(ByVal v As Variant) | End Sub");

    private static readonly Companioned Derived = ClassModule("Derived", "Implements Base | Private Sub Base_Attach(ByVal v As Variant) | Debug.Print v | End Sub");

    private static (string Form, IReadOnlyList<Companioned> Files) Project(string library, string code)
        => library == "MSForms" ? ("ExampleView", [ExampleView("Public Sub Run() | End Sub"), Helpers($"{code} | {Places}"), Holder, Base, Derived])
            : ("Board", [("Board.frm", Board(), default), Helpers($"{code} | {Places}"), Holder, Base, Derived]);

    private static async Task AssertAsync(string type, string statement, string written, string warned)
    {
        var library = type.Split('.')[0];
        string Run(string line, string of) => $"Public Sub Run(ByVal it As {of}.{type.Split('.')[1]}, ByVal n As Long, ByVal s As String, ByVal v As Variant, ByVal o As Object,"
            + $" ByVal h As Holder, ByVal b As Base, ByVal all As Collection, a() As String) | {line} | End Sub";
        var (form, files) = Project(library, Run(statement, library));
        var libraries = library == "MSForms" ? UserFormLibraries.Value : null;

        var code = await CodeAfterPort(form, "Helpers.bas", files, libraries);
        Assert.AreEqual(Run(written, "RDForms"), code[..code.IndexOf(" | Public Sub TakesObject", StringComparison.Ordinal)], type);
        Assert.AreEqual(warned, await WarnedFor(form, files, libraries), type);
    }

    [TestMethod]
    [DataRow("If it Is Nothing Then Beep")]
    [DataRow("If Nothing Is it Then Beep")]
    [DataRow("If TypeOf it Is Collection Then Beep")]
    [DataRow("With it | Beep | End With")]
    [DataRow("Set o = it")]
    [DataRow("Set v = it")]
    [DataRow("Debug.Print TypeName(it)")]
    [DataRow("If IsObject(it) Then Beep")]
    [DataRow("v = Array(it)")]
    [DataRow("v = Array(1, it)")]
    [DataRow("v = VBA.Array(1, it)")]
    [DataRow("Set o = CVar(it)")]
    [DataRow("TakesObject Choose(1, it)")]
    [DataRow("Set o = IIf(True, it, Nothing)")]
    [DataRow("all.Add it")]
    [DataRow("all.Add it, \"k\"")]
    [DataRow("all.Add Key:=\"k\", Item:=it")]
    [DataRow("TakesObject it")]
    [DataRow("TakesObject b:=it")]
    [DataRow("Call TakesObject(it)")]
    [DataRow("KeepsAny it", DisplayName = "a Variant parameter whose procedure uses the object")]
    [DataRow("PassesAny it", DisplayName = "one whose procedure gives it to such a parameter")]
    [DataRow("Repeats it", DisplayName = "one whose procedure calls itself")]
    [DataRow("h.Attach it", DisplayName = "one of a class")]
    public async Task APlaceThatTakesTheObject_KeepsIt(string statement)
    {
        foreach (var type in new[] { "MSForms.ListBox", "MSForms.MultiPage", "MSForms.TabStrip", "VB.CheckBox" })
        {
            await AssertAsync(type, statement, statement, string.Empty);
        }
    }

    // the use is written [it].
    [TestMethod]
    [DataRow("Debug.Print [it]")]
    [DataRow("v = [it]")]
    [DataRow("s = \"\" & [it]")]
    [DataRow("n = -[it]")]
    [DataRow("n = [it] + 1")]
    [DataRow("If [it] = 1 Then Beep")]
    [DataRow("If [it] Then Beep")]
    [DataRow("Do While [it] | Loop")]
    [DataRow("Select Case [it] | Case 1 | End Select")]
    [DataRow("Select Case n | Case [it] | End Select")]
    [DataRow("For n = [it] To 3 | Next")]
    [DataRow("s = a([it])")]
    [DataRow("ReDim a([it])")]
    [DataRow("Mid$(s, [it], 1) = \"x\"")]
    [DataRow("TakesText [it]")]
    [DataRow("TakesText t:=[it]")]
    [DataRow("TakesObject b:=o.Item([it] & \"\")")]
    [DataRow("KeepsAny ([it])", DisplayName = "in parentheses, which read the value whatever it is given to")]
    [DataRow("h.Text = [it]")]
    [DataRow("s = CStr([it])")]
    [DataRow("s = Format([it])")]
    [DataRow("MsgBox [it]")]
    [DataRow("If IsNull([it]) Then Beep")]
    [DataRow("all.Remove [it]")]
    [DataRow("s = IIf([it], 1, 2)")]
    public async Task APlaceThatReadsTheValue_NamesItsMember(string place)
    {
        var statement = place.Replace("[it]", "it");
        foreach (var (type, member) in new[] { ("MSForms.ListBox", "it.SelectedValue"), ("MSForms.MultiPage", "it.SelectedIndex"), ("MSForms.TabStrip", "it.SelectedIndex") })
        {
            await AssertAsync(type, statement, place.Replace("[it]", member), string.Empty);
        }

        await AssertAsync("VB.CheckBox", statement, statement, 
            $"AnotherResult Values: {place.Split(" | ").Single(line => line.Contains("[it]", StringComparison.Ordinal)).Replace("[it]", "it")}");
    }

    // what gets the value of a MultiPage or a TabStrip there gets its SelectedIndex, which is the Value it was: nothing is different.
    [TestMethod]
    [DataRow("o.Attach it", DisplayName = "a call that is bound as the code runs")]
    [DataRow("o.Content = it")]
    [DataRow("h.Content = it", DisplayName = "a property that takes a Variant")]
    [DataRow("ReadsAny it", DisplayName = "a Variant parameter whose procedure reads the value")]
    [DataRow("PassesToARead it", DisplayName = "one whose procedure gives it to such a parameter")]
    [DataRow("v = IIf(n = 1, it, Nothing)", DisplayName = "a function that gives back its argument, read for its value")]
    [DataRow("s = CVar(Expression:=it)")]
    [DataRow("TakesMany it")]
    [DataRow("TakesMany 1, it")]
    [DataRow("b.Attach it", DisplayName = "a member that another class implements")]
    public async Task APlaceThatIsNotKnown_KeepsTheObject_WithAWarning(string statement)
    {
        await AssertAsync("MSForms.ListBox", statement, statement, $"AnotherResult Renamed: {statement}");
        await AssertAsync("VB.CheckBox", statement, statement, $"AnotherResult Values: {statement}");
        await AssertAsync("MSForms.MultiPage", statement, statement, string.Empty);
        await AssertAsync("MSForms.TabStrip", statement, statement, string.Empty);
    }

    // an event whose handlers are not followed, and a Property Get's own name, which is its result although the property has a Property Let.
    [TestMethod]
    [DataRow("Public Event Picked(ByVal v As Variant) | Public Sub Pick(ByVal it As MSForms.ListBox) | RaiseEvent Picked(it) | End Sub",
        "RaiseEvent Picked(it)", "AnotherResult Renamed: RaiseEvent Picked(it)")]
    [DataRow("Private it As MSForms.ListBox | Public Property Let Content(ByVal v As Variant) | End Property | Public Property Get Content() As Variant | Content = it | End Property",
        "Content = it.SelectedValue", "")]
    public async Task AClassThatGivesTheObjectAway_KeepsIt_AndOneThatReturnsItsValue_NamesIt(string code, string written, string warned)
    {
        IReadOnlyList<Companioned> files = [ExampleView("Public Sub Run() | End Sub"), ClassModule("Source", code)];

        StringAssert.Contains(await CodeAfterPort("ExampleView", "Source.cls", files, UserFormLibraries.Value), $" | {written} | ");
        Assert.AreEqual(warned, await WarnedFor("ExampleView", files, UserFormLibraries.Value));
    }

    // a control of the form that the code names, and not a variable.
    [TestMethod]
    [DataRow("Set o = Check1", "")]
    [DataRow("If Check1 Is Nothing Then Beep", "")]
    [DataRow("all.Add Me.Controls(\"Check1\")", "")]
    [DataRow("all.Add Many(0)", "")]
    [DataRow("Load Many(1)", "")]
    [DataRow("o.Attach Check1", "AnotherResult Values: o.Attach Check1")]
    [DataRow("o.Attach Me.Controls(\"Check1\")", "AnotherResult Values: o.Attach Me.Controls(\"Check1\")")]
    [DataRow("List1.AddItem Check1", "AnotherResult Values: List1.AddItem Check1")]
    [DataRow("Text1.Text = Check1", "AnotherResult Values: Text1.Value = Check1")]
    public async Task AControlOfTheForm_IsWarnedOf_WhereItsValueMayBeRead(string statement, string warned)
        => Assert.AreEqual(warned, await WarnedFor("Board",
            [("Board.frm", Board("Public Sub Run(ByVal o As Object, ByVal all As Collection)", statement, "End Sub"), default)]));
}
