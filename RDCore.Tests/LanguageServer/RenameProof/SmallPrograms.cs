using RDCore.Tests.Cli;

namespace RDCore.Tests.LanguageServer.RenameProof;

/// <summary>
/// The programs that write one construct each, so that every way to name a declaration is renamed at least once. Those with a card are known to be wrong, or
/// thought to be.
/// </summary>
internal static class SmallPrograms
{
    private static (string, string) Module(string name, params string[] body) => ($"{name}.bas", ModuleWorkspace.StandardModule(name, body));

    private static (string, string) Class(string name, params string[] body) => ($"{name}.cls", ModuleWorkspace.ClassModule(name, body));

    private static SmallProgram Of(string name, params (string, string)[] files) => new(name, new SmallProject("Proof", files));

    private static SmallProgram Form(string name, params string[] code) => new(name, new SmallProject("Proof", ("Dialog.frm",
        "VERSION 5.00\r\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Dialog \r\n   Caption         =   \"Dialog\"\r\n   OleObjectBlob   =   \"Dialog.frx\":0000\r\nEnd\r\n"
        + $"Attribute VB_Name = \"Dialog\"\r\nAttribute VB_PredeclaredId = True\r\nOption Explicit\r\n{string.Join("\r\n", code)}\r\n"),
        Module("Start", "Option Explicit", "Public Sub Main()", "    Dialog.Show", "End Sub"))
    {
        References = ["MSForms"],
        Companions = [("Dialog.frx", UnattendedRunTests.Fixture("ExampleView.frx"))],
    });

    private static readonly (string, string) Box = Class("Box", "Option Explicit", "Public Child As Box", "Public Size As Long", "Public Caption As String");

    private static readonly (string, string) Crate = Class("Crate", "Option Explicit", "Public Child As Box", "Public Size As Long", "Public Weight As Long");

    /// <summary>
    /// The renames that are to be refused, each with the card that says so: to a chosen name, or to any when there is none. To accept one is a difference, and
    /// so is a refusal that is not here.
    /// </summary>
    public static IReadOnlyList<(string Program, string Name, string? NewName, string Card)> RefusedRightly { get; } =
    [
        ("qualified-with-the-project", "Red", "Blue", "rename-project-qualified-ambiguous"),
        ("qualified-with-the-project", "Tint", "Blue", "rename-project-qualified-ambiguous"),
        ("qualified-with-the-project", "Tint", "Own", "rename-project-qualified-ambiguous"),
        ("qualified-with-the-project", "Own", "Blue", "rename-project-qualified-ambiguous"),
        ("procedure-pasted-twice", "Tell", null, "rename-of-ambiguous-name-misses-uses"),
        ("me-private-members", "Reset", null, "me-private-member-unbound"),
    ];

    /// <summary>The card that says a rename is to be refused, or null.</summary>
    public static string? CardOfRefusal(string program, string name, string? newName)
        => RefusedRightly.FirstOrDefault(each => each.Program == program && each.Name == name && each.NewName == newName).Card;

    public static IReadOnlyList<SmallProgram> All { get; } =
    [
        Of("implements-and-events",
            Class("IShape", "Option Explicit", "Public Function Area(ByVal scaling As Double) As Double", "End Function", "Public Property Get Tag() As String", "End Property",
                "Public Property Let Tag(ByVal value As String)", "End Property"),
            Class("Square", "Option Explicit", "Implements IShape", "Public Event Grown(ByVal bySize As Double)", "Private side As Double", "Private note As String",
                "Public Sub Grow(ByVal bySize As Double)", "    side = side + bySize", "    RaiseEvent Grown(bySize)", "End Sub",
                "Private Function IShape_Area(ByVal scaling As Double) As Double", "    IShape_Area = side * side * scaling", "End Function",
                "Private Property Get IShape_Tag() As String", "    IShape_Tag = note", "End Property",
                "Private Property Let IShape_Tag(ByVal value As String)", "    note = value", "End Property"),
            Class("Watcher", "Option Explicit", "Private WithEvents source As Square", "Public Sub Watch(ByVal watched As Square)", "    Set source = watched", "End Sub",
                "Private Sub source_Grown(ByVal bySize As Double)", "    Debug.Print bySize", "End Sub"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim one As Square", "    Set one = New Square", "    Dim eyes As New Watcher", "    eyes.Watch one", "    one.Grow 2",
                "    Dim shape As IShape", "    Set shape = one", "    shape.Tag = \"a\"", "    Debug.Print shape.Area(2), shape.Tag, TypeOf shape Is Square", "End Sub")),
        Of("property-accessors",
            Class("Holder", "Option Explicit", "Private held As Object", "Private count As Long", "Public Property Get Item() As Object", "    Set Item = held", "End Property",
                "Public Property Set Item(ByVal value As Object)", "    Set held = value", "End Property", "Public Property Get Total() As Long", "    Total = count", "End Property",
                "Public Property Let Total(ByVal value As Long)", "    count = value", "    If value > 3 Then Me.Total = 3", "End Property"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim holder As New Holder", "    Set holder.Item = New Holder", "    holder.Total = holder.Total + 1",
                "    Debug.Print holder.Item Is Nothing", "End Sub")),
        Of("nested-with", Box, Crate,
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim one As New Crate", "    Set one.Child = New Box", "    With one", "        .Size = 1", "        .Weight = 2",
                "        With .Child", "            .Size = 3", "            .Caption = \"a\"", "            Debug.Print .Size, .Caption", "        End With", "        Debug.Print .Size, .Child.Size",
                "    End With", "End Sub")),
        Of("nested-with-late-bound", Box, Crate,
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim one As Object", "    Set one = New Crate", "    Set one.Child = New Box", "    With one", "        With .Child",
                "            Debug.Print .Size, .Caption", "        End With", "        Debug.Print .Child.Size", "    End With", "End Sub"))
            with { Card = "nested-with-owner-in-rename-and-candidates" },
        Of("nested-with-of-another-class", Box, Crate,
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim one As Object", "    Set one = New Box", "    With one", "        With .Child", "            Debug.Print .Size", "        End With",
                "        Debug.Print .Child Is Nothing", "    End With", "End Sub"))
            with { Card = "nested-with-owner-in-rename-and-candidates" },
        Of("qualified-with-the-project",
            Module("Colors", "Option Explicit", "Public Enum Color", "    Red = 1", "End Enum", "Public Function Tint() As Long", "    Tint = 2", "End Function"),
            Module("First", "Option Explicit", "Public Const Blue As Long = 2", "Public Const Own As Long = 3"),
            Module("Other", "Option Explicit", "Public Const Blue As Long = 4"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Debug.Print Proof.Red, Proof.Tint(), Proof.Own", "    Debug.Print Colors.Red, Tint()", "End Sub"))
            with { Card = "rename-project-qualified-ambiguous", Chosen = [("Red", "Blue"), ("Tint", "Blue"), ("Tint", "Own"), ("Own", "Blue")] },
        Of("default-members",
            Class("Pack", "Option Explicit", "Private cards(1 To 3) As Long", "Public Property Get Item(ByVal index As Long) As Long", "Attribute Item.VB_UserMemId = 0",
                "    Item = cards(index)", "End Property", "Public Property Let Item(ByVal index As Long, ByVal value As Long)", "    cards(index) = value", "End Property"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim pack As New Pack", "    pack(1) = 5", "    pack.Item(2) = pack(1)", "    Debug.Print pack(1), pack.Item(2)", "End Sub")),
        Of("bang-access",
            Class("Pack", "Option Explicit", "Public Property Get Item(ByVal key As String) As String", "Attribute Item.VB_UserMemId = 0", "    Item = key", "End Property"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim pack As New Pack", "    Dim ace As String", "    ace = pack!ace", "    With pack", "        Debug.Print !king, ace",
                "    End With", "End Sub")),
        Form("form-controls", "Private pressed As Long", "Private Sub OkButton_Click()", "Attribute OkButton_Click.VB_Description = \"Closes it\"", "    pressed = pressed + 1",
            "    OkButton.Caption = \"Done\"", "    Me.OkButton.Enabled = False", "    With Me", "        .OkButton.Visible = True", "    End With", "End Sub",
            "Private Sub UserForm_Initialize()", "    OkButton_Click", "End Sub"),
        Of("if-branches",
            Module("Start", "Option Explicit", "#Const Wide = 1", "Private total As Long", "#If Wide Then", "Private Function Amount() As Long", "    Amount = total", "End Function", "#Else",
                "Private Function Amount() As Integer", "    Amount = total + 1", "End Function", "#End If", "Public Sub Main()", "#If Wide Then", "    total = 1", "#Else", "    total = 2", "#End If",
                "    Debug.Print total, Amount()", "End Sub")),
        Of("dead-local",
            Module("Start", "Private total As Long", "Public Sub Main()", "#If Missing Then", "    Dim total As Long", "#End If", "    total = 1", "    Show", "End Sub", "Private Sub Show()",
                "    Debug.Print total", "End Sub")) with { Card = "rename-binds-to-dead-dim, dead-dim-hides-module-variable" },
        new SmallProgram("module-of-parts", new SmallProject("Proof",
            Module("Program", "Private count As Long", "Public Sub Main()", "    Bump", "    Debug.Print count", "End Sub"),
            ("Extra.bas", "Attribute VB_Name = \"Extra\"\r\nPartial Module Program\r\nPrivate Sub Bump()\r\n    count = count + 1\r\nEnd Sub\r\nEnd Module\r\n"))) { HasBlocks = true },
        new SmallProgram("module-of-parts-in-another-case", new SmallProject("Proof",
            Module("Program", "Private count As Long", "Public Sub Main()", "    Bump", "    Debug.Print count", "End Sub"),
            ("Extra.bas", "Attribute VB_Name = \"Extra\"\r\nPartial Module program\r\nPrivate Sub Bump()\r\n    count = count + 1\r\nEnd Sub\r\nEnd Module\r\n")))
            { HasBlocks = true, Card = "module-part-name-in-another-case" },
        Of("late-bound-object-of-an-interface",
            Class("IShape", "Option Explicit", "Public Function Area() As Double", "End Function"),
            Class("Square", "Option Explicit", "Implements IShape", "Public Side As Double", "Private Function IShape_Area() As Double", "    IShape_Area = Side * Side", "End Function"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim s As IShape", "    Set s = New Square", "    Dim o As Object", "    Set o = s", "    o.Side = 2", "    Debug.Print o.Side", "End Sub"))
            with { Card = "late-bound-object-set-from-interface" },
        Of("late-bound-object-set-by-its-module",
            Class("IShape", "Option Explicit", "Public Function Area() As Double", "End Function"),
            Class("Square", "Option Explicit", "Implements IShape", "Public Side As Double", "Private Function IShape_Area() As Double", "    IShape_Area = Side * Side", "End Function"),
            Module("Main", "Option Explicit", "Public held As Object", "Public Sub Start()", "    Set Main.held = New Square", "    held.Side = 2", "    Debug.Print held.Side", "End Sub"))
            with { Card = "late-bound-object-set-from-interface" },
        new SmallProgram("module-of-parts-same-lines", new SmallProject("Proof",
            Box, Crate,
            Module("Program", "Private one As Object", "Private two As Object", "Public Sub Main()", "    Set one = New Box", "    With one", "        Debug.Print .Size", "    End With", "    Other", "End Sub"),
            ("Extra.bas", "Attribute VB_Name = \"Extra\"\r\nPartial Module Program\r\nPrivate Sub Other()\r\n    Set two = New Crate\r\n    With two\r\n        Debug.Print .Size\r\n    End With\r\nEnd Sub\r\nEnd Module\r\n")))
            { HasBlocks = true, Card = "declared-symbol-ignores-document" },
        new SmallProgram("blocks", new SmallProject("Proof",
            ("Bank.bas", "Attribute VB_Name = \"Bank\"\r\nPublic Sub Main()\r\n    Dim mine As New Account\r\n    mine.Deposit\r\n    Debug.Print Helpers.Twice(mine.Balance)\r\nEnd Sub\r\n"
                + "Class Account\r\nPublic Balance As Long\r\nPublic Sub Deposit()\r\n    Balance = Balance + 1\r\nEnd Sub\r\nEnd Class\r\n"
                + "Module Helpers\r\nPublic Function Twice(ByVal amount As Long) As Long\r\n    Twice = amount * 2\r\nEnd Function\r\nEnd Module\r\n"))) { HasBlocks = true },
        new SmallProgram("blocks-of-another-file", new SmallProject("Proof",
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim mine As New Account", "    mine.Deposit", "    Debug.Print Helpers.Twice(mine.Balance)", "End Sub"),
            ("Bank.bas", "Attribute VB_Name = \"Bank\"\r\nPublic Sub Unused()\r\nEnd Sub\r\nClass Account\r\nPublic Balance As Long\r\nPublic Sub Deposit()\r\n    Balance = Balance + 1\r\nEnd Sub\r\nEnd Class\r\n"
                + "Module Helpers\r\nPublic Function Twice(ByVal amount As Long) As Long\r\n    Twice = amount * 2\r\nEnd Function\r\nEnd Module\r\n"))) { HasBlocks = true },
        new SmallProgram("across-projects",
            new SmallProject("NavalConsole", Module("Program", "Option Explicit", "Public Sub Main()", "    Dim ship As Ship", "    Set ship = New Ship", "    ship.Title = \"a\"",
                "    Debug.Print Depth(2), Soundings.Depth(1), NavalLib.Soundings.Depth(3), ship.Title, Deep", "    Dim other As NavalLib.Ship", "    Set other = New NavalLib.Ship",
                "    Debug.Print other.Title, Soundings.Ticks", "End Sub")) { References = ["NavalLib"] },
            new SmallProject("NavalLib",
                Module("Soundings", "Option Explicit", "Public Const Deep As Long = 9", "Public Ticks As Long", "Public Function Depth(ByVal fathoms As Long) As Long", "    Ticks = Ticks + 1",
                    "    Depth = fathoms * Deep", "End Function"),
                Class("Ship", "Attribute VB_Creatable = True", "Attribute VB_Exposed = True", "Option Explicit", "Public Title As String")))
            { Card = "rename-across-referencing-projects, definition-into-referenced-project, renamed-module-of-a-referenced-project" },
        Of("line-labels",
            Module("Start", "Option Explicit", "Public Sub Main()", "    On Error GoTo Failed", "    Dim times As Long", "Again:", "    times = times + 1", "    If times < 3 Then GoTo Again",
                "    On times GoTo Again, Done, Done", "    GoSub Tell", "    GoTo Done", "Tell:", "    Debug.Print times", "    Return", "Failed:", "    Resume Done", "Done:", "End Sub",
                "Public Sub Other()", "    GoTo Done", "Done:", "End Sub")),
        Of("named-arguments",
            Class("Mover", "Option Explicit", "Public Sub Move(ByVal left As Long, Optional ByVal top As Long = 1)", "    Debug.Print left, top", "End Sub"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim mover As New Mover", "    mover.Move top:=1, left:=2", "    Call mover.Move(left:=3)", "    Debug.Print Sum(second:=1, first:=2)",
                "    Dim late As Object", "    Set late = mover", "    late.Move top:=1, left:=2", "End Sub", "Private Function Sum(ByVal first As Long, ByVal second As Long) As Long",
                "    Sum = first + second", "End Function")),
        Of("enum-members",
            Module("Colors", "Option Explicit", "Public Enum Color", "    Red = 1", "    Green = Red + 1", "    [_Last] = Green", "End Enum"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim shade As Color", "    shade = Red", "    shade = Color.Green", "    shade = Colors.Color.Red", "    shade = Colors.Green",
                "    Debug.Print shade, [_Last]", "End Sub")),
        Of("type-fields",
            Module("Start", "Option Explicit", "Private Type Inner", "    X As Long", "End Type", "Private Type Outer", "    Spot As Inner", "    Name As String * 5", "    Many(3) As Inner", "End Type",
                "Public Sub Main()", "    Dim one As Outer", "    one.Spot.X = 1", "    one.Many(2).X = one.Spot.X", "    With one", "        .Name = \"a\"", "        With .Spot", "            .X = 2",
                "        End With", "    End With", "    Debug.Print LenB(one), one.Name", "End Sub")),
        Of("fixed-length-string",
            Module("Start", "Option Explicit", "Private Const Size As Long = 5", "Private Type Record", "    Code As String * Size", "End Type", "Private kept As String * Size", "Public Sub Main()",
                "    Dim text As String * Size", "    Dim one As Record", "    text = \"a\"", "    Debug.Print Len(text), Len(kept), Len(one.Code), Size", "End Sub"))
            with { Card = "rename-fixed-length-string-constant" },
        Of("array-bounds",
            Module("Start", "Option Explicit", "Private Const Size As Long = 5", "Private Const Twice As Long = Size * 2", "Private cells(1 To Size) As Long", "Public Sub Main(Optional ByVal count As Long = Size)",
                "    Dim more() As Long", "    ReDim more(1 To Twice)", "    Debug.Print UBound(cells), UBound(more), count", "End Sub")),
        Of("class-name-after-new",
            Class("Ship", "Option Explicit", "Public Size As Long"),
            Module("Start", "Option Explicit", "Private Ship As Object", "Public Sub Main()", "    Set Ship = New Ship", "    Dim other As Ship", "    Set other = New Ship", "    Debug.Print TypeOf Ship Is Ship, other.Size",
                "End Sub")) with { Card = "rename-class-name-after-new" },
        Of("local-hides-module-variable",
            Module("Start", "Option Explicit", "Private count As Long", "Public Sub Main()", "    count = 1", "    Hidden 2", "    Local1", "End Sub", "Private Sub Hidden(ByVal count As Long)",
                "    Debug.Print count, Start.count", "End Sub", "Private Sub Local1()", "    Dim count As Long", "    count = 3", "End Sub")),
        Of("implicit-variables",
            Module("Start", "Private total", "Public Sub Main()", "    totl = 1", "    total = totl", "    ReDim cells(3)", "    cells(1) = total", "End Sub")),
        Of("bracketed-names",
            Module("Start", "Option Explicit", "Private [Next] As Long", "Private [plain] As Long", "Public Sub Main()", "    [Next] = 1", "    plain = [Next]", "    [plain] = plain + 1",
                "    Debug.Print Start.[plain], [Next]", "End Sub")),
        Of("other-case",
            Module("Start", "Option Explicit", "Private TOTAL As Long", "Public Sub Main()", "    total = 1", "    Total = tOtAl + 1", "    Debug.Print START.total", "End Sub")),
        Of("type-characters",
            Module("Start", "Option Explicit", "Private name$", "Private count&", "Public Sub Main()", "    name$ = \"a\"", "    count& = Twice&(count) + Twice(1)", "    Debug.Print name, count&, name$", "End Sub",
                "Private Function Twice&(ByVal value&)", "    Twice& = value& * 2", "End Function")),
        Of("late-bound-members", Box, Crate,
            Class("Lid", "Option Explicit", "Public Sub Lift()", "End Sub"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim known As Object", "    Set known = New Lid", "    known.Lift", "    Show New Box", "    Show New Crate", "End Sub",
                "Private Sub Show(ByVal any1 As Object)", "    Debug.Print any1.Size, any1.Child Is Nothing", "    Dim held As Variant", "    Set held = any1", "    Debug.Print held.Size", "End Sub")),
        Of("alternative-headers",
            Module("Start", "Option Explicit", "#If VBA7 Then", "Public Function Twice(ByVal amount As LongPtr) As LongPtr", "#Else", "Public Function Twice(ByVal amount As Long) As Long", "#End If",
                "    Twice = amount * 2", "End Function", "Public Sub Main()", "    Debug.Print Twice(amount:=2)", "End Sub"))
            with { Card = "qa-8a-a01-f4-parameter-refactorings-alternative-headers" },
        Of("const-or-function-by-branch",
            Module("Start", "Option Explicit", "#If Missing Then", "Private Const Limit As Long = 5", "#Else", "Private Function Limit() As Long", "    Limit = 6", "End Function", "#End If", "Public Sub Main()",
                "    Debug.Print Limit", "End Sub")) with { Card = "const-or-function-by-branch" },
        Of("qualified-implements",
            Class("IShape", "Option Explicit", "Public Sub Draw()", "End Sub"),
            Class("Square", "Option Explicit", "Implements Proof.IShape", "Private Sub IShape_Draw()", "End Sub"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim shape As Proof.IShape", "    Set shape = New Proof.Square", "    shape.Draw", "    Proof.Start.Main", "End Sub"))
            with { Card = "qa-8c-c11-f1-implements-name-sites" },
        Of("handler-attributes",
            Class("Source", "Option Explicit", "Public Event Fired()", "Public Sub Fire()", "Attribute Fire.VB_Description = \"Fires\"", "Attribute Fire.VB_HelpID = 3", "    RaiseEvent Fired", "End Sub"),
            Class("Watcher", "Option Explicit", "Private WithEvents gun As Source", "Attribute gun.VB_VarHelpID = -1", "Public Kept As Long", "Attribute Kept.VB_VarDescription = \"a\"", "Private Sub gun_Fired()",
                "Attribute gun_Fired.VB_Description = \"Heard\"", "End Sub")) with { Card = "port-renamed-handler-attributes" },
        Of("names-in-library-strings",
            Class("Lamp", "Option Explicit", "Public Lit As Boolean", "Public Sub Light()", "    Lit = True", "End Sub"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim lamp As New Lamp", "    CallByName lamp, \"Light\", VbMethod", "    Debug.Print CallByName(lamp, \"Lit\", VbGet)", "End Sub"))
            with { Card = "library-text-names-symbol" },
        Form("me-private-members", "Private pressed As Long", "Private Sub OkButton_Click()", "    pressed = pressed + 1", "End Sub", "Private Sub Reset()", "    pressed = 0", "End Sub",
            "Private Sub UserForm_Initialize()", "    Me.OkButton_Click", "    Me.Reset", "End Sub") with { Card = "me-private-member-unbound" },
        Of("inferred-member", Box,
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim one As Variant", "    Set one = New Box", "    one.Caption = \"a\"", "    Debug.Print one.Caption", "End Sub"))
            with { Card = "desk-definition-inferred-member" },
        Of("procedure-pasted-twice",
            Module("Start", "Private total As Long", "Public Sub Main()", "    total = 1", "    Tell", "End Sub", "Private Sub Tell()", "    amount = total", "End Sub", "Private Sub Tell()", "    amount = total", "End Sub"))
            with { Card = "rename-of-ambiguous-name-misses-uses, duplicate-procedure-names-no-answer" },
        Of("module-named-like-library-function",
            Class("Second", "Attribute VB_PredeclaredId = True", "Option Explicit", "Public Sub Show()", "End Sub"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Proof.Second.Show", "    Dim one As New Second", "    one.Show", "    Debug.Print Second(Now)", "End Sub"))
            with { Card = "form-named-like-library-function" },
        Of("predeclared-class-and-new",
            Class("Picker", "Attribute VB_PredeclaredId = True", "Option Explicit", "Public Sub Go()", "End Sub"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Picker.Go", "    Dim one As Picker", "    Set one = New Picker", "    one.Go", "End Sub")),
        Form("form-and-new", "Public Sub Go()", "    Dim other As Dialog", "    Set other = New Dialog", "    Dialog.Go", "End Sub"),
        Of("enum-qualified-with-the-project",
            Module("Pens", "Option Explicit", "Public Enum Color", "    Red = 1", "End Enum"),
            Module("Start", "Option Explicit", "Private Type Pen", "    Ink As Proof.Pens.Color", "End Type", "Private Const First As Proof.Pens.Color = 1", "Public Sub Main()", "    Dim one As Pen", "    one.Ink = First",
                "    ReDim many(2) As Proof.Pens.Color", "    many(1) = one.Ink", "    Debug.Print many(1), Red", "End Sub")),
        new SmallProgram("header-only-class", new SmallProject("Proof",
            ("Empty1.cls", "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\nEND"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim one As Empty1", "    Set one = New Empty1", "End Sub"))) { Card = "attributes-line-header-only-file" },
        Of("member-hidden-by-its-parameter",
            Class("Person", "Option Explicit", "Private known As String", "Public Property Let Name(ByVal Name As String)", "    known = Name", "End Property", "Public Property Get Name() As String", "    Name = known",
                "End Property"),
            Module("Start", "Option Explicit", "Public Sub Main()", "    Dim one As New Person", "    one.Name = \"a\"", "    Debug.Print one.Name", "End Sub")) with { Card = "declared-symbol-ignores-document" },
    ];
}
