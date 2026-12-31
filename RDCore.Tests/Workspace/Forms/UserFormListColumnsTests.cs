using RDCore.External;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.Tests.Cli;

namespace RDCore.Tests.Workspace.Forms;

/// <summary>
/// The columns of a UserForm's <c>ListBox</c> and <c>ComboBox</c>, and the members of its text boxes and option buttons, from the program's code: early and late
/// bound, compiled and interpreted, on Microsoft Forms and on RDForms. Each row expects what MS-VBA does.
/// </summary>
[TestClass]
[TestCategory("MSForms")]
[DoNotParallelize]
public sealed class UserFormListColumnsTests
{
    private const string ListBox = "ListBox";
    private const string ComboBox = "ComboBox";

    // S is a value with its type, or an array's bounds, and E the number of the error of the statement before it.
    private static readonly string[] Helpers =
    [
        "Private Function S(ByVal value As Variant) As String",
        "    If IsArray(value) Then",
        "        S = LBound(value, 1) & \" To \" & UBound(value, 1) & \", \" & LBound(value, 2) & \" To \" & UBound(value, 2)",
        "    ElseIf IsNull(value) Then", "        S = \"Null\"", "    Else", "        S = TypeName(value) & \" \" & value", "    End If",
        "End Function",
        "Private Sub E()", "    Debug.Print Err.Number", "    Err.Clear", "End Sub",
        "Private Function Cells() As Variant",
        "    Dim made(1 To 2, 1 To 3) As Variant",
        "    made(1, 1) = \"a0\": made(1, 2) = \"a1\": made(1, 3) = 1.5",
        "    made(2, 1) = \"b0\": made(2, 2) = 12&",
        "    Cells = made",
        "End Function",
    ];

    // the statements of a program on a control L that the form is given, as each engine and each binding runs them.
    private static async Task AssertPrintsAsync(ExternalWorld world, string className, string[] body, string[] printed)
    {
        foreach (var engine in new[] { VBExecutionEngine.Compiled, VBExecutionEngine.Interpreter })
        {
            foreach (var type in new[] { $"MSForms.{className}", "Object" })
            {
                var program = string.Join("\r\n", ["Attribute VB_Name = \"Program\"", "Option Explicit", .. Helpers, "Public Sub Main()", $"    Dim L As {type}",
                    $"    Set L = ExampleView.Controls.Add(\"Forms.{className}.1\")", "    On Error Resume Next", .. body, "    Unload ExampleView", "End Sub", ""]);
                string[] actual = [];
                await ModuleWorkspace.InspectAsync([], program, (_, result, _) =>
                {
                    actual = [.. result.Output.Select(line => line.Trim()), .. result.ErrorMessage is { Length: > 0 } message ? new[] { message } : []];
                    return Task.CompletedTask;
                }, libraries: new ModuleWorkspace.WorkspaceLibraries(["MSForms"], FormHostingTests.Shipped, Outside: world), engine: engine,
                    forms: [FormHostingTests.ExampleView()]);

                Assert.AreEqual(string.Join(" | ", printed), string.Join(" | ", actual), $"{engine}, As {type}");
            }
        }
    }

    [TestMethod]
    [HostedRow(ListBox, DisplayName = "ListBox")]
    [HostedRow(ComboBox, DisplayName = "ComboBox")]
    public async Task ARowThatAddItemMade_HasTenColumns_OfText(UserFormHost host, string control)
    {
        using var hosting = HostedUserForms.On(host);

        await AssertPrintsAsync(hosting.World, control,
            [
                "L.AddItem \"a\": L.AddItem \"b\"",
                "Debug.Print S(L.List(0)) & \", \" & S(L.List(0, 1)) & \", \" & S(L.List)",
                "L.List(0, 1) = 5: Debug.Print S(L.List(0, 1))",
                "L.List(0, 9) = \"far\": Debug.Print S(L.Column(9, 0))",
                "L.List(0, 1) = Null: E",
                "Debug.Print S(L.List(0, 10)): E",
                "L.List(0, 10) = \"x\": E",
                "Debug.Print S(L.List(2, 0)): E",
                "L.AddItem: Debug.Print S(L.List(2))",
            ],
            ["String a, Null, 0 To 1, 0 To 9", "String 5", "String far", "-2147352571", "-2147024809", "380", "381", "Null"]);
    }

    [TestMethod]
    [HostedRow(ListBox, DisplayName = "ListBox", DiffersInRDForms = RDFormsDifferences.AddItemPastTheEnd)]
    [HostedRow(ComboBox, DisplayName = "ComboBox", DiffersInRDForms = RDFormsDifferences.AddItemPastTheEnd)]
    public async Task ARowAddedPastTheEnd_IsAnInvalidArgument(UserFormHost host, string control)
    {
        using var hosting = HostedUserForms.On(host);

        await AssertPrintsAsync(hosting.World, control, ["L.AddItem \"a\"", "L.AddItem \"b\", 99: E", "Debug.Print L.ListCount"], ["-2147024809", "1"]);
    }

    private static readonly string[] Arrays =
    [
        "L.List = Cells()",
        "Debug.Print S(L.List) & \", \" & S(L.Column)",
        "Debug.Print S(L.List(0, 1)) & \", \" & S(L.List(0, 2)) & \", \" & S(L.List(1, 1)) & \", \" & S(L.List(1, 2))",
        "Debug.Print S(L.Column(1)): E",
        "L.ListIndex = 1: Debug.Print S(L.Column(1))",
        "L.Column(0, 0) = \"new\": Debug.Print S(L.List(0, 0))",
        "L.Column = Cells(): Debug.Print S(L.List) & \", \" & S(L.List(0, 1)) & \", \" & S(L.List(2, 0))",
        "L.List = Array(\"p\", 7): Debug.Print S(L.List) & \", \" & S(L.List(1))",
        "L.Column = Array(\"p\", 7): Debug.Print S(L.List) & \", \" & S(L.List(0, 1))",
    ];

    private static readonly string[] ArraysPrinted =
    [
        "0 To 1, 0 To 2, 0 To 2, 0 To 1", "String a1, Double 1.5, Long 12, Empty", "381", "Long 12", "String new", "0 To 2, 0 To 1, String b0, Double 1.5",
        "0 To 1, 0 To 0, Integer 7", "0 To 0, 0 To 1, Integer 7",
    ];

    [TestMethod]
    [HostedRow(ListBox, DisplayName = "ListBox")]
    [HostedRow(ComboBox, DisplayName = "ComboBox")]
    public async Task AnArrayGivenToAList_IsItsRowsAndColumns_InItsTypes(UserFormHost host, string control)
    {
        using var hosting = HostedUserForms.On(host);

        await AssertPrintsAsync(hosting.World, control, Arrays, ArraysPrinted);
    }

    [TestMethod]
    [HostedRow]
    [TestCategory(TestCategories.Slow)]
    public async Task AnArrayGivenToAList_IsItsRowsAndColumns_AcrossTheExternalHost(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host, external: true);

        await AssertPrintsAsync(hosting.World, ListBox, Arrays, ArraysPrinted);
    }

    [TestMethod]
    [HostedRow(ListBox, DisplayName = "ListBox")]
    [HostedRow(ComboBox, DisplayName = "ComboBox")]
    public async Task WhatIsNoArrayOfRows_IsRefused_AndLeavesTheList(UserFormHost host, string control)
    {
        using var hosting = HostedUserForms.On(host);

        await AssertPrintsAsync(hosting.World, control,
            [
                "Dim cube(0 To 1, 0 To 1, 0 To 1) As Variant",
                "L.AddItem \"a\"",
                "L.List = 5: E", "L.List = Empty: E", "L.List = Null: E", "L.Column = \"x\": E", "L.List = cube: E",
                "Debug.Print L.ListCount",
            ],
            ["381", "381", "381", "381", "380", "1"]);
    }

    // the Keys of a Dictionary with none, or the Split of an empty text.
    [TestMethod]
    [HostedRow(ListBox, DisplayName = "ListBox")]
    [HostedRow(ComboBox, DisplayName = "ComboBox")]
    public async Task AnArrayWithNoElements_EmptiesTheList(UserFormHost host, string control)
    {
        using var hosting = HostedUserForms.On(host);

        await AssertPrintsAsync(hosting.World, control, ["L.AddItem \"a\"", "L.List = Array(): E", "Debug.Print L.ListCount"], ["0", "0"]);
    }

    [TestMethod]
    [HostedRow(ListBox, DisplayName = "ListBox")]
    [HostedRow(ComboBox, DisplayName = "ComboBox")]
    public async Task ColumnSettings_AreReadAndCheckedAsMicrosoftFormsDoes(UserFormHost host, string control)
    {
        using var hosting = HostedUserForms.On(host);

        await AssertPrintsAsync(hosting.World, control,
            [
                "L.List = Cells()",
                "L.ColumnCount = 3: Debug.Print S(L.ColumnCount)",
                "L.ColumnCount = -2: E",
                "L.ColumnWidths = \"1 in;2 cm;30\": Debug.Print S(L.ColumnWidths)",
                "L.ColumnWidths = \"abc\": E",
                "L.ColumnHeads = True: Debug.Print S(L.ColumnHeads)",
                "L.BoundColumn = -1: E",
                "L.ListIndex = 0",
                "L.TextColumn = 2: Debug.Print S(L.TextColumn) & \", \" & S(L.Text)",
                "L.TextColumn = 0: Debug.Print S(L.Text)",
            ],
            ["Long 3", "380", "String 72 pt;56.7 pt;30 pt", "-2147352571", "Boolean True", "380", "Long 2, String a1", "String 0"]);
    }

    [TestMethod]
    [HostedRow(ListBox, DisplayName = "ListBox")]
    [HostedRow(ComboBox, DisplayName = "ComboBox")]
    public async Task Value_IsTheBoundColumnsCell_OfTheRowSelected(UserFormHost host, string control)
    {
        using var hosting = HostedUserForms.On(host);

        await AssertPrintsAsync(hosting.World, control,
            [
                "L.List = Cells()",
                "L.BoundColumn = 2: Debug.Print S(L.BoundColumn) & \", \" & S(L.Value)",
                "L.Value = \"A1\": Debug.Print L.ListIndex & \", \" & S(L.Value) & \", \" & S(L.Text)",
                "L.Value = \"zz\": E",
                "L.Value = 12: E",
                "Debug.Print L.ListIndex",
                "L.ListIndex = 1: Debug.Print S(L.Value)",
                "L.BoundColumn = 0: Debug.Print S(L.Value)",
                "L.Value = 0: Debug.Print L.ListIndex",
                "L.Value = Null: Debug.Print L.ListIndex",
            ],
            ["Long 2, Null", "0, String a1, String a0", "380", "380", "0", "Long 12", "Long 1", "0", "-1"]);
    }

    // an object given without Set is its default member's value, which is the language's rule.
    [TestMethod]
    [HostedRow]
    public async Task AControlGivenToAComboBox_IsItsDefaultMembersValue(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);

        await AssertPrintsAsync(hosting.World, ComboBox,
            ["Dim box As Object: Set box = ExampleView.Controls.Add(\"Forms.TextBox.1\")", "box.Text = \"typed\"", "L.Value = box: Debug.Print S(L.Value)", "box.Text = \"again\"", "L = box: Debug.Print S(L.Value)",
                "L.AddItem box.Text: Debug.Print S(L.List(0))"],
            ["String typed", "String again", "String again"]);
    }

    [TestMethod]
    [HostedRow("TextBox", new[] { "Debug.Print S(L.EnterKeyBehavior)", "L.EnterKeyBehavior = True: Debug.Print S(L.EnterKeyBehavior)" },
        new[] { "Boolean False", "Boolean True" }, DisplayName = "TextBox.EnterKeyBehavior")]
    [HostedRow("TextBox", new[] { "Debug.Print S(L.WordWrap)", "L.WordWrap = False: Debug.Print S(L.WordWrap)" },
        new[] { "Boolean True", "Boolean False" }, DisplayName = "TextBox.WordWrap")]
    [HostedRow("TextBox", new[] { "L.Text = \"four\": Debug.Print S(L.TextLength)" }, new[] { "Long 4" }, DisplayName = "TextBox.TextLength")]
    [HostedRow("TextBox", new[] { "Debug.Print S(L.LineCount): E" }, new[] { "2185" }, DisplayName = "TextBox.LineCount, without the focus")]
    [HostedRow(ComboBox, new[] { "Debug.Print S(L.ListRows)", "L.ListRows = 3: Debug.Print S(L.ListRows)", "L.ListRows = -1: E" },
        new[] { "Long 8", "Long 3", "380" }, DisplayName = "ComboBox.ListRows")]
    [HostedRow(ComboBox, new[] { "Debug.Print L.MatchEntry", "L.MatchEntry = 2: Debug.Print L.MatchEntry" }, new[] { "1", "2" }, DisplayName = "ComboBox.MatchEntry")]
    [HostedRow(ComboBox, new[] { "L.Text = \"four\": Debug.Print S(L.TextLength)" }, new[] { "Long 4" }, DisplayName = "ComboBox.TextLength")]
    [HostedRow(ComboBox, new[] { "Debug.Print S(L.LineCount): E" }, new[] { "2185" }, DisplayName = "ComboBox.LineCount, without the focus",
        DiffersInRDForms = RDFormsDifferences.ComboBoxLineCount)]
    [HostedRow(ComboBox, new[] { "L.DropDown: E" }, new[] { "0" }, DisplayName = "ComboBox.DropDown, before the form is shown")]
    [HostedRow(ComboBox, new[] { "Debug.Print S(L.List)" }, new[] { "Null" }, DisplayName = "ComboBox.List, with no rows")]
    [HostedRow(ListBox, new[] { "Debug.Print L.MatchEntry", "L.MatchEntry = 1: Debug.Print L.MatchEntry" }, new[] { "0", "1" }, DisplayName = "ListBox.MatchEntry")]
    [HostedRow("OptionButton", new[] { "Debug.Print S(L.GroupName)", "L.GroupName = \"size\": Debug.Print S(L.GroupName)" },
        new[] { "String", "String size" }, DisplayName = "OptionButton.GroupName")]
    public async Task AMemberOfAControl_IsMicrosoftForms(UserFormHost host, string control, string[] body, string[] printed)
    {
        using var hosting = HostedUserForms.On(host);

        await AssertPrintsAsync(hosting.World, control, body, printed);
    }

    [TestMethod]
    [HostedRow]
    public async Task OptionButtonsOfOneContainer_AreAGroupForEachGroupName(UserFormHost host)
    {
        using var hosting = HostedUserForms.On(host);

        await AssertPrintsAsync(hosting.World, "OptionButton",
            [
                "Dim same As Object, other As Object",
                "Set same = ExampleView.Controls.Add(\"Forms.OptionButton.1\"): Set other = ExampleView.Controls.Add(\"Forms.OptionButton.1\")",
                "L.GroupName = \"size\": same.GroupName = \"Size\": other.GroupName = \"colour\"",
                "L.Value = True: other.Value = True: Debug.Print L.Value & same.Value & other.Value",
                "same.Value = True: Debug.Print L.Value & same.Value & other.Value",
            ],
            ["TrueFalseTrue", "FalseTrueTrue"]);
    }
}
