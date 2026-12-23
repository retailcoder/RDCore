using RDCore.Forms.Xaml;
using RDCore.SDK.Workspace;
using RDCore.Tests.Cli;
using RDCore.Tests.Runtime.Pictures;

namespace RDCore.Tests.Workspace.Forms;

/// <summary>
/// A program's use of the <c>Items</c> and the <c>SelectedItem</c> of an RDForms form's ListBox and ComboBox, early bound and through an <c>Object</c>. The form
/// is hosted by RDForms, headless.
/// </summary>
[TestClass]
public sealed class RDFormsListItemTests
{
    private const string Document =
        "<Form xmlns=\"https://rubberduckvba.ca/schemas/rdforms\" FormatVersion=\"1\" Name=\"Form2\">\n" +
        "  <ListBox Name=\"List1\" Left=\"8\" Top=\"8\" Width=\"121\" Height=\"69\" TabIndex=\"0\" />\n" +
        "  <ComboBox Name=\"Combo1\" Left=\"8\" Top=\"88\" Width=\"121\" Height=\"21\" TabIndex=\"1\" />\n" +
        "</Form>\n";

    private const string Code =
        "Attribute VB_Name = \"Form2\"\r\n" +
        "Attribute VB_GlobalNameSpace = False\r\n" +
        "Attribute VB_Creatable = False\r\n" +
        "Attribute VB_PredeclaredId = True\r\n" +
        "Attribute VB_Exposed = False\r\n" +
        "Option Explicit\r\n";

    private static readonly string Folder = Path.Combine(Path.GetTempPath(), $"rdcore-list-items-{Guid.NewGuid():N}");

    [ClassInitialize]
    public static void WritePicture(TestContext _)
    {
        Directory.CreateDirectory(Folder);
        File.WriteAllBytes(Path.Combine(Folder, "pic.gif"), TestPictureFiles.Gif(7, 5));
    }

    [ClassCleanup]
    public static void DeletePicture() => Directory.Delete(Folder, recursive: true);

    private static async Task<string[]> RunAsync(string list, string body)
    {
        var program = $"""
            Attribute VB_Name = "Program"
            Option Explicit
            Public Sub Main()
            {body.Replace("$list", list, StringComparison.Ordinal).Replace("$picture", Path.Combine(Folder, "pic.gif"), StringComparison.Ordinal)}
            Unload Form2
            End Sub

            """.ReplaceLineEndings("\r\n");
        var libraries = new ModuleWorkspace.WorkspaceLibraries([], VisualBasicFormLifecycleTests.Shipped) with
        {
            Outside = VisualBasicFormLifecycleTests.RDFormsWorld(),
        };
        return await ModuleWorkspace.RunAsync([], program, libraries, [("Form2", Code, FormXamlDocumentReader.DescriptorOf(Document))], SupportedLanguages.VB6);
    }

    [TestMethod]
    [TestCategory(TestCategories.Slow)]
    [DataRow("Form2.List1", DisplayName = "a ListBox")]
    [DataRow("Form2.Combo1", DisplayName = "a ComboBox")]
    public async Task AProgram_ReachesAListsItems_AndItsSelectedItem(string list)
    {
        var printed = await RunAsync(list, """
            Dim item As RDForms.ListItem, held As RDForms.ListItem, o As Object, c As Object, v As Variant, p As StdPicture
            $list.AddItem "Oak": $list.AddItem "Pine"
            Debug.Print $list.SelectedItem Is Nothing
            $list.Items(1).Tag = "evergreen"
            $list.Items(0).Name = "oak"
            $list.SelectedIndex = 1
            Debug.Print $list.SelectedItem.Text; " "; $list.SelectedItem.Tag
            Debug.Print ($list.Items(1) Is $list.SelectedItem) & " " & $list.Items.Count
            Debug.Print TypeName($list.Items) & " " & TypeName($list.Items(0)) & " " & (TypeOf $list.Items(0) Is RDForms.ListItem)
            For Each item In $list.Items
            Debug.Print item.Index & " " & item.Text
            Next
            Set o = $list
            Debug.Print o.Items("OAK").Text & " " & o.SelectedItem.Tag & " " & o.Items.Item(0).Index
            o.Items(0).Tag = "late"
            Set c = o.Items
            Debug.Print c(0).Tag
            For Each v In c
            Debug.Print v.Tag
            Next
            Set p = LoadPicture("$picture")
            Set $list.Items(1).Icon = p
            Debug.Print ($list.Items(1).Icon Is p) & " " & ($list.Items(0).Icon Is Nothing)
            Set $list.Items(1).Icon = Nothing
            Debug.Print $list.Items(1).Icon Is Nothing
            Set held = $list.Items(1)
            $list.RemoveItem 0
            Debug.Print held.Index & " " & (held Is $list.Items(0))
            $list.Clear
            Debug.Print held.Index & " " & held.Text
            On Error Resume Next
            held.Tag = "x"
            Debug.Print Err.Number & ""
            Err.Clear
            v = $list.SelectedItem.Text
            Debug.Print Err.Number & ""
            """);

        CollectionAssert.AreEqual(new[]
        {
            "True", "Pine evergreen", "True 2", "ListItems ListItem True", "0 Oak", "1 Pine", "Oak evergreen 0", "late", "late", "evergreen",
            "True True", "True", "0 True", "-1 Pine", "381", "91",
        }, printed, string.Join(" | ", printed));
    }
}
