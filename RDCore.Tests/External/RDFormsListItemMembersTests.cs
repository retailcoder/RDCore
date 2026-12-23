using NSubstitute;
using RDCore.External.Automation;
using RDCore.External.Forms;
using RDCore.External.Forms.RDForms;
using RDCore.SDK.Workspace.Forms;
using RDCore.Tests.Runtime.Pictures;
using System.Globalization;
using System.Runtime.InteropServices;

namespace RDCore.Tests.External;

/// <summary>
/// The <c>Items</c> and the <c>SelectedItem</c> of an RDForms ListBox and ComboBox, reached by name through the RDForms host's automation server as a program
/// reaches them: one object to a list's items and one to each item, which follows its item as the list changes.
/// </summary>
[TestClass]
[TestCategory("External host")]
public sealed class RDFormsListItemMembersTests
{
    private const int VisualBasicError = unchecked((int)0x800A0000);
    private const int UnknownName = unchecked((int)0x80020006);
    private const int TypeMismatch = unchecked((int)0x80020005);

    private const string Document =
        "<Form xmlns=\"https://rubberduckvba.ca/schemas/rdforms\" FormatVersion=\"1\" Name=\"Form1\">\n" +
        "  <ListBox Name=\"List1\" Left=\"8\" Top=\"8\" Width=\"121\" Height=\"69\" TabIndex=\"0\" />\n" +
        "  <ComboBox Name=\"Combo1\" Left=\"8\" Top=\"88\" Width=\"121\" Height=\"21\" TabIndex=\"1\" />\n" +
        "</Form>\n";

    private static object? Invoke(RDFormsFormHost host, object target, string member, AutomationInvocation invocation, params object?[] arguments)
        => host.Server.Invoke(target, member, invocation, arguments, new bool[arguments.Length], CultureInfo.InvariantCulture);

    private static object? Get(RDFormsFormHost host, object target, string member, params object?[] arguments)
        => Invoke(host, target, member, AutomationInvocation.Get, arguments);

    private static void Call(RDFormsFormHost host, object target, string member, params object?[] arguments)
        => Invoke(host, target, member, AutomationInvocation.Method, arguments);

    private static void Let(RDFormsFormHost host, object target, string member, object? value) => Invoke(host, target, member, AutomationInvocation.Let, value);

    private static void Set(RDFormsFormHost host, object target, string member, object? value) => Invoke(host, target, member, AutomationInvocation.Set, value);

    private static object Item(RDFormsFormHost host, object list, object index) => Get(host, Get(host, list, "Items")!, "Item", index)!;

    private static int ErrorOf(Action call) => Assert.ThrowsExactly<AutomationException>(call).HResult;

    // CA1416: reading a wrapper's object asks nothing of COM, whatever the platform.
#pragma warning disable CA1416
    private static bool IsNothing(object? value) => value is DispatchWrapper { WrappedObject: null };
#pragma warning restore CA1416

    // a list of the form, with the items Oak, Pine and Elm.
    private static void OnList(string name, Action<RDFormsFormHost, object> test)
    {
        var host = new RDFormsFormHost(new RDFormsAutomationServer(RDFormsPlatform.Headless));
        var form = host.Create(new FormDefinition("Form1", ReadOnlyMemory<byte>.Empty)
        {
            Kind = FormDesignerKind.RDForms, Caption = "Form1", DesignerText = Document,
        });
        try
        {
            var list = Get(host, form, name)!;
            foreach (var text in new[] { "Oak", "Pine", "Elm" })
            {
                Call(host, list, "AddItem", text);
            }

            test(host, list);
        }
        finally
        {
            host.Destroy(form);
        }
    }

    [TestMethod]
    [DataRow("List1")]
    [DataRow("Combo1")]
    public void Items_AndEachItem_AreOneObject_ByIndexOrByName(string name) => OnList(name, (host, list) =>
    {
        var items = Get(host, list, "Items")!;
        var pine = Get(host, items, "Item", 1)!;
        Let(host, pine, "Name", "pine");

        Assert.AreSame(items, Get(host, list, "Items"));
        Assert.AreEqual(3, Get(host, items, "Count"));
        Assert.AreEqual("Pine", Get(host, pine, "Text"));
        Assert.AreEqual(1, Get(host, pine, "Index"));
        foreach (var index in new object[] { 1, 1.4, "PINE" })
        {
            Assert.AreSame(pine, Get(host, items, "_Default", index), $"early bound: {index}");
            Assert.AreSame(pine, Get(host, items, "[DISPID=0]", index), $"late bound: {index}");
            Assert.AreSame(pine, Get(host, list, "Items", index), $"late bound, in one call: {index}");
        }

        foreach (var index in new object[] { -1, 3, "elm", "" })
        {
            Assert.AreEqual(VisualBasicError | 381, ErrorOf(() => Get(host, items, "Item", index)), $"no item {index}");
        }
    });

    [TestMethod]
    [DataRow("List1")]
    [DataRow("Combo1")]
    public void SelectedItem_IsTheItemAtSelectedIndex_OrNothing(string name) => OnList(name, (host, list) =>
    {
        Assert.IsTrue(IsNothing(Get(host, list, "SelectedItem")));

        Let(host, list, "SelectedIndex", 1);

        Assert.AreSame(Item(host, list, 1), Get(host, list, "SelectedItem"));
    });

    [TestMethod]
    public void ItemsAndAnItem_AreOfRDFormsClasses_AndRaiseNoEvents() => OnList("List1", (host, list) =>
    {
        foreach (var (target, own, other) in new[] { (Get(host, list, "Items")!, "ListItems", "ListItem"), (Item(host, list, 0), "ListItem", "ListItems") })
        {
            Assert.IsTrue(host.Server.Owns(target));
            Assert.AreEqual($"RDForms.{own}", host.Server.ClassNameOf(target));
            Assert.IsTrue(host.Server.IsInstanceOf(target, "RDForms", own));
            Assert.IsFalse(host.Server.IsInstanceOf(target, "RDForms", other));
            Assert.IsNull(host.Server.IsInstanceOf(target, "VB", own));
            Assert.AreEqual(unchecked((int)0x80004001), ErrorOf(() => host.Server.Advise(target, Substitute.For<IAutomationEventSink>())), "E_NOTIMPL");
            host.Server.Unadvise(target);
        }
    });

    [TestMethod]
    public void AnItemsNameAndTag_AreAssigned_ItsTextAndIndexAreReadOnly() => OnList("List1", (host, list) =>
    {
        var oak = Item(host, list, 0);
        Let(host, oak, "Tag", 5);
        Let(host, oak, "Name", "tree");

        Assert.AreEqual("5", Get(host, oak, "Tag"), "a number assigned to Tag is its text");
        Assert.AreEqual("tree", Get(host, oak, "Name"));
        Assert.AreEqual(VisualBasicError | 5, ErrorOf(() => Let(host, Item(host, list, 1), "Name", "TREE")), "a name another item has");
        Assert.AreEqual(VisualBasicError | 94, ErrorOf(() => Let(host, oak, "Tag", DBNull.Value)));
        Assert.AreEqual(VisualBasicError | 383, ErrorOf(() => Let(host, oak, "Text", "Ash")));
        Assert.AreEqual(VisualBasicError | 383, ErrorOf(() => Let(host, oak, "Index", 1)));
        Assert.AreEqual(VisualBasicError | 383, ErrorOf(() => Set(host, list, "Items", null)));
        Assert.AreEqual(VisualBasicError | 383, ErrorOf(() => Set(host, list, "SelectedItem", oak)));
        Assert.AreEqual(UnknownName, ErrorOf(() => Get(host, oak, "[DISPID=0]")), "an item has no default member: error 438");
        Assert.AreEqual(UnknownName, ErrorOf(() => Call(host, Get(host, list, "Items")!, "Add", "Ash")), "the list adds and removes items");
    });

    [TestMethod]
    [DataRow("List1")]
    [DataRow("Combo1")]
    public void AnItemHeld_FollowsItsItem_AndKeepsWhatItWasOnceRemoved(string name) => OnList(name, (host, list) =>
    {
        var pine = Item(host, list, 1);
        Let(host, pine, "Tag", "evergreen");

        Call(host, list, "RemoveItem", 0);
        Assert.AreEqual(0, Get(host, pine, "Index"));
        Assert.AreSame(pine, Item(host, list, 0));

        // changed through the list, and not read through the item before the list has it no more.
        Invoke(host, list, "List", AutomationInvocation.Let, 0, "Larch");
        Call(host, list, "RemoveItem", 0);
        Assert.AreEqual(-1, Get(host, pine, "Index"));
        Assert.AreEqual("Larch", Get(host, pine, "Text"));
        Assert.AreEqual("evergreen", Get(host, pine, "Tag"));
        Assert.AreEqual(VisualBasicError | 381, ErrorOf(() => Let(host, pine, "Tag", "x")));

        var elm = Item(host, list, 0);
        Call(host, list, "Clear");
        Assert.AreEqual(-1, Get(host, elm, "Index"));
        Assert.AreEqual("Elm", Get(host, elm, "Text"));
    });

    [TestMethod]
    public void ForEach_GoesThroughTheItemsThereWereWhenItStarted() => OnList("List1", (host, list) =>
    {
        var enumerator = Get(host, Get(host, list, "Items")!, "_NewEnum")!;
        Call(host, list, "RemoveItem", 2);
        var texts = new List<object?>();
        while (host.Server.MoveNext(enumerator, out var item))
        {
            texts.Add(Get(host, item!, "Text"));
        }

        CollectionAssert.AreEqual(new object[] { "Oak", "Pine", "Elm" }, texts);
    });

    // a picture of the program's is the session's object, which the list lets go of once no item has it.
    [TestMethod]
    [DataRow("List1")]
    [DataRow("Combo1")]
    public void AnItemsIcon_IsTheProgramsOwnPicture_UntilTheItemIsGivenAnother(string name) => OnList(name, (host, list) =>
    {
        var session = Substitute.For<ISessionObjectHost>();
        var picture = new SessionObjectReference("picture 1", session) { Picture = new SessionPicture(TestPictureFiles.Gif(7, 5), 7, 5, IsNew: false) };
        var pine = Item(host, list, 1);
        Assert.IsTrue(IsNothing(Get(host, pine, "Icon")));

        Set(host, pine, "Icon", picture);
        Assert.AreSame(picture, Get(host, pine, "Icon"));
        Assert.AreSame(picture, Get(host, list, "ItemIcon", 1), "the picture ItemIcon(1) reads");
        Assert.AreEqual(TypeMismatch, ErrorOf(() => Let(host, pine, "Icon", 5)));

        Call(host, list, "RemoveItem", 0);
        Assert.AreSame(picture, Get(host, pine, "Icon"));
        session.DidNotReceiveWithAnyArgs().Release(default!, default);

        Set(host, pine, "Icon", null);
        Assert.IsTrue(IsNothing(Get(host, pine, "Icon")));
        session.Received(1).Release("picture 1", 1);
    });

    [TestMethod]
    public void ARemovedItemThatIsHeld_KeepsItsIcon() => OnList("List1", (host, list) =>
    {
        var picture = new SessionObjectReference("picture 1", Substitute.For<ISessionObjectHost>())
        {
            Picture = new SessionPicture(TestPictureFiles.Gif(7, 5), 7, 5, IsNew: false),
        };
        var pine = Item(host, list, 1);
        Set(host, pine, "Icon", picture);

        Call(host, list, "RemoveItem", 1);

        Assert.AreSame(picture, Get(host, pine, "Icon"));
    });
}
