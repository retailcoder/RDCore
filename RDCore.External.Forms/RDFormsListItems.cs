using RDCore.External.Automation;
using RDCore.Forms.Model;
using System.Globalization;
using System.Runtime.CompilerServices;

namespace RDCore.External.Forms.RDForms;

// the handle of the items of a form's ListBox or ComboBox, its Items, and of those handles of its items that the program has: one to an item, however it changes
// or moves, so that a program that asks for it twice gets the same object. Used on the UI thread only.
internal sealed class RDFormsListItems(RDFormsForm form, ComponentInstance component)
{
    // by ListItem.Identity: the handle of an item that neither the list nor the program has any more goes with it.
    private readonly ConditionalWeakTable<object, RDFormsListItem> _handles = [];

    public RDFormsForm Form { get; } = form;

    public ComponentInstance Component { get; } = component;

    public ListItems Items { get; } = ListItems.Of(component);

    public RDFormsListItem HandleOf(ListItem item) => _handles.GetValue(item.Identity, _ => new RDFormsListItem(this, item));

    // the handles have their items as the list has them now, which is what an item reads once it is removed.
    public void Remember()
    {
        // a program that holds no item, and a Visual Basic form's holds none: the list is not gone through.
        if (!_handles.Any())
        {
            return;
        }

        foreach (var item in Items)
        {
            if (_handles.TryGetValue(item.Identity, out var handle))
            {
                handle.Last = item;
            }
        }
    }

    // the items changed, or may have: the program's pictures that none has any more are let go of. A removed item that the program has keeps its own.
    public void KeepPictures() => Form.Pictures.KeepItems(Component, Icons());

    // read only where the list holds a picture of the program's.
    private IEnumerable<byte[]?> Icons()
    {
        Remember();
        foreach (var item in Items)
        {
            yield return item.Icon;
        }

        foreach (var (_, handle) in _handles)
        {
            yield return handle.Last.Icon;
        }
    }

    public override string ToString() => $"{Component}.Items";
}

// the handle of an item of a ListBox or ComboBox.
internal sealed class RDFormsListItem(RDFormsListItems list, ListItem item)
{
    public RDFormsListItems List { get; } = list;

    // the item as the list last had it.
    public ListItem Last { get; set; } = item;

    // where the item is in the list; -1 once it is removed.
    public int Index => List.Items.IndexOf(Last);

    public ListItem Current
    {
        get
        {
            if (Index is >= 0 and var index)
            {
                Last = List.Items[index];
            }

            return Last;
        }
    }

    public override string ToString() => $"{List}.Item";
}

// the members of a list's Items (Count, Item, its default member, by index from 0 or by name, and its enumerator) and of an item. They run on the UI thread.
// What the list refuses is an error of VB's: 381 for an item it does not have, and 5 for a name another item has.
internal static class RDFormsListItemsMembers
{
    private const int UnknownName = unchecked((int)0x80020006);

    public static object? Invoke(RDFormsListItems list, string member, AutomationInvocation invocation, object?[] arguments, CultureInfo culture)
    {
        if (invocation is AutomationInvocation.Let or AutomationInvocation.Set)
        {
            throw new AutomationException(UnknownName, $"{list}.{member} cannot be assigned.");
        }

        try
        {
            switch (member.ToUpperInvariant())
            {
                case "COUNT":
                    RDFormsArrayMembers.Takes(list, member, arguments, 0);
                    return list.Items.Count;

                case "ITEM" or "_DEFAULT" or RDFormsArrayMembers.DefaultMember:
                    RDFormsArrayMembers.Takes(list, member, arguments, 1);
                    return list.HandleOf(arguments[0] is string name ? list.Items[name] : list.Items[RDFormsArrayMembers.IndexOf(arguments[0], culture)]);

                // the items the list has when For Each starts.
                case "_NEWENUM" or RDFormsArrayMembers.EnumerationMember:
                    RDFormsArrayMembers.Takes(list, member, arguments, 0);
                    return new RDFormsControlsEnumerator([.. list.Items.Select(list.HandleOf)]);

                default:
                    throw new AutomationException(UnknownName, $"{list} has no member named {member}.");
            }
        }
        catch (FormErrorException exception)
        {
            throw RDFormsAutomationServer.FormFailure(exception.Error);
        }
    }

    public static object? Invoke(RDFormsListItem item, string member, AutomationInvocation invocation, object?[] arguments, CultureInfo culture)
    {
        if (invocation is AutomationInvocation.Let or AutomationInvocation.Set)
        {
            Assign(item, member, invocation, arguments, culture);
            return null;
        }

        var list = item.List;
        object value = member.ToUpperInvariant() switch
        {
            "TEXT" => item.Current.Text,
            "NAME" => item.Current.Name,
            "TAG" => item.Current.Tag,
            "ICON" => list.Form.Pictures.ItemPictureOf(list.Component, item.Current.Icon, item, member),
            "INDEX" => item.Index,
            _ => throw new AutomationException(UnknownName, $"{item} has no member named {member}."),
        };
        RDFormsArrayMembers.Takes(item, member, arguments, 0);
        return value;
    }

    private static void Assign(RDFormsListItem item, string member, AutomationInvocation invocation, object?[] arguments, CultureInfo culture)
    {
        var list = item.List;
        switch (member.ToUpperInvariant())
        {
            case "TEXT" or "INDEX":
                throw RDFormsAutomationServer.FormFailure(FormError.PropertyIsReadOnly(member));

            case "NAME" when invocation is AutomationInvocation.Let:
                Replace(item.Current with { Name = Text() });
                return;

            case "TAG" when invocation is AutomationInvocation.Let:
                Replace(item.Current with { Tag = Text() });
                return;

            case "ICON":
                RDFormsArrayMembers.Takes(item, member, arguments, 1);
                var picture = RDFormsPictures.BytesOf(item, member, arguments[0]);
                Replace(item.Current with { Icon = picture });
                list.Form.Pictures.HoldItem(list.Component, arguments[0], picture);
                list.KeepPictures();
                return;

            default:
                throw new AutomationException(UnknownName, $"{item} has no member named {member} to assign.");
        }

        string Text()
        {
            RDFormsArrayMembers.Takes(item, member, arguments, 1);
            return (string)RDFormsValues.LetCoerced(arguments[0], typeof(string), culture)!;
        }

        // a removed item has no place in the list: 381.
        void Replace(ListItem changed)
        {
            try
            {
                list.Items.Replace(item.Index, changed);
            }
            catch (FormErrorException exception)
            {
                throw RDFormsAutomationServer.FormFailure(exception.Error);
            }
        }
    }
}
