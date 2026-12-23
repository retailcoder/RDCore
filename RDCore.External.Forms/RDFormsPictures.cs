using RDCore.External.Automation;
using RDCore.Forms.Model;

namespace RDCore.External.Forms.RDForms;

// the pictures of the program's that the properties of a form's components hold. RDForms holds a picture as the bytes of its file; the program's picture is
// held too, so that reading the property gives the program its own picture back (`Picture1.Picture Is p`), and the session holds the picture until the property
// lets go of it: another picture, Nothing, or the form's end. A list's items hold theirs the same way (ItemIcon(i), Items(i).Icon). Used on the UI thread only.
internal sealed class RDFormsPictures
{
    private const int TypeMismatch = unchecked((int)0x80020005);
    private const int NotImplemented = unchecked((int)0x80004001);

    private readonly Dictionary<(ComponentInstance Component, string Property), Held> _held = [];

    // the pictures of the program's that a list's items hold, each by the bytes it gave its item: the bytes follow the item through AddItem and
    // RemoveItem, and the picture is let go of once no item has them.
    private readonly Dictionary<ComponentInstance, List<Held>> _items = [];

    // a picture of the program's, and the times it was given to the property: what the session is told when the property lets go of it.
    private sealed record class Held(SessionObjectReference Picture, byte[] Bytes, int Crossings);

    public static bool IsPicture(PropertyDefinition property) => property.ValueType == typeof(byte[]);

    // a property the window answers whose value is a picture: a list's ItemIcon(i).
    public static bool IsPicture(MethodDefinition property) => property.Value is { TypeName: "Picture" };

    // what an item's picture is given for what the program assigns, as a picture property is (Assign): the bytes of a picture of the program's, and none for
    // Nothing or an empty picture, which the item reads back as Nothing. Anything else is a type mismatch (13).
    public static byte[]? BytesOf(object owner, string member, object? value) => value switch
    {
        // CA1416: a wrapper of no object asks nothing of COM, whatever the platform.
#pragma warning disable CA1416
        null or System.Runtime.InteropServices.DispatchWrapper { WrappedObject: null } => null,
#pragma warning restore CA1416
        SessionObjectReference { Picture: { } picture } => picture.Bytes.Length == 0 ? null : picture.Bytes,
        _ => throw new AutomationException(TypeMismatch, $"{owner}.{member}: only a picture, or Nothing, can be given to it."),
    };

    // an item was given the program's picture: it is held while an item has its bytes.
    public void HoldItem(ComponentInstance component, object? value, byte[]? bytes)
    {
        if (value is SessionObjectReference reference && bytes is not null)
        {
            if (!_items.TryGetValue(component, out var held))
            {
                _items[component] = held = [];
            }

            held.Add(new Held(reference, bytes, 1));
        }
    }

    // an item's picture, as the program reads it: its own picture, while the item has what it was given; Nothing for none. One the item has from the
    // form's file is not given to a program, as a picture property's is not.
    public object ItemPictureOf(ComponentInstance component, byte[]? stored, object owner, string member)
    {
        if (stored is null)
        {
            return RDFormsValues.Nothing;
        }

        return _items.TryGetValue(component, out var held) && held.FirstOrDefault(item => ReferenceEquals(item.Bytes, stored)) is { } given
            ? given.Picture
            : throw new AutomationException(NotImplemented, $"{owner}.{member}: a picture of the form's file cannot be given to a program.");
    }

    // the icons of the list's items are what they are now: a picture of the program's that none has the bytes of is let go of.
    public void KeepItems(ComponentInstance component, IEnumerable<byte[]?> icons)
    {
        if (!_items.TryGetValue(component, out var held))
        {
            return;
        }

        var kept = icons.ToList();
        foreach (var gone in held.Where(item => !kept.Any(icon => ReferenceEquals(icon, item.Bytes))).ToList())
        {
            held.Remove(gone);
            gone.Picture.Host.Release(gone.Picture.SessionObject, gone.Crossings);
        }
    }

    // what a picture property takes for what the program assigns: the bytes of a picture of the program's, and none for Nothing or for an empty picture
    // (LoadPicture()). Anything else is a type mismatch (13).
    public byte[]? Assign(ComponentInstance component, PropertyDefinition property, object? value)
    {
        var key = (component, property.Name);
        switch (value)
        {
            // Nothing, which a Set gives as a wrapper of no object. CA1416: a wrapper of no object asks nothing of COM, whatever the platform.
#pragma warning disable CA1416
            case null or System.Runtime.InteropServices.DispatchWrapper { WrappedObject: null }:
#pragma warning restore CA1416
                Release(key);
                return null;

            case SessionObjectReference { Picture: { } picture } reference:
                var bytes = picture.Bytes.Length == 0 ? null : picture.Bytes;
                if (_held.TryGetValue(key, out var held) && held.Picture.SessionObject == reference.SessionObject)
                {
                    _held[key] = held with { Bytes = bytes ?? [], Crossings = held.Crossings + 1 };
                }
                else
                {
                    Release(key);
                    _held[key] = new Held(reference, bytes ?? [], 1);
                }

                return bytes;

            default:
                throw new AutomationException(TypeMismatch, $"{component}.{property.Name}: only a picture, or Nothing, can be given to it.");
        }
    }

    // the program's own picture, while the property holds what it was given; null when the property was given none, or holds a picture of its designer's.
    public SessionObjectReference? PictureOf(ComponentInstance component, PropertyDefinition property, byte[]? stored)
        => _held.TryGetValue((component, property.Name), out var held) && (ReferenceEquals(held.Bytes, stored) || held.Bytes.Length == 0 && stored is null)
            ? held.Picture
            : null;

    // the form ends: every picture its components hold is let go of.
    public void ReleaseAll()
    {
        foreach (var key in _held.Keys.ToList())
        {
            Release(key);
        }

        foreach (var component in _items.Keys.ToList())
        {
            KeepItems(component, []);
        }
    }

    private void Release((ComponentInstance, string) key)
    {
        if (_held.Remove(key, out var held))
        {
            held.Picture.Host.Release(held.Picture.SessionObject, held.Crossings);
        }
    }
}
