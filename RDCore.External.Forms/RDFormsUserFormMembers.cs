using RDCore.External.Automation;
using RDCore.Forms.Avalonia.Controls;
using RDCore.Forms.Libraries;
using RDCore.Forms.Model;
using RDCore.Forms.Porting;
using RDCore.SDK.Runtime.Libraries;
using RDCore.SDK.Workspace.Forms;
using System.Globalization;

namespace RDCore.External.Forms.RDForms;

// the classes of Microsoft Forms, as its library's description declares them: what a UserForm's program can name.
internal static class RDFormsMicrosoftForms
{
    public const string Library = "MSForms";

    // the class whose members and events every control has as well as its own, its place, its Tag and its Enter among them.
    public const string Extender = FormsPortMap.ExtenderClass;

    private static readonly Lazy<Dictionary<string, ClassDescription>> Classes = new(() =>
        RDFormsLibraries.Instance.TryGet(RDFormsLibraries.MSForms, out var library)
            ? library.Classes.ToDictionary(declared => declared.Name, StringComparer.OrdinalIgnoreCase)
            : []);

    // the declarations of a member, one for each of its accessors: the class's own, else, for a control, the extender's. None for a name neither declares.
    public static IReadOnlyList<MemberDescription> MembersOf(string className, string member, bool isForm)
    {
        var own = Declared(className, member);
        return own.Count > 0 || isForm ? own : Declared(Extender, member);
    }

    public static EventDescription? EventOf(string className, string name, bool isForm)
        => Classes.Value.GetValueOrDefault(className)?.Events.FirstOrDefault(declared => Named(declared.Name, name))
            ?? (isForm ? null : Classes.Value.GetValueOrDefault(Extender)?.Events.FirstOrDefault(declared => Named(declared.Name, name)));

    public static string? DefaultMemberOf(string className)
        => Classes.Value.GetValueOrDefault(className)?.Members.FirstOrDefault(declared => declared.DispId == 0)?.Name;

    private static List<MemberDescription> Declared(string className, string member)
        => [.. (Classes.Value.GetValueOrDefault(className)?.Members ?? []).Where(declared => Named(declared.Name, member))];

    private static bool Named(string declared, string name) => string.Equals(declared, name, StringComparison.OrdinalIgnoreCase);
}

// a member of a UserForm or of one of its controls, as its program names it: Microsoft Forms' name, in points, with its values, which the port map's rows say
// for RDForms' own member. A name Microsoft Forms does not declare is a control of the form, and one it declares that RDForms has no member for raises 438.
internal static class RDFormsUserFormMembers
{
    private const int UnknownName = unchecked((int)0x80020006);

    private const string AcceleratorMember = "Accelerator";
    private const string CaptionMember = "Caption";
    private const string ControlsMember = "Controls";
    private const string MoveMember = "Move";
    private const string FrameClass = "Frame";

    // the members that name a range, of which RDForms reads no value: they are read, and none is assigned.
    private static readonly HashSet<string> Ranges = new(StringComparer.OrdinalIgnoreCase) { "ControlSource", "RowSource" };

    private static readonly PropertyDefinition<double>[] Sides = [Properties.Left, Properties.Top, Properties.Width, Properties.Height];

    // `invoke` is the model's member, by RDForms' name.
    public static object? Invoke(RDFormsAutomationServer server, RDFormsObject handle, string member, AutomationInvocation invocation, object?[] arguments,
        bool[] byReference, CultureInfo culture)
    {
        var className = handle.LegacyClass?.LegacyName ?? throw Unknown(handle, member);
        var assigns = invocation is AutomationInvocation.Let or AutomationInvocation.Set;
        if (RDFormsAutomationServer.IsDefaultMember(member))
        {
            member = RDFormsMicrosoftForms.DefaultMemberOf(className) ?? throw Unknown(handle, member);
        }

        var declared = RDFormsMicrosoftForms.MembersOf(className, member, handle.IsForm);
        if (declared.Count == 0)
        {
            var control = RDFormsAutomationServer.Control(handle, member) ?? throw Unknown(handle, member);
            return assigns ? server.Invoke(control, RDFormsAutomationServer.DefaultMemberName, invocation, arguments, byReference, culture)
                : arguments.Length == 0 ? control
                : throw Unknown(handle, member);
        }

        // Controls is not assigned, but what is given for an item of it is the item's.
        var assignsAnItem = Is(member, ControlsMember) && RDFormsAutomationServer.AssignsAnItem(RDFormsAutomationServer.DefaultMemberName, invocation, arguments);
        if (assigns && !assignsAnItem && !declared.Any(accessor => accessor.Kind is MemberKind.PropertyLet or MemberKind.PropertySet)
            || assigns && Ranges.Contains(member))
        {
            throw Unknown(handle, member);
        }

        // a list's columns, which RDForms' own members do not have: the form's window answers them as Microsoft Forms does, in its types.
        if (FormsPortMap.MSForms.HostedMemberOf(className, member) is { } hosted)
        {
            return assigns
                ? server.AssignThroughWindow(handle, hosted, invocation, WithRows(server, handle, invocation, arguments, culture), culture)
                : server.Call(handle, hosted, arguments, culture);
        }

        if (Is(member, ControlsMember) && !handle.IsForm)
        {
            throw Unknown(handle, member);
        }

        // what the form's file gives a member that RDForms does not show is not what RDForms' member would answer.
        var component = handle.Component;
        var unread = component.UnmodelledProperties.FindIndex(property => Is(property.Name, member));
        if (unread >= 0 && !assigns)
        {
            throw Unknown(handle, member);
        }

        var result = InvokeDeclared(server, handle, className, member, invocation, arguments, byReference, culture);
        if (assigns)
        {
            if (unread >= 0)
            {
                component.UnmodelledProperties.RemoveAt(unread);
            }

            return null;
        }

        return TypedAs(declared.FirstOrDefault(accessor => accessor.Kind is MemberKind.PropertyGet)?.Type, result);
    }

    private static object? InvokeDeclared(RDFormsAutomationServer server, RDFormsObject handle, string className, string member,
        AutomationInvocation invocation, object?[] arguments, bool[] byReference, CultureInfo culture)
    {
        var assigns = invocation is AutomationInvocation.Let or AutomationInvocation.Set;
        if (Is(member, AcceleratorMember))
        {
            return Accelerator(server, handle, member, assigns, arguments, culture);
        }

        // a UserForm's own caption has no access key, and its & is one.
        if (Is(member, CaptionMember) && !handle.IsForm && handle.Component.Class.Has(Properties.Caption))
        {
            if (!assigns)
            {
                return RDFormsCaption.Parse(handle.Component.Get(Properties.Caption)).Shown;
            }

            handle.Component.Set(Properties.Caption, WithAccessKey(TextOf(server, handle, arguments, culture), AccessKeyOf(handle)));
            return null;
        }

        if (Is(member, MoveMember))
        {
            Move(server, handle, arguments, byReference, culture);
            return null;
        }

        var port = FormsPortMap.MSForms.MemberOf(className, member);
        var name = port?.RDFormsName ?? member;
        var modelled = handle.Component.Class;
        if (modelled.Property(name) is null && modelled.Method(name) is null && !IsOfItsForm(name))
        {
            return server.InvokeFontShorthand(handle, name, invocation, arguments, culture, out var font) ? font : throw Unknown(handle, member);
        }

        var isLength = port?.Unit is PortUnit.Length or PortUnit.ScaleLength;
        if (assigns && arguments.Length > 0 && (isLength || port?.Value is not null))
        {
            // a copy: the caller writes the array it gave back into the variables passed by reference.
            arguments = [.. arguments[..^1], server.ValueOf(handle, arguments[^1], culture)];
            arguments[^1] = port!.Value is { } values
                ? values.Convert(RDFormsValues.LetCoerced(arguments[^1], typeof(int), culture)) is { IsConvertible: true } converted
                    ? converted.Value
                    : throw RDFormsAutomationServer.FormFailure(FormError.InvalidPropertyValue)
                : LengthUnits.PointsToPixels(RDFormsValues.SingleOf(arguments[^1], culture));
        }

        var result = server.InvokeMember(handle, name, invocation, arguments, byReference, culture);
        if (assigns)
        {
            return null;
        }

        if (port?.Value is { } legacy)
        {
            // a value the row gives no Microsoft Forms value for has none to answer.
            return legacy.Values.Where(pair => SameValue(pair.Value, result)).Select(pair => pair.Key).FirstOrDefault() ?? throw Unknown(handle, member);
        }

        return isLength ? (float)LengthUnits.PixelsToPoints(Convert.ToDouble(result, CultureInfo.InvariantCulture))
            : handle.IsForm && result is RDFormsObject active && ReferenceEquals(modelled.Method(name), Methods.ActiveControl) ? InForm(active)
            : result;
    }

    // the members every component has that are not of its class: its name, and the form's Controls.
    private static bool IsOfItsForm(string member) => Is(member, "Name") || Is(member, ControlsMember);

    // a form's ActiveControl is a control of the form itself: the Frame, for a control inside one.
    private static RDFormsObject InForm(RDFormsObject active)
    {
        var component = active.Component;
        while (component.Container is { Container: not null } container)
        {
            component = container;
        }

        return active.Form.HandleOf(component);
    }

    // the value a program assigns to a member of a list that takes a Variant, as the window takes it: an object given without Set (ComboBox1 = TextBox1) is
    // its value, and an array is the rows of the whole List or Column. A copy: the caller writes the array it gave back into the variables passed by reference.
    private static object?[] WithRows(RDFormsAutomationServer server, RDFormsObject handle, AutomationInvocation invocation, object?[] arguments,
        CultureInfo culture)
    {
        if (arguments.Length == 0)
        {
            return arguments;
        }

        var value = invocation is AutomationInvocation.Let ? server.ValueOf(handle, arguments[^1], culture) : arguments[^1];
        return [.. arguments[..^1], value is Array rows ? RDFormsValues.RowsOf(rows) : value];
    }

    // Move Left, Top, Width, Height, Layout, any of them left out: RDForms' Move takes none after one left out. Layout asks for a Layout event, which is not raised.
    private static void Move(RDFormsAutomationServer server, RDFormsObject handle, object?[] arguments, bool[] byReference, CultureInfo culture)
    {
        var pixels = new List<object?>();
        for (var index = 0; index < Math.Min(arguments.Length, Sides.Length); index++)
        {
            pixels.Add(arguments[index] is System.Reflection.Missing
                ? server.InvokeMember(handle, Sides[index].Name, AutomationInvocation.Get, [], [], culture)
                : LengthUnits.PointsToPixels(RDFormsValues.SingleOf(server.ValueOf(handle, arguments[index], culture), culture)));
        }

        if (pixels.Count > 0)
        {
            _ = server.InvokeMember(handle, MoveMember, AutomationInvocation.Method, [.. pixels], byReference, culture);
        }
    }

    private static object? Accelerator(RDFormsAutomationServer server, RDFormsObject handle, string member, bool assigns, object?[] arguments, CultureInfo culture)
    {
        if (!handle.Component.Class.Has(Properties.Caption))
        {
            throw Unknown(handle, member);
        }

        if (!assigns)
        {
            return AccessKeyOf(handle);
        }

        var text = TextOf(server, handle, arguments, culture);
        handle.Accelerator = text.Length > 0 ? text[..1] : string.Empty;
        handle.Component.Set(Properties.Caption,
            WithAccessKey(RDFormsCaption.Parse(handle.Component.Get(Properties.Caption)).Shown, handle.Accelerator));
        return null;
    }

    // the access key a program gave the control, else the one the caption its file gives it marks.
    private static string AccessKeyOf(RDFormsObject handle)
    {
        if (handle.Accelerator is null)
        {
            var parsed = RDFormsCaption.Parse(handle.Component.Get(Properties.Caption));
            handle.Accelerator = parsed.AccessKey is { } key ? parsed.Shown.Substring(key, 1) : string.Empty;
        }

        return handle.Accelerator;
    }

    // Microsoft Forms' caption is literal, and RDForms' doubles a literal & and marks the access key with one.
    private static string WithAccessKey(string caption, string key)
    {
        var at = key.Length == 0 ? -1 : caption.IndexOf(key, StringComparison.OrdinalIgnoreCase);
        return at < 0 ? Literal(caption) : $"{Literal(caption[..at])}&{Literal(caption[at..])}";
    }

    private static string Literal(string text) => text.Replace("&", "&&", StringComparison.Ordinal);

    private static string TextOf(RDFormsAutomationServer server, RDFormsObject handle, object?[] arguments, CultureInfo culture)
        => arguments.Length == 1
            ? (string)RDFormsValues.LetCoerced(server.ValueOf(handle, arguments[0], culture), typeof(string), culture)!
            : throw Unknown(handle, CaptionMember);

    private static bool SameValue(object model, object? read)
        => Equals(model, read) || model is int number && read is byte or short or int && Convert.ToInt32(read, CultureInfo.InvariantCulture) == number;

    // the number a program reads, of the type Microsoft Forms' member is of.
    private static object? TypedAs(string? type, object? result) => result switch
    {
        byte or short or int or float or double => type switch
        {
            "Single" => Convert.ToSingle(result, CultureInfo.InvariantCulture),
            "Integer" => Convert.ToInt16(result, CultureInfo.InvariantCulture),
            null or "Variant" => result is byte or short ? Convert.ToInt32(result, CultureInfo.InvariantCulture) : result,
            "Double" => Convert.ToDouble(result, CultureInfo.InvariantCulture),
            // a Long, a colour, or a constant of an enumeration.
            _ => Convert.ToInt32(result, CultureInfo.InvariantCulture),
        },
        _ => result,
    };

    private static bool Is(string name, string member) => string.Equals(name, member, StringComparison.OrdinalIgnoreCase);

    private static AutomationException Unknown(RDFormsObject handle, string member) => new(UnknownName, $"{handle} has no member named {member}.");
}
