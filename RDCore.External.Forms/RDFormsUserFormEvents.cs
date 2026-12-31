using RDCore.External.Automation;
using RDCore.Forms.Model;
using RDCore.Forms.Porting;
using RDCore.SDK.Runtime.Libraries;
using RDCore.SDK.Workspace.Forms;
using System.Globalization;

namespace RDCore.External.Forms.RDForms;

// the value a UserForm's event passes its handlers in an object, whose Value they read and set: Cancel, KeyAscii, KeyCode.
internal sealed class RDFormsReturnValue(string className, object? value)
{
    public string ClassName { get; } = className;

    public object? Value { get; private set; } = value;

    // read and written on any thread: the event's handlers have it while the event waits for them.
    public object? Invoke(string member, AutomationInvocation invocation, object?[] arguments, CultureInfo culture)
    {
        if (!RDFormsAutomationServer.IsDefaultMember(member) && !string.Equals(member, nameof(Value), StringComparison.OrdinalIgnoreCase))
        {
            throw new AutomationException(unchecked((int)0x80020006), $"{ClassName} has no member named {member}.");
        }

        if (invocation is AutomationInvocation.Let or AutomationInvocation.Set)
        {
            Value = RDFormsValues.LetCoerced(arguments[^1], Value!.GetType(), culture);
            return null;
        }

        return Value;
    }
}

// the events of a UserForm and its controls, as Microsoft Forms raises them, from the ones RDForms raises: the port map's rows say which event an RDForms event
// stands for, when, and in which order, and a name that both have is the same event. An event its library does not declare for the class is not raised.
internal sealed class RDFormsUserFormEvents(RDFormsForm form)
{
    private const int NotImplemented = unchecked((int)0x80004001);
    private const string BeforeUpdate = "BeforeUpdate";
    private const string AfterUpdate = "AfterUpdate";
    private const string Exit = "Exit";
    private const string ReturnPrefix = "Return";

    // the events of a control that is updated and left, which are raised together, in their own order.
    private static readonly string[] OfLeaving = [BeforeUpdate, AfterUpdate, Exit];

    // the events of the window that the VBA form object raises; Resize is its host's to raise (RDFormsUserForm.SetBounds).
    private static readonly EventDefinition[] OfWindow = [Events.Activate, Events.Deactivate];

    // the events RDForms' stand for, by class: each row of the port map that is the class's own, or the extender's where the class has none.
    private static readonly ILookup<(string Class, string Event), EventPort> Ported = FormsPortMap.MSForms.Types
        .Where(type => type.Kind == TypePortKind.Class).Select(type => type.LegacyName).Distinct(StringComparer.Ordinal)
        .SelectMany(name => FormsPortMap.MSForms.Events
            .Where(port => !OfLeaving.Contains(port.LegacyName) && ReferenceEquals(FormsPortMap.MSForms.EventOf(name, port.LegacyName), port))
            .OrderBy(port => port.LegacyOrder)
            .Select(port => (Class: name, Port: port)))
        .ToLookup(row => (row.Class, row.Port.RDFormsName), row => row.Port);

    // the controls whose Enter was raised and whose Exit was not since: their form taking the activation again enters none.
    private readonly HashSet<ComponentInstance> _entered = new(ReferenceEqualityComparer.Instance);

    // the controls whose changed value is not updated yet.
    private readonly HashSet<ComponentInstance> _pending = new(ReferenceEqualityComparer.Instance);

    // the events that ask whether a control can be updated or left, and wait for the answer: the event of a control that asks already is not asked again, by a
    // handler of it that unloads the form or moves the focus.
    private readonly HashSet<(ComponentInstance Source, string Name)> _asking = [];

    // the calls of the program's on the form's objects that are being made, which cause the events raised meanwhile; none inside a handler of one.
    private int _calls;

    public T InCall<T>(Func<T> call)
    {
        _calls++;
        try
        {
            return call();
        }
        finally
        {
            _calls--;
        }
    }

    public void Raise(ComponentInstance source, EventDefinition definition, FormValue[] arguments)
    {
        if (ReferenceEquals(source, form.Model.Root) && OfWindow.Contains(definition))
        {
            RaiseNamed(source, definition.Name, []);
            return;
        }

        if (form.HandleOf(source).LegacyClass?.LegacyName is not { } className)
        {
            return;
        }

        if (ReferenceEquals(definition, Events.Validate))
        {
            arguments[0] = FormValue.FromBoolean(!Left(source, className));
            return;
        }

        if (ReferenceEquals(definition, Events.GotFocus) && !Enters(source))
        {
            return;
        }

        var updatesAtOnce = UpdatesAtOnce(className);
        var byUser = _calls == 0;
        if (ReferenceEquals(definition, Events.Changed) && (updatesAtOnce ? byUser : _entered.Contains(source)))
        {
            _ = _pending.Add(source);
        }

        foreach (var (name, inPoints) in EventsOf(source, className, definition))
        {
            RaiseOne(source, className, name, inPoints, arguments);
        }

        // a list's is after its Click, which its selection raises.
        var last = Ported.Contains((className, Events.SelectionChanged.Name)) ? Events.SelectionChanged : Events.Changed;
        if (updatesAtOnce && byUser && ReferenceEquals(definition, last))
        {
            _ = Update(source, className);
        }
    }

    // the focus leaves the form for good: the control that has it is updated, which is asked once more when it is cancelled, and is left, with the Frames it is in.
    // A cancel changes nothing.
    public void Leave()
    {
        if (form.Window.ActiveControl is not { } active || form.HandleOf(active).LegacyClass?.LegacyName is not { } className)
        {
            return;
        }

        _ = Update(active, className) || Update(active, className);
        for (var left = active; left is { Container: not null }; left = left.Container)
        {
            if (_entered.Remove(left) && form.HandleOf(left).LegacyClass?.LegacyName is { } leftClass)
            {
                _ = IsCancelled(left, leftClass, Exit);
            }
        }
    }

    // a check box's value, an option button's and a list's is updated as its user changes it; a text's as the focus leaves it.
    private static bool UpdatesAtOnce(string className)
        => FormsPortMap.MSForms.EventOf(className, AfterUpdate) is { } port && port.RDFormsName == Events.Changed.Name;

    // the focus is about to leave a control: whether it can.
    private bool Left(ComponentInstance source, string className)
    {
        if (!Update(source, className) || IsCancelled(source, className, Exit))
        {
            return false;
        }

        _ = _entered.Remove(source);
        return true;
    }

    // BeforeUpdate and AfterUpdate, for a changed value that is not updated yet: false when BeforeUpdate is cancelled, which leaves the update pending.
    private bool Update(ComponentInstance source, string className)
    {
        if (!_pending.Contains(source))
        {
            return true;
        }

        if (IsCancelled(source, className, BeforeUpdate))
        {
            return false;
        }

        _ = _pending.Remove(source);
        RaiseOne(source, className, AfterUpdate, inPoints: false, []);
        return true;
    }

    // whether the handlers refuse it. While they are being asked, it is not granted.
    private bool IsCancelled(ComponentInstance source, string className, string name)
    {
        if (!_asking.Add((source, name)))
        {
            return true;
        }

        try
        {
            FormValue[] cancel = [FormValue.FromBoolean(false)];
            RaiseOne(source, className, name, inPoints: false, cancel);
            return cancel[0].AsBoolean();
        }
        finally
        {
            _ = _asking.Remove((source, name));
        }
    }

    // a control was removed from the form.
    public void Forget(ComponentInstance removed)
    {
        _ = _entered.Remove(removed);
        _ = _pending.Remove(removed);
    }

    // whether the focus enters the control, rather than comes back to it as its form is activated again.
    private bool Enters(ComponentInstance source)
    {
        // a control that was hidden or disabled lost the focus with no Exit.
        if (!source.Class.IsContainer)
        {
            var holders = new HashSet<ComponentInstance>(ReferenceEqualityComparer.Instance);
            for (var holder = source; holder is not null; holder = holder.Container)
            {
                _ = holders.Add(holder);
            }

            _entered.IntersectWith(holders);
        }

        if (!_entered.Add(source))
        {
            return false;
        }

        _ = _pending.Remove(source);
        return true;
    }

    // the events an RDForms event stands for, in Microsoft Forms' order, and whether each has its coordinates in points.
    private IEnumerable<(string Name, bool InPoints)> EventsOf(ComponentInstance source, string className, EventDefinition definition)
    {
        if (Ported.Contains((className, definition.Name)))
        {
            return [.. Ported[(className, definition.Name)].Where(port => port.When switch
                {
                    EventCondition.ValueIsTrue => source.GetBoxed(Properties.OptionButtonValue) is true,
                    EventCondition.ItemSelected => SelectedIndexOf(source) >= 0,
                    EventCondition.NoItemSelected => SelectedIndexOf(source) < 0,
                    _ => true,
                } && !port.NeverRaisedWhen.Holds(source)).Select(port => (port.LegacyName, port.CoordinatesInLegacyUnit))];
        }

        // a name both have, unless a row says that Microsoft Forms' is another event of RDForms'.
        return FormsPortMap.MSForms.EventOf(className, definition.Name) is null
            && Declared(source, className, definition.Name) is not null
                ? [(definition.Name, false)]
                : [];
    }

    private EventDescription? Declared(ComponentInstance source, string className, string name)
        => RDFormsMicrosoftForms.EventOf(className, name, isForm: ReferenceEquals(source, form.Model.Root));

    private int SelectedIndexOf(ComponentInstance source)
        => Convert.ToInt32(RDFormsValues.ToNeutral(form.Window.Invoke(source, Methods.SelectedIndex, [], form.Unit), form, source), CultureInfo.InvariantCulture);

    // raises one event with the arguments its library declares, and gives back what the handlers left in the objects it was raised with. No handler can be
    // written for an event the class does not declare. One declared with other parameters than RDForms gives is refused by its name: its handlers would
    // never run, and nothing would say so.
    private void RaiseOne(ComponentInstance source, string className, string name, bool inPoints, FormValue[] arguments)
    {
        if (Declared(source, className, name) is not { } declared)
        {
            return;
        }

        if (declared.Parameters.Length != arguments.Length)
        {
            throw new AutomationException(NotImplemented,
                $"{source}: {className}.{name} is declared with {declared.Parameters.Length} parameter(s), and RDForms raises it with {arguments.Length}.");
        }

        var raised = new object?[arguments.Length];
        for (var index = 0; index < raised.Length; index++)
        {
            var parameter = declared.Parameters[index];
            var value = RDFormsValues.ToNeutral(arguments[index], form, source);
            raised[index] = parameter.Type.StartsWith(ReturnPrefix, StringComparison.Ordinal) ? new RDFormsReturnValue(parameter.Type, value)
                : inPoints && parameter.Name is "X" or "Y" ? (float)LengthUnits.PixelsToPoints(Convert.ToDouble(value, CultureInfo.InvariantCulture))
                : parameter.Type == "Long" ? Convert.ToInt32(value, CultureInfo.InvariantCulture)
                : value;
        }

        RaiseNamed(source, name, raised);
        for (var index = 0; index < raised.Length; index++)
        {
            if (raised[index] is RDFormsReturnValue returned)
            {
                arguments[index] = RDFormsValues.FromNeutral(returned.Value, arguments[index]);
            }
        }
    }

    // a handler's own calls are the program's, and what the form's user does while it waits is not.
    private void RaiseNamed(ComponentInstance source, string name, object?[] arguments)
    {
        var calls = _calls;
        _calls = 0;
        try
        {
            form.RaiseTo(source, name, arguments);
        }
        finally
        {
            _calls = calls;
        }
    }
}
