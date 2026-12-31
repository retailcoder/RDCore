using Avalonia.Controls;
using RDCore.External.Automation;
using RDCore.Forms.Import.MSForms;
using RDCore.Forms.Model;
using RDCore.SDK.Forms;
using RDCore.SDK.Workspace.Forms;
using System.Globalization;
using System.Text;

namespace RDCore.External.Forms.RDForms;

// a UserForm in an RDForms window: its model, read in place from its designer's state, and its window's place and size, which its program has in points.
internal static class RDFormsUserForm
{
    private const int ClassNotRegistered = unchecked((int)0x80040154);
    private const int Failed = unchecked((int)0x80004005);
    private const double TwipsPerPoint = 20;

    private static readonly PropertyDefinition<double>[] Sides = [Properties.Left, Properties.Top, Properties.Width, Properties.Height];

    // the form's root, with its controls.
    public static ComponentInstance Read(FormDefinition form)
    {
        // a form with no designer's state has no control.
        var block = DesignerBlockOf(form);
        var root = (form.State.IsEmpty ? MSFormsFormReader.Read(block) : MSFormsFormReader.Read(block, DesignOf(form))).Form?.Root
            ?? throw new AutomationException(Failed, $"{form.Name}: its designer cannot be read.");
        RequireHostable(form.Name, root);

        // a UserForm's window has a title bar and a close button alone.
        return root.Set(Properties.MaxButton, false).Set(Properties.MinButton, false);
    }

    // a form whose behaviour RDForms would change without a word does not load.
    internal static void RequireHostable(string form, ComponentInstance root)
    {
        foreach (var container in root.Descendants().Prepend(root))
        {
            if (container.UnmodelledContents is [var unmodelled, ..])
            {
                throw new AutomationException(ClassNotRegistered, Message(ExternalMessages.UserFormActiveXControl, form, unmodelled.Name));
            }

            // the option buttons of a container are one group in RDForms: several names in one container, or a name on some of them only, are several groups.
            if (container.Contents.Where(control => ReferenceEquals(control.Class, ComponentClasses.OptionButton))
                .Select(GroupNameOf).Distinct(StringComparer.OrdinalIgnoreCase).Skip(1).Any())
            {
                throw new AutomationException(ClassNotRegistered, Message(ExternalMessages.UserFormGroupNames, form, container.Name));
            }
        }
    }

    private static MSFormsDesign DesignOf(FormDefinition form)
    {
        try
        {
            return MSFormsReader.Read(form.State.Span);
        }
        catch (MSFormsFormatException exception)
        {
            throw new AutomationException(Failed, Message(ExternalMessages.FormStateUnreadable, form.Name, exception.Message));
        }
    }

    private static string GroupNameOf(ComponentInstance button)
        => button.UnmodelledProperties.FirstOrDefault(property => property.Name.Equals("GroupName", StringComparison.OrdinalIgnoreCase))?.Text ?? string.Empty;

    private static string Message(string format, params object[] arguments) => string.Format(CultureInfo.CurrentCulture, format, arguments);

    // the form's block of its designer's file, which the reader takes the caption, the client rectangle (in twips) and the start-up position from.
    private static string DesignerBlockOf(FormDefinition form)
    {
        var block = new StringBuilder("VERSION 5.00\r\n").Append(CultureInfo.InvariantCulture, $"Begin {{{FormDesigner.MSFormsClassId}}} {form.Name}\r\n");
        block.Append(CultureInfo.InvariantCulture, $"   Caption = \"{(form.Caption ?? form.Name).Replace("\"", "\"\"", StringComparison.Ordinal)}\"\r\n");
        foreach (var (name, points) in new[]
        {
            ("ClientLeft", form.ClientLeft), ("ClientTop", form.ClientTop), ("ClientWidth", form.ClientWidth), ("ClientHeight", form.ClientHeight),
        })
        {
            if (points is { } length)
            {
                block.Append(CultureInfo.InvariantCulture, $"   {name} = {Math.Round(length * TwipsPerPoint)}\r\n");
            }
        }

        return block.Append(CultureInfo.InvariantCulture, $"   StartUpPosition = {(int)form.StartUpPosition}\r\nEnd\r\n").ToString();
    }

    public static FormBounds BoundsOf(RDFormsForm form)
    {
        var sides = Array.ConvertAll(Sides, side => LengthUnits.PixelsToPoints(form.Window.ExtentOf(side, form.Unit)));
        return new(sides[0], sides[1], sides[2], sides[3]);
    }

    // one Resize for a new size, once all four sides are as given.
    public static void SetBounds(RDFormsForm form, FormBounds bounds)
    {
        var root = form.Model.Root;
        var (width, height) = (root.Get(Properties.Width), root.Get(Properties.Height));
        var given = new[] { bounds.Left, bounds.Top, bounds.Width, bounds.Height };
        try
        {
            _ = form.Window.Invoke(root, Methods.Move,
                Array.ConvertAll(given, side => (FormValue?)FormValue.FromSingle((float)LengthUnits.PointsToPixels(side))), form.Unit);
        }
        catch (FormErrorException exception)
        {
            throw RDFormsAutomationServer.FormFailure(exception.Error);
        }

        if (width != root.Get(Properties.Width) || height != root.Get(Properties.Height))
        {
            form.RaiseTo(root, FormWindowEvents.Resize, []);
        }
    }

    public static void SetStartUpPosition(RDFormsForm form, FormStartUpPosition position)
    {
        form.Model.Root.Set(Properties.StartUpPosition, (StartUpPosition)(int)position);
        form.Window.WindowStartupLocation = position switch
        {
            FormStartUpPosition.CenterOwner => WindowStartupLocation.CenterOwner,
            FormStartUpPosition.CenterScreen => WindowStartupLocation.CenterScreen,
            _ => WindowStartupLocation.Manual,
        };
    }
}
