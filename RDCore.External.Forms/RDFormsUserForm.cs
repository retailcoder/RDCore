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

    // sets the sides that are given another value than they read, in points, and leaves the others as they are: a side of the designer's that isn't a whole number
    // of pixels is not rounded by it. A negative width or height is ignored, and a side that no pixel coordinate holds is an overflow (rows of FormSizeTests).
    // One Resize for a new size in pixels, once the sides are as given.
    public static void SetBounds(RDFormsForm form, FormBounds bounds)
    {
        double[] given = [bounds.Left, bounds.Top, bounds.Width, bounds.Height];
        if (given.Any(side => !(Math.Abs(LengthUnits.PointsToPixels(side)) <= int.MaxValue)))
        {
            throw RDFormsAutomationServer.FormFailure(FormError.Overflow);
        }

        var now = BoundsOf(form);
        double[] read = [now.Left, now.Top, now.Width, now.Height];
        var before = SizeOf(form);
        try
        {
            for (var index = 0; index < Sides.Length; index++)
            {
                // what a program reads of a side, and can give back, is a Single.
                if ((float)given[index] != (float)read[index] && !(given[index] < 0 && IsSize(Sides[index])))
                {
                    form.Window.SetExtent(Sides[index], LengthUnits.PointsToPixels(given[index]), form.Unit);
                }
            }
        }
        catch (FormErrorException exception)
        {
            throw RDFormsAutomationServer.FormFailure(exception.Error);
        }

        if (before != SizeOf(form))
        {
            form.RaiseTo(form.Model.Root, FormWindowEvents.Resize, []);
        }
    }

    private static bool IsSize(PropertyDefinition<double> side) => ReferenceEquals(side, Properties.Width) || ReferenceEquals(side, Properties.Height);

    // the window's size in whole pixels, as it is shown.
    private static (double Width, double Height) SizeOf(RDFormsForm form)
        => (Pixels(form, Properties.Width), Pixels(form, Properties.Height));

    private static double Pixels(RDFormsForm form, PropertyDefinition<double> side)
        => Math.Round(form.Window.ExtentOf(side, form.Unit), MidpointRounding.AwayFromZero);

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
