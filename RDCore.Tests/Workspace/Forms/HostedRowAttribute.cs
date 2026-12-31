using System.Reflection;
using System.Runtime.CompilerServices;

namespace RDCore.Tests.Workspace.Forms;

/// <summary>
/// What hosts the UserForms of a row's program.
/// </summary>
public enum UserFormHost
{
    /// <summary>
    /// Nothing that has a window: no host, or a stand-in of the test's own.
    /// </summary>
    Windowless,

    /// <summary>
    /// Microsoft Forms 2.0, where it is installed.
    /// </summary>
    MicrosoftForms,

    /// <summary>
    /// RDForms, headless: on any platform.
    /// </summary>
    RDForms,
}

/// <summary>
/// What a UserForm does in MS-VBA that it does not do in RDForms, for the rows that show it.
/// </summary>
internal static class RDFormsDifferences
{
    public const string ActivateBeforeEnter = "MS-VBA enters the first control, then raises Activate. RDForms raises Activate first.";
    public const string CancelledSetFocus = "A SetFocus whose move a handler cancels fails with error -2147467259, \"Unspecified error.\", in MS-VBA, and with error 16389, \"Unspecified error\", in RDForms, which also raises Activate before the first control's Enter.";
    public const string NoFocusUnlessShown = "MS-VBA moves the focus among the controls of a form that is not shown, and raises their events. In RDForms, the SetFocus is error 5.";
    public const string ChangeElsewhere = "MS-VBA updates a control that the program changed while another had the focus, once the control is entered and exited, when no message was dispatched in between. RDForms does not count that change.";
    public const string ConnectedSink = "MS-VBA calls an object that ConnectToConnectionPoint connected to a control for the control's events. In RDForms the connection succeeds, and the object is not called.";
    public const string NameTwice = "MS-VBA adds a control under a name that another control of the form has. In RDForms, that is error 727.";
    public const string InsideSizeOfTheWindow = "MS-VBA reads InsideWidth and InsideHeight from the form's own state, which can differ from its window's client area. RDForms reads the client area.";
    public const string DesignersSizeInPixels = "MS-VBA rounds the size that a form's designer gives its window to a pixel. RDForms keeps the fraction.";
    public const string CenteredInTheWorkArea = "MS-VBA centers a form on the whole screen. RDForms centers it in the part of the screen that the taskbar leaves.";
    public const string CenteredOnce = "MS-VBA places a form by its StartUpPosition at the Show after a Hide. RDForms places it at its first Show only.";
    public const string WindowsDefaultPlace = "MS-VBA shows a form whose StartUpPosition is Windows Default at 0, 0, and reads that before Show. RDForms leaves the place to the window system, and reads the designer's before.";
    public const string SmallestWindow = "MS-VBA reads the size that the window has, which is never smaller than its title bar and frame. RDForms reads back a smaller size as it was written.";
}

/// <summary>
/// What the Microsoft Forms host does not do as MS-VBA does, for the rows that show it.
/// </summary>
internal static class MicrosoftFormsDifferences
{
    public const string ActivateInsideShow = "MS-VBA raises Activate at the next DoEvents after a modeless Show, and none for a form hidden before. The Microsoft Forms host raises it inside Show.";
}

/// <summary>
/// A row whose result is what MS-VBA was observed to do, run once on each host of a UserForm: the test's first argument is the <see cref="UserFormHost"/>, and
/// the row's own arguments follow. What the row expects is the same on both.
/// </summary>
/// <param name="row">The arguments of the test after its host.</param>
[AttributeUsage(AttributeTargets.Method, AllowMultiple = true)]
internal class HostedRowAttribute(params object?[] row) : Attribute, ITestDataSource
{
    /// <summary>
    /// What the row is about, said after the name of its host.
    /// </summary>
    public string? DisplayName { get; set; }

    /// <summary>
    /// Why RDForms does not do what MS-VBA does, which ignores the row there; <see langword="null"/> when it does.
    /// </summary>
    public string? DiffersInRDForms { get; set; }

    /// <summary>
    /// Why the Microsoft Forms host does not do what MS-VBA does, which ignores the row there; <see langword="null"/> when it does.
    /// </summary>
    public string? DiffersInMicrosoftForms { get; set; }

    /// <summary>
    /// The host the row runs on besides RDForms.
    /// </summary>
    protected virtual UserFormHost Other => UserFormHost.MicrosoftForms;

    public IEnumerable<object?[]> GetData(MethodInfo methodInfo)
    {
        yield return [RowOn(Other, methodInfo, DiffersInMicrosoftForms)];
        yield return [RowOn(UserFormHost.RDForms, methodInfo, DiffersInRDForms)];
    }

    private TestDataRow<Arguments> RowOn(UserFormHost host, MethodInfo method, string? ignored)
        => new(new Arguments([host, .. row])) { DisplayName = $"{method.Name} ({host}{(DisplayName is null ? string.Empty : $": {DisplayName}")})", IgnoreMessage = ignored };

    public string? GetDisplayName(MethodInfo methodInfo, object?[]? data) => null;

    // a test row's value is one argument, unless it is a tuple, whose items are the arguments.
    private sealed class Arguments(object?[] arguments) : ITuple
    {
        public int Length => arguments.Length;

        public object? this[int index] => arguments[index];
    }
}

/// <summary>
/// A <see cref="HostedRowAttribute"/> of a test that needs no window: its other host is the test's own, on any platform.
/// </summary>
/// <param name="row">The arguments of the test after its host.</param>
internal sealed class WindowlessRowAttribute(params object?[] row) : HostedRowAttribute(row)
{
    protected override UserFormHost Other => UserFormHost.Windowless;
}
