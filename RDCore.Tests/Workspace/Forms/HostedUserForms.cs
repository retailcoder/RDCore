using Avalonia;
using Avalonia.Controls;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Threading;
using RDCore.External;
using RDCore.External.Automation;
using RDCore.External.Client;
using RDCore.External.Forms;
using RDCore.External.Forms.RDForms;
using RDCore.External.Native;
using RDCore.Forms.Model;
using RDCore.Tests.External;
using System.Collections.Concurrent;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;

namespace RDCore.Tests.Workspace.Forms;

/// <summary>
/// The world of a program whose UserForms a <see cref="UserFormHost"/> hosts, and the person in front of its forms: who closes one, or clicks it.
/// </summary>
internal abstract class HostedUserForms : IDisposable
{
    /// <summary>
    /// The program's servers and forms.
    /// </summary>
    public abstract ExternalWorld World { get; }

    /// <summary>
    /// The width and height of the screen, in pixels.
    /// </summary>
    public abstract (int Width, int Height) Screen { get; }

    /// <summary>
    /// Clicks the close button of the form captioned <paramref name="caption"/>, once it is shown.
    /// </summary>
    /// <param name="caption">The caption of the form.</param>
    /// <param name="times">How many clicks, which the form takes one after another.</param>
    public abstract Task ClickCloseButtonAsync(string caption, int times = 1);

    /// <summary>
    /// Clicks the form captioned <paramref name="caption"/> away from its controls, once it is shown.
    /// </summary>
    /// <param name="caption">The caption of the form.</param>
    public abstract Task ClickAsync(string caption);

    /// <summary>
    /// Whether there is a window captioned <paramref name="caption"/>.
    /// </summary>
    /// <param name="caption">The caption of the form.</param>
    public abstract bool HasWindow(string caption);

    public abstract void Dispose();

    /// <summary>
    /// The world of a host, in the test's process or across the external host's pipe: Microsoft Forms' external host is a process of its own, and RDForms' is
    /// one in the test's process. Inconclusive for Microsoft Forms on a machine without it.
    /// </summary>
    /// <param name="host">What hosts the forms.</param>
    /// <param name="external">Whether the forms are across the external host's pipe.</param>
    public static HostedUserForms On(UserFormHost host, bool external = false)
    {
        if (host == UserFormHost.RDForms)
        {
            return new InRDForms(external);
        }

        FormHostingTests.RequireMicrosoftForms();
        return OperatingSystem.IsWindows() ? new InMicrosoftForms(external) : throw new PlatformNotSupportedException();
    }

    /// <summary>
    /// The servers and the forms of an external host that hosts UserForms in RDForms, headless, and has no automation server.
    /// </summary>
    public static (IAutomationServer Automation, IFormHost Forms) RDFormsServers() => RDFormsHosting.Compose(
        UnavailableAutomationServer.Instance, UnavailableFormHost.Instance, new FormsOptions { MSForms = MicrosoftFormsHost.RDForms, Headless = true });

    /// <summary>
    /// A line of a form's code that makes the form's window, which its host is otherwise asked for once the program uses it.
    /// </summary>
    public const string MakeWindow = "    If Me.Width < 0 Then Debug.Print \"no window\"";

    /// <summary>
    /// The <c>UserForm_Initialize</c> of a form that makes its window as it is loaded.
    /// </summary>
    public static string[] MakesItsWindow { get; } = ["Private Sub UserForm_Initialize()", MakeWindow, "End Sub"];

    [SupportedOSPlatform("windows")]
    private sealed class InMicrosoftForms : HostedUserForms
    {
        private const string WindowClass = "RDCore.UserForm";
        private const uint WM_CLOSE = 0x0010;
        private const uint WM_LBUTTONDOWN = 0x0201;
        private const uint WM_LBUTTONUP = 0x0202;

        private readonly IDisposable _host;

        public InMicrosoftForms(bool external)
        {
            if (external)
            {
                var host = ExternalHosts.New();
                (World, _host) = (ExternalHosts.WorldOf(host), host);
            }
            else
            {
                (World, _host) = FormHostingTests.InProcess();
            }
        }

        public override ExternalWorld World { get; }

        public override (int Width, int Height) Screen => (GetSystemMetrics(0), GetSystemMetrics(1));

        public override async Task ClickCloseButtonAsync(string caption, int times)
        {
            var window = await WindowOfAsync(caption);
            for (var click = 0; click < times; click++)
            {
                Assert.IsTrue(PostMessage(window, WM_CLOSE, IntPtr.Zero, IntPtr.Zero));
            }
        }

        public override async Task ClickAsync(string caption)
        {
            // the form's own window is the only child of the host's: a click on it, away from its controls, is the form's.
            var form = FindWindowEx(await WindowOfAsync(caption), IntPtr.Zero, null, null);
            Assert.AreNotEqual(IntPtr.Zero, form);
            Assert.IsTrue(GetClientRect(form, out var client));
            var at = (IntPtr)(((client.Bottom - 4) << 16) | ((client.Right - 4) & 0xFFFF));
            Assert.IsTrue(PostMessage(form, WM_LBUTTONDOWN, (IntPtr)1, at));
            Assert.IsTrue(PostMessage(form, WM_LBUTTONUP, IntPtr.Zero, at));
        }

        public override bool HasWindow(string caption) => FindWindow(WindowClass, caption) != IntPtr.Zero;

        public override void Dispose() => _host.Dispose();

        // the host's window of the form, once Windows says it is shown: the cap only keeps a form that is never shown from hanging the run.
        private static Task<IntPtr> WindowOfAsync(string caption) => WindowShown.WaitAsync(WindowClass, caption).WaitAsync(FormHostingTests.SafetyCap);

        [DllImport("user32.dll")]
        private static extern int GetSystemMetrics(int index);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr FindWindow(string className, string title);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool PostMessage(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string? className, string? title);

        [StructLayout(LayoutKind.Sequential)]
        private struct Rect
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetClientRect(IntPtr window, out Rect rectangle);
    }

    private sealed class InRDForms : HostedUserForms
    {
        private readonly Watched _forms;
        private readonly IDisposable? _host;

        public InRDForms(bool external)
        {
            var (automation, forms) = RDFormsServers();
            _forms = new Watched(forms);
            if (external)
            {
                var host = ExternalHosts.InThisProcess(automation, _forms);
                var servers = new RemoteAutomationServer(host);
                (World, _host) = (new ExternalWorld(servers, UnavailableNativeLibraryHost.Instance) { Forms = servers, Host = host }, host);
            }
            else
            {
                World = new ExternalWorld(automation, UnavailableNativeLibraryHost.Instance) { Forms = _forms };
            }
        }

        public override ExternalWorld World { get; }

        public override (int Width, int Height) Screen
        {
            get
            {
                var size = _forms.GetScreenSize(unattended: false);
                return ((int)size.Width, (int)size.Height);
            }
        }

        // what the window's close button does: it hands the close to the host, which asks the program.
        public override Task ClickCloseButtonAsync(string caption, int times)
            => ActAsync(caption, Enumerable.Repeat<Action<RDFormsForm>>(form => form.Window.UnloadRequestHandler!(0), times));

        public override Task ClickAsync(string caption) => ActAsync(caption,
        [
            form =>
            {
                var at = new Point(form.Window.ClientSize.Width - 4, form.Window.ClientSize.Height - 4);
                form.Window.MouseDown(at, MouseButton.Left);
                form.Window.MouseUp(at, MouseButton.Left);
            },
        ]);

        public override bool HasWindow(string caption) => RDFormsUI.Dispatcher.Invoke(() => _forms.Created.Any(form => IsOpen(form, caption)));

        public override void Dispose() => _host?.Dispose();

        private static bool IsOpen(RDFormsForm form, string caption) => !form.IsDestroyed && form.Model.Root.Get(Properties.Caption) == caption;

        // each act is a message of the windows', as a person's is: it waits while the program runs, and comes once the form waits for its user.
        private async Task ActAsync(string caption, IEnumerable<Action<RDFormsForm>> acts)
        {
            var form = await _forms.Shown.WaitAsync(FormHostingTests.SafetyCap);
            foreach (var act in acts)
            {
                Post(form, act);
            }

            void Post(RDFormsForm on, Action<RDFormsForm> act) => RDFormsUI.Dispatcher.Post(() =>
            {
                if (on.Window.IsVisible)
                {
                    Assert.IsTrue(IsOpen(on, caption), "the form shown is the one the person acts on");
                    act(on);
                }
                else if (!on.IsDestroyed)
                {
                    Post(on, act);
                }
            }, DispatcherPriority.Background);
        }
    }

    // the forms of a host, which say which ones it made and when the first is shown.
    private sealed class Watched(IFormHost forms) : IFormHost
    {
        private readonly TaskCompletionSource<RDFormsForm> _shown = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly ConcurrentQueue<RDFormsForm> _created = new();

        public IEnumerable<RDFormsForm> Created => _created;

        public Task<RDFormsForm> Shown => _shown.Task;

        public bool IsAvailable => forms.IsAvailable;

        public bool HostsVisualBasic6Forms => forms.HostsVisualBasic6Forms;

        public bool KeepSystemTheme
        {
            get => forms.KeepSystemTheme;
            set => forms.KeepSystemTheme = value;
        }

        public string ApplicationName
        {
            get => forms.ApplicationName;
            set => forms.ApplicationName = value;
        }

        public ScreenSize GetScreenSize(bool unattended) => forms.GetScreenSize(unattended);

        public object Create(RDCore.External.Forms.FormDefinition form)
        {
            var created = forms.Create(form);
            var hosted = RDFormsAutomationServer.HandleOf(created).Form;
            RDFormsUI.Run(hosted.Program, () => Frame(hosted));
            _created.Enqueue(hosted);
            return created;
        }

        // gives a headless window, which has no frame, the one Windows gives a UserForm at 96 DPI, where the rows were measured: 16 pixels wide, 39 high.
        private static void Frame(RDFormsForm form)
        {
            var window = form.Window;
            var frameSize = typeof(TopLevel).GetProperty(nameof(TopLevel.FrameSize))!;
            void Keep() => frameSize.SetValue(window, new Size(window.ClientSize.Width + 16, window.ClientSize.Height + 39));
            window.PropertyChanged += (_, change) =>
            {
                if (change.Property == TopLevel.FrameSizeProperty || change.Property == TopLevel.ClientSizeProperty)
                {
                    Keep();
                }
            };
            Keep();

            // a Manual form's window is placed as it is made, by its client area.
            if (form.Model.Root.Get(Properties.StartUpPosition) == StartUpPosition.Manual)
            {
                window.SetExtent(Properties.Left, window.ExtentOf(Properties.Left, form.Unit) - 8, form.Unit);
                window.SetExtent(Properties.Top, window.ExtentOf(Properties.Top, form.Unit) - 31, form.Unit);
            }
        }

        public void Show(object form, bool modal, object? owner = null)
        {
            _ = _shown.TrySetResult(RDFormsAutomationServer.HandleOf(form).Form);
            forms.Show(form, modal, owner);
        }

        public void Hide(object form) => forms.Hide(form);

        public bool IsShown(object form) => forms.IsShown(form);

        public string GetCaption(object form) => forms.GetCaption(form);

        public void SetCaption(object form, string caption) => forms.SetCaption(form, caption);

        public FormBounds GetBounds(object form) => forms.GetBounds(form);

        public void SetBounds(object form, FormBounds bounds) => forms.SetBounds(form, bounds);

        public void SetStartUpPosition(object form, FormStartUpPosition position) => forms.SetStartUpPosition(form, position);

        public void Leave(object form) => forms.Leave(form);

        public void Destroy(object form) => forms.Destroy(form);

        public void Hold(bool running) => forms.Hold(running);

        public void DoEvents() => forms.DoEvents();
    }
}
