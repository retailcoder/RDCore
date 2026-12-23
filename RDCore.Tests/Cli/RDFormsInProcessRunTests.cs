using RDCore.Tests.Client;
using System.Diagnostics;
using System.Globalization;

namespace RDCore.Tests.Cli;

/// <summary>
/// <c>rdc run</c> shows a program's Visual Basic 6.0 and RDForms forms in the process that runs it, which starts no second process for them; a program with no
/// form loads nothing of RDForms. The windows are a process's once, so each program runs in an <c>rdc</c> of its own, where they need no display.
/// </summary>
[TestClass]
[TestCategory(TestCategories.Slow)]
[TestCategory("External host")]
public sealed class RDFormsInProcessRunTests
{
    // a cap on a hang, not a budget: each wait is on the process itself, which a loaded machine starts and stops as late as it does.
    private static readonly TimeSpan Bound = TimeSpan.FromMinutes(5);

    // the C library, and the function of it that says which process called it. It is not a library the policy trusts, so the external host calls it.
    private static string ProcessId => string.Join(' ',
        "Private Declare PtrSafe Function ProcessId Lib",
        OperatingSystem.IsWindows() ? "\"ucrtbase\" Alias \"_getpid\""
            : OperatingSystem.IsMacOS() ? "\"libc.dylib\" Alias \"getpid\"" : "\"libc.so.6\" Alias \"getpid\"",
        "() As Long");

    // a form whose Resize, raised as it is shown, does what a row says and hides it: a modal one's Show is then over.
    private static string Form(string[] declarations, string shown) => string.Join("\r\n", [
        "VERSION 5.00",
        "Begin VB.Form Form1 ",
        "   Caption         =   \"Form1\"",
        "   ClientHeight    =   3195",
        "   Begin VB.TextBox Text1 ",
        "      TabIndex        =   0",
        "      Text            =   \"Text1\"",
        "   End",
        "End",
        "Attribute VB_Name = \"Form1\"",
        "Attribute VB_GlobalNameSpace = False",
        "Attribute VB_Creatable = False",
        "Attribute VB_PredeclaredId = True",
        "Attribute VB_Exposed = False",
        "Option Explicit",
        .. declarations,
        "Private Sub Form_Resize()",
        $"    {shown}",
        "    Me.Hide",
        "End Sub",
        string.Empty]);

    // runs Main, of the given lines, in a project that references the libraries of Visual Basic 6.0 forms, with the form when there is one: the process of rdc,
    // and what it printed before its last line, "end".
    private static async Task<(int Process, string[] Printed)> RunAsync(RecordedProcesses processes, string? form, params string[] main)
    {
        var workspace = Directory.CreateTempSubdirectory("rdcore-forms-run-");
        try
        {
            if (form is not null)
            {
                File.WriteAllText(Path.Combine(workspace.FullName, "Form1.frm"), form);
            }

            File.WriteAllText(Path.Combine(workspace.FullName, "Program.bas"), string.Join("\r\n", [
                "Attribute VB_Name = \"Program\"",
                "Option Explicit",
                "Public Sub Main()",
                .. main.Select(line => $"    {line}"),
                "    Debug.Print \"end\"",
                "End Sub",
                string.Empty]));
            var modules = form is null ? "{ \"RelativeUri\": \"Program.bas\" }" : "{ \"RelativeUri\": \"Program.bas\" }, { \"RelativeUri\": \"Form1.frm\" }";
            File.WriteAllText(Path.Combine(workspace.FullName, ".rdproj"), $$"""
                { "Version": "0.1.0", "ProjectInfo": { "Name": "Probe", "Modules": [ {{modules}} ], "References": [ { "Name": "VB" }, { "Name": "VBRUN" } ] } }
                """);

            var start = new ProcessStartInfo(TestPlatformRoot.Rdc)
            {
                ArgumentList = { "run", workspace.FullName },
                WorkingDirectory = workspace.FullName,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true,
            };

            // the forms are shown where no window is on the desktop.
            start.Environment["Configuration__Forms__Headless"] = "true";
            processes.Record(start);

            using var rdc = Process.Start(start)!;
            try
            {
                var output = rdc.StandardOutput.ReadToEndAsync();
                var errors = rdc.StandardError.ReadToEndAsync();
                await rdc.WaitForExitAsync().WaitAsync(Bound);
                var printed = (await output.WaitAsync(Bound)).Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);

                var context = $"{string.Join("\n", printed)}\n{await errors.WaitAsync(Bound)}";
                Assert.AreEqual(0, rdc.ExitCode, context);
                CollectionAssert.Contains(printed, "end", context);
                return (rdc.Id, [.. printed.TakeWhile(line => line != "end")]);
            }
            finally
            {
                if (!rdc.HasExited)
                {
                    rdc.Kill(entireProcessTree: true);
                }
            }
        }
        finally
        {
            try
            {
                workspace.Delete(recursive: true);
            }
            catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
            {
                // the folder is a temporary one.
            }
        }
    }

    [TestMethod]
    public async Task AFormShown_IsInTheProgramsProcess_WhichStartsNoOther()
    {
        using var processes = new RecordedProcesses();

        var (rdc, printed) = await RunAsync(processes, Form([], "Debug.Print \"shown\""),
            "Form1.Show vbModal", "Debug.Print Form1.Text1.Text", "Unload Form1");

        CollectionAssert.AreEqual(new[] { "shown", "Text1" }, printed);
        CollectionAssert.AreEqual(new[] { rdc }, processes.Ids);
        CollectionAssert.Contains(processes.LoadedBy(rdc), "RDCore.External.Forms");
    }

    // what is not the form's still goes to the external host, which a handler on the windows' thread waits for.
    [TestMethod]
    public async Task ADeclareOfAFormsHandler_RunsInTheExternalHost_AndTheFormInTheProgramsProcess()
    {
        using var processes = new RecordedProcesses();

        var (rdc, printed) = await RunAsync(processes, Form([ProcessId], "Debug.Print ProcessId()"),
            "Form1.Show vbModal", "Debug.Print Form1.Text1.Text", "Unload Form1");

        var other = processes.Ids.Single(id => id != rdc);
        CollectionAssert.AreEqual(new[] { other.ToString(CultureInfo.InvariantCulture), "Text1" }, printed);
        CollectionAssert.Contains(processes.LoadedBy(rdc), "RDCore.External.Forms");
    }

    [TestMethod]
    public async Task AProgramWithNoForm_LoadsNothingOfRDForms()
    {
        using var processes = new RecordedProcesses();

        var (rdc, printed) = await RunAsync(processes, form: null, "Debug.Print \"ran\"");

        CollectionAssert.AreEqual(new[] { "ran" }, printed);
        var loaded = processes.LoadedBy(rdc);
        // the runtime is there, so the record is of the run.
        CollectionAssert.Contains(loaded, "RDCore.Runtime");
        Assert.IsEmpty(loaded.Where(name => name == "RDCore.External.Forms" || name.Contains("Avalonia", StringComparison.Ordinal)));
    }
}
