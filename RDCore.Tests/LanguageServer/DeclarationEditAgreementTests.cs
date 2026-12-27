using Microsoft.Extensions.Logging.Abstractions;
using Microsoft.Extensions.Options;
using NSubstitute;
using OmniSharp.Extensions.LanguageServer.Protocol.Models;
using RDCore.CLI.Host.Handlers;
using RDCore.LanguageServer;
using RDCore.LanguageServer.Diagnostics;
using RDCore.LanguageServer.Parsing;
using RDCore.LanguageServer.Symbols;
using RDCore.LanguageServer.Workspace.Services;
using RDCore.LanguageServer.Workspace.States;
using RDCore.Parsing;
using RDCore.Runtime.Semantics;
using RDCore.Runtime.Support.Host;
using RDCore.Runtime.Support.Host.Handlers;
using RDCore.SDK.Client;
using RDCore.SDK.Model.AST;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Platform.Components;
using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Runtime;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Server.Configuration;
using RDCore.SDK.Workspace;
using RDCore.Symbols;
using RDCore.Tests.Cli;
using RDCore.Tests.Platform;
using System.Collections.Concurrent;
using System.IO.Abstractions.TestingHelpers;
using System.Text.Json;

namespace RDCore.Tests.LanguageServer;

/// <summary>
/// An edit of a declaration leaves the environment host with the model, the errors and the program that a new session given the same workspace has, for every
/// module and not only for the one that was edited: what the language server does not send again is what the edit cannot change.
/// </summary>
/// <remarks>
/// The edits go through the document lifecycle and the symbol sync of the language server into the host's own handler, in memory.
/// </remarks>
[TestClass]
public sealed class DeclarationEditAgreementTests
{
    // each edit is made when it is drawn, and taken back when it is drawn again; each is of its own words, so that any set of them can be made at once.
    internal static readonly (string Module, string Old, string New)[] Edits =
    [
        ("Kinds", "Base As Long = 4", "Base As Long = 5"),
        ("Kinds", "Green", "Lime"),
        ("Kinds", "Factor2 As Long = 3", "Factor2 As Double = 3.5"),
        ("Kinds", "' a function here", "Public Function Left(ByVal Text As String, ByVal Count As Long) As String\r\nLeft = \"!\"\r\nEnd Function"),
        ("Kinds", "' a variable here", "Public Extra As Long"),
        ("Kinds", "' an unused name here", "Private Function Fo() As Long\r\nEnd Function"),
        ("Kinds", "' half a line here", "Private half As"),
        ("Kinds", "Twice = Base * 2", "Twice = Red * 2"),
        ("Kinds", "Public Const Factor2", "Private Const Factor2"),
        ("Records", "' a constant here", "Public Const Base As Long = 9"),
        ("Records", "Shade As Color", "Shade As Long"),
        ("Records", "X As Long", "X As Integer"),
        ("Records", "+ 1", "+ 2"),
        ("IShape", "Factor As Long", "Factor As Double"),
        ("IShape", "' a member here", "Public Sub Extra()\r\nEnd Sub"),
        ("Circle", "Resized(ByVal Size As Long)", "Resized(ByVal Size As String)"),
        ("Circle", "Public Property Get Radius", "Private Property Get Radius"),
        ("Circle", "' an attribute here", "Attribute Radius.VB_UserMemId = 0"),
        ("Circle", "Implements IShape", "' Implements IShape"),
        ("Watcher", "Last As Long", "Last As Integer"),
        ("Settings", "Offset As Long", "Offset As String"),
        ("Settings", "VB_PredeclaredId = True", "VB_PredeclaredId = False"),
        ("Native", "#Const Fast = 1", "#Const Fast = 0"),
        ("Native", "Long = Twice)", "Long = Base)"),
        ("Native", "() As Long", "() As LongPtr"),
        ("Program", "' a constant here", "Private Const Base As Long = 100"),
    ];

    internal static readonly (string Name, string Text)[] Modules =
    [
        ("IShape", ModuleWorkspace.ClassModule("IShape",
            "Option Explicit",
            "Public Property Get Area() As Double",
            "End Property",
            "Public Sub Scale(ByVal Factor As Long)",
            "End Sub",
            "' a member here")),
        ("Circle", ModuleWorkspace.ClassModule("Circle",
            "Option Explicit",
            "Implements IShape",
            "Public Event Resized(ByVal Size As Long)",
            "Private mRadius As Long",
            "Public Property Get Radius() As Long",
            "' an attribute here",
            "Radius = mRadius",
            "End Property",
            "Public Property Let Radius(ByVal Value As Long)",
            "mRadius = Value",
            "RaiseEvent Resized(Value)",
            "End Property",
            "Private Property Get IShape_Area() As Double",
            "IShape_Area = mRadius * Factor2",
            "End Property",
            "Private Sub IShape_Scale(ByVal Factor As Long)",
            "Radius = mRadius * Factor",
            "End Sub")),
        ("Watcher", ModuleWorkspace.ClassModule("Watcher",
            "Option Explicit",
            "Private WithEvents mCircle As Circle",
            "Public Last As Long",
            "Public Sub Watch(ByVal Item As Circle)",
            "Set mCircle = Item",
            "End Sub",
            "Private Sub mCircle_Resized(ByVal Size As Long)",
            "Last = Size + Settings.Offset",
            "End Sub")),
        ("Settings", ModuleWorkspace.ClassModule("Settings",
            "Attribute VB_PredeclaredId = True",
            "Option Explicit",
            "Public Offset As Long")),
        ("Kinds", ModuleWorkspace.StandardModule("Kinds",
            "Option Explicit",
            "Public Const Base As Long = 4",
            "Public Const Twice = Base * 2",
            "Public Const Factor2 As Long = 3",
            "' a variable here",
            "' half a line here",
            "Public Enum Color",
            "Red = 1",
            "Green",
            "Blue = Base + 2",
            "End Enum",
            "' an unused name here",
            "' a function here")),
        ("Records", ModuleWorkspace.StandardModule("Records",
            "Option Explicit",
            "' a constant here",
            "Public Type Point",
            "X As Long",
            "Shade As Color",
            "End Type",
            "Public Type Segment",
            "First As Point",
            "Last As Point",
            "End Type",
            "Public Grid(1 To Twice) As Point",
            "Public Function Length(ByRef Value As Segment) As Long",
            "Length = Value.Last.X - Value.First.X + 1",
            "End Function")),
        ("Native", ModuleWorkspace.StandardModule("Native",
            "Option Explicit",
            "#Const Fast = 1",
            "Public Declare PtrSafe Function Ticks Lib \"kernel32\" Alias \"GetTickCount\" () As Long",
            "#If Fast Then",
            "Public Const Speed As Long = 2",
            "#Else",
            "Public Const Speed As String = \"slow\"",
            "#End If",
            "Public Function Describe(ByVal Shade As Color, Optional ByVal Count As Long = Twice) As String",
            "Describe = Shade & \"x\" & Count",
            "End Function")),
        ("Caller", ModuleWorkspace.StandardModule("Caller",
            "Public Function Invoke(ByVal Target As Object) As Variant",
            "Invoke = CallByName(Target, \"Rad\" & \"ius\", VbGet)",
            "End Function",
            "Public Function Loose() As String",
            "Extra = Extra + 1",
            "Loose = Extra & Left(\"abc\", 1) & Speed",
            "End Function",
            "Public Function Quick() As Boolean",
            "Quick = Ticks() = 0",
            "End Function")),
        ("Program", ModuleWorkspace.StandardModule("Program",
            "Option Explicit",
            "' a constant here",
            "Public Sub Main()",
            "Dim Item As New Circle, Eye As New Watcher, Shape As IShape, Line As Segment",
            "Eye.Watch Item",
            "Item.Radius = Base",
            "Set Shape = Item",
            "Shape.Scale 2",
            "Line.Last.X = Item.Radius: Line.Last.Shade = Green",
            "Debug.Print Shape.Area; Eye.Last; Length(Line); Describe(Line.Last.Shade); UBound(Grid); Twice; Blue",
            "Debug.Print Loose(); Invoke(Item)",
            "End Sub",
            "Public Sub Defaults(ByVal Item As Circle)",
            "Dim Sum As Long",
            "Sum = Item + 1",
            "End Sub")),
    ];

    [TestMethod]
    [DataRow(1)]
    [DataRow(2)]
    [DataRow(3)]
    [DataRow(4)]
    [DataRow(5)]
    public Task AfterEachEdit_EveryModuleIsAsANewSessionHasIt(int seed) => AgreeAsync(seed, edits: 3);

    [TestMethod]
    [TestCategory(TestCategories.Slow)]
    public async Task AfterEachOfThousandsOfEdits_EveryModuleIsAsANewSessionHasIt()
    {
        for (var seed = 100; seed < 300; seed++)
        {
            await AgreeAsync(seed, edits: 12);
        }
    }

    // each edit, made and taken back, alone: a failure names the one that is not followed.
    [TestMethod]
    [TestCategory(TestCategories.Slow)]
    public async Task EachEditMadeAndTakenBack_LeavesEveryModuleAsANewSessionHasIt()
    {
        var failures = new List<string>();
        for (var edit = 0; edit < Edits.Length; edit++)
        {
            using var workspace = await EditedWorkspace.OpenAsync(Modules);
            foreach (var made in new[] { true, false })
            {
                var text = TextOf(Edits[edit].Module, made ? [edit] : []);
                await workspace.EditAsync(Edits[edit].Module, text);
                if (await DifferenceAsync(workspace) is { } difference)
                {
                    failures.Add($"{Edits[edit]} {(made ? "made" : "taken back")}: {difference}");
                }
            }
        }

        Assert.IsEmpty(failures, string.Join("\r\n", failures));
    }

    private static async Task AgreeAsync(int seed, int edits)
    {
        var random = new Random(seed);
        using var workspace = await EditedWorkspace.OpenAsync(Modules);
        var made = new SortedSet<int>();
        var said = new List<string>();
        for (var step = 0; step < edits; step++)
        {
            var edit = random.Next(Edits.Length);
            var module = Edits[edit].Module;
            Toggle(edit);
            var text = TextOf(module, made);

            // one edit in three is followed by another of the same module while the others are being defined and loaded against it, which stops that.
            var same = Enumerable.Range(0, Edits.Length).Where(other => Edits[other].Module == module).ToArray();
            string? next = null;
            var after = 0;
            if (random.Next(3) == 0)
            {
                after = random.Next(1, 3 * Modules.Length);
                Toggle(same[random.Next(same.Length)]);
                next = TextOf(module, made);
                said[^1] += $" (stops the one before after {after} requests)";
            }

            await workspace.EditAsync(module, text, next, after);
            if (await DifferenceAsync(workspace) is { } difference)
            {
                Assert.Fail($"seed {seed}: {string.Join(", then ", said)}: {difference}");
            }
        }

        void Toggle(int edit)
        {
            var taken = made.Remove(edit);
            if (!taken)
            {
                made.Add(edit);
            }

            said.Add($"{(taken ? "take back" : "make")} {Edits[edit]}");
        }
    }

    internal static string TextOf(string module, IEnumerable<int> made)
        => made.Where(edit => Edits[edit].Module == module)
            .Aggregate(Modules.Single(each => each.Name == module).Text, (text, edit) => text.Replace(Edits[edit].Old, Edits[edit].New, StringComparison.Ordinal));

    // what the edited workspace has otherwise than a new session given the same text; null when nothing is.
    private static async Task<string?> DifferenceAsync(EditedWorkspace edited)
    {
        using var fresh = await EditedWorkspace.OpenAsync(edited.Texts);
        var (actual, expected) = (await edited.AnswersAsync(), await fresh.AnswersAsync());
        foreach (var (what, answer) in expected)
        {
            var found = actual.GetValueOrDefault(what, "nothing");
            if (found != answer)
            {
                var at = found.Zip(answer).TakeWhile(pair => pair.First == pair.Second).Count();
                string Around(string text) => text[Math.Max(0, at - 250)..Math.Min(text.Length, at + 150)];
                return $"{what}\r\n  has      {Around(found)}\r\n  expected {Around(answer)}";
            }
        }

        return null;
    }
}

/// <summary>
/// A workspace the language server's lifecycle and symbol sync bring to a host's own handler, in memory: what is edited in one is what an editor edits.
/// </summary>
internal sealed class EditedWorkspace : IDisposable
{
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "rdcore-edited-ws");
    private static readonly TimeSpan Patience = TimeSpan.FromMinutes(5);

    private readonly (string Name, string Text)[] _modules;
    private readonly EnvironmentSessionProvider _provider;
    private readonly WorkspaceDocumentService _documents;
    private readonly DocumentLifecycleService _lifecycle;
    private readonly SymbolSyncService _symbols;
    private readonly ConcurrentDictionary<Uri, (int Version, ModuleParseResult Parse)> _parses = new();
    private readonly ConcurrentDictionary<string, IReadOnlyList<string>> _codeErrors = new();
    private readonly HashSet<string> _opened = [];
    private int _version = 1;
    private int _requests;
    private Func<int, Task>? _onRequest;

    /// <summary>The modules whose code the host was asked to load, in order, since the last edit began.</summary>
    public ConcurrentQueue<string> Loaded { get; } = new();

    public IReadOnlyList<(string Name, string Text)> Texts => _modules;

    private EditedWorkspace(IReadOnlyList<(string Name, string Text)> modules)
    {
        _modules = [.. modules];
        var files = new MockFileSystem();
        files.AddDirectory(Root);
        var project = new ProjectFile(Root, new RDCoreProject
        {
            Name = "Project1",
            Modules = [.. modules.Select(module => new RDCoreModule { RelativeUri = FileOf(module) })],
        });
        files.AddFile(Path.Combine(Root, ProjectFile.FileName), new MockFileData(JsonSerializer.Serialize(project)));
        foreach (var module in modules)
        {
            files.AddFile(Path.Combine(Root, FileOf(module)), new MockFileData(module.Text));
        }

        _provider = new EnvironmentSessionProvider(
            new RuntimeEnvironmentProfile(Is64Bit: true, 0, 1252, false, ExecutionEngine: SdkEnvironmentOptions.DefaultExecutionEngine),
            files, NullLogger<EnvironmentSessionProvider>.Instance, null, null, sessionFileSystem: files);
        _provider.Compose(project.ProjectInfo, SymbolUri.Root(Root));

        _documents = new WorkspaceDocumentService(
            new DocumentStateProvider(NullLogger<DocumentStateProvider>.Instance), NullLogger<WorkspaceDocumentService>.Instance, files.Path, files.File);
        _documents.Initialize(Root);

        var parsing = Substitute.For<IParsingClientService>();
        parsing.ParseDocumentAsync(Arg.Any<Uri>(), Arg.Any<CancellationToken>()).Returns(call => Task.FromResult(Parse(call.Arg<Uri>())));
        parsing.TryGetCached(Arg.Any<Uri>(), out Arg.Any<ModuleParseResult>()).Returns(call =>
        {
            var found = _parses.TryGetValue((Uri)call[0], out var parsed);
            call[1] = parsed.Parse;
            return found;
        });
        parsing.TryGetCached(Arg.Any<Uri>(), Arg.Any<int>(), out Arg.Any<ModuleParseResult>()).Returns(call =>
        {
            var found = _parses.TryGetValue((Uri)call[0], out var parsed) && parsed.Version == (int)call[1];
            call[2] = parsed.Parse;
            return found;
        });
        parsing.When(service => service.Invalidate(Arg.Any<Uri>())).Do(call => _parses.TryRemove(call.Arg<Uri>(), out _));

        var host = Substitute.For<IRDCoreClientApp>();
        host.WaitForReadyAsync(Arg.Any<CancellationToken>()).Returns(Task.CompletedTask);
        var provided = new PlatformInitializeResult { Provided = [nameof(DefineSymbols)] };
        host.PlatformInfo.Returns(provided);
        host.SendRequestAsync<DefineSymbolsParams, DefineSymbolsResult>(Arg.Any<DefineSymbolsParams>(), Arg.Any<CancellationToken>())
            .Returns(call => DefineAsync(call.Arg<DefineSymbolsParams>()));
        var orchestration = Substitute.For<IPlatformOrchestrationService>();
        orchestration.RuntimeEnvironment.Returns(host);

        var options = Options.Create(new SdkAppOptions());
        var projects = OneProject.Registry();
        _symbols = new SymbolSyncService(orchestration, parsing, _documents, new IntrinsicSymbolResolver(), options, NullLogger<SymbolSyncService>.Instance,
            projects, OneProject.Composer(_documents, parsing, new SymbolSyncServiceTests.NoLibraries(), options, projects));
        _lifecycle = new DocumentLifecycleService(_documents, parsing, _symbols, Substitute.For<IDocumentDiagnosticsService>(),
            Substitute.For<IDiagnosticsPublisher>(), Substitute.For<IWorkspaceRefresh>(), NullLogger<DocumentLifecycleService>.Instance, TimeSpan.Zero);
    }

    public static async Task<EditedWorkspace> OpenAsync(IReadOnlyList<(string Name, string Text)> modules)
    {
        var workspace = new EditedWorkspace(modules);
        foreach (var module in modules)
        {
            workspace._documents.Open(UriOf(module), module.Text, 1);
            workspace.Parse(UriOf(module));
        }

        Assert.IsTrue(await workspace._symbols.SyncWorkspaceAsync(CancellationToken.None));
        return workspace;
    }

    /// <summary>Gives a module another text, and waits until the host has what follows from it.</summary>
    /// <param name="name">The module.</param>
    /// <param name="text">Its text.</param>
    /// <param name="next">The text it is given while the first is still being brought to the host, once that many requests were sent.</param>
    /// <param name="after">How many requests are sent before <paramref name="next"/>; it is given once the first text is brought when fewer are.</param>
    public async Task EditAsync(string name, string text, string? next = null, int after = 0)
    {
        var index = Array.FindIndex(_modules, module => module.Name == name);
        var uri = UriOf(_modules[index]);
        if (_opened.Add(name))
        {
            _lifecycle.Opened(uri, _modules[index].Text, _version);
            await RefreshedAsync(uri);
        }

        Loaded.Clear();
        _requests = 0;
        var given = next is null;
        void Give(string edited)
        {
            _modules[index].Text = edited;
            Assert.AreEqual(DocumentChangeOutcome.Applied, _lifecycle.Changed(uri, ++_version, [new TextDocumentContentChangeEvent { Text = edited }]));
        }

        _onRequest = sent =>
        {
            if (!given && sent == after)
            {
                given = true;
                Give(next!);
            }

            return Task.CompletedTask;
        };
        Give(text);
        await RefreshedAsync(uri);
        if (!given)
        {
            given = true;
            Give(next!);
            await RefreshedAsync(uri);
        }

        _onRequest = null;
    }

    // the refresh of the text the module has now: one that ends superseded leaves the wait to the one that superseded it.
    private async Task RefreshedAsync(Uri uri)
    {
        Task refreshed;
        do
        {
            refreshed = _lifecycle.WhenRefreshedAsync(uri);
            await refreshed.WaitAsync(Patience);
        }
        while (refreshed != _lifecycle.WhenRefreshedAsync(uri));
    }

    /// <summary>What the host says of the workspace: each module's model, what each module's code failed to load with, and what the program prints.</summary>
    public async Task<Dictionary<string, string>> AnswersAsync()
    {
        var answers = new Dictionary<string, string>();
        foreach (var module in _modules)
        {
            answers[$"the errors of {module.Name}"] = string.Join("; ", _codeErrors.GetValueOrDefault(module.Name, []));
        }

        foreach (var module in (await ModuleWorkspace.SemanticsAsync(_provider)).Modules)
        {
            answers[$"the model of {SymbolUri.ModuleNameOf(module.Module)}"] = PlatformJson.Serialize(module);
        }

        if (_codeErrors.Values.All(errors => errors.Count == 0))
        {
            var program = UriOf(_modules.Single(module => module.Name == "Program"));
            var result = await new HostExecuteHandler(_provider, Substitute.For<IErrorDetailsRecorder>(), NullLogger<HostExecuteHandler>.Instance)
                .Handle(new HostExecuteParams
                {
                    Json = PlatformJson.Serialize(new HostExecutePayload(SymbolUri.Module(SymbolUri.Root(Root), "Program"), _parses[program].Parse)),
                    ModuleName = "Program",
                    EntryPoint = "Main",
                }, CancellationToken.None);
            answers["the program"] = $"{result.Outcome} {result.ErrorMessage} {string.Join("|", result.Output)}";
        }

        return answers;
    }

    private async Task<DefineSymbolsResult> DefineAsync(DefineSymbolsParams request)
    {
        if (request.CodeOnly)
        {
            Loaded.Enqueue(request.ModuleName);
        }

        var result = await Handler().Handle(Wire.RoundTrip(request), CancellationToken.None);
        if (request.CodeOnly)
        {
            _codeErrors[request.ModuleName] = result.CodeErrors;
        }

        if (_onRequest is { } onRequest)
        {
            await onRequest(++_requests);
        }

        return result;
    }

    private DefineSymbolsHandler Handler()
        => new(_provider, Substitute.For<IProjectAnalysisSessions>(), Substitute.For<IErrorDetailsRecorder>(), NullLogger<DefineSymbolsHandler>.Instance);

    // as the language server does (MS-VBAL §3.4): a module whose blocks a #If branch splits is read from its live lines.
    private ModuleParseResult Parse(Uri uri)
    {
        Assert.IsTrue(_documents.TryGetDocument(uri, out var document));
        if (_parses.TryGetValue(uri, out var cached) && cached.Version == document.Version)
        {
            return cached.Parse;
        }

        var parse = Handler().Chosen(new ModuleParser().Parse(uri, document.Text), document.Text, text => new ModuleParser().Parse(uri, text));
        _parses[uri] = (document.Version, parse);
        return parse;
    }

    private static string FileOf((string Name, string Text) module) => module.Name + (module.Text.StartsWith("VERSION", StringComparison.Ordinal) ? ".cls" : ".bas");

    private static Uri UriOf((string Name, string Text) module) => new(Path.Combine(Root, FileOf(module)));

    public void Dispose() => _provider.Dispose();
}
