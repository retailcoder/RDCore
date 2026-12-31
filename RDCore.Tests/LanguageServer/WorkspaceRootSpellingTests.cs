using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using NSubstitute;
using OmniSharp.Extensions.LanguageServer.Protocol;
using OmniSharp.Extensions.LanguageServer.Protocol.Models;
using RDCore.CLI;
using RDCore.CLI.Host.Handlers;
using RDCore.LanguageServer;
using RDCore.LanguageServer.Debugging;
using RDCore.LanguageServer.Diagnostics;
using RDCore.LanguageServer.Parsing;
using RDCore.LanguageServer.Symbols;
using RDCore.LanguageServer.Workspace.Services;
using RDCore.Runtime.Semantics;
using RDCore.Runtime.Support.Host;
using RDCore.Runtime.Support.Host.Handlers;
using RDCore.SDK.Model.AST.Declarations;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Platform.Components;
using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Runtime;
using RDCore.SDK.Server;
using RDCore.SDK.Server.Configuration;
using RDCore.SDK.Server.Progress;
using RDCore.SDK.Workspace;
using System.Collections.Concurrent;

namespace RDCore.Tests.LanguageServer;

/// <summary>
/// One folder has many spellings: a client starts the language server on one (<c>--workspace</c>) and opens another (<c>rootUri</c>), as VS Code does. The
/// language server and the environment host address the project's modules under one root whichever they are given, so the host has the model of each module the
/// server asks for.
/// </summary>
[TestClass]
public sealed class WorkspaceRootSpellingTests
{
    private const string Project = "Ledger";

    private static readonly string Folder = Path.Combine(InProcessPlatform.Workspace, Project);

    // what each spelling of the folder is; the case of a path says nothing on Windows only.
    private static readonly Dictionary<string, Func<string?>> Spellings = new()
    {
        ["none"] = () => null,
        ["a path"] = () => Folder,
        ["a path, a separator at its end"] = () => Folder + Path.DirectorySeparatorChar,
        ["a URI"] = () => FolderUri,
        ["a URI, a slash at its end"] = () => FolderUri + "/",
        ["a URI, escaped"] = Escaped,
        ["a URI, escaped, a slash at its end"] = () => Escaped() + "/",
        ["a URI, the drive in the other case"] = () => OtherCase(FolderUri, "file:///".Length, 1),
        ["a URI, the folder in the other case"] = () => OtherCase(FolderUri, FolderUri.Length - Project.Length, Project.Length),
    };

    private static string FolderUri => new Uri(Folder).AbsoluteUri;

    // VS Code escapes the colon of the drive; where there is none, a letter of the folder's name.
    private static string Escaped()
        => OperatingSystem.IsWindows() ? "file:///" + FolderUri["file:///".Length..].Replace(":", "%3A") : FolderUri.Replace(Project, "%4Cedger");

    private static string OtherCase(string text, int at, int length)
        => text[..at] + string.Concat(text.Substring(at, length).Select(each => char.IsUpper(each) ? char.ToLowerInvariant(each) : char.ToUpperInvariant(each)))
            + text[(at + length)..];

    private static IEnumerable<string> Given => Spellings.Keys.Where(each => OperatingSystem.IsWindows() || !each.Contains("case"));

    public static IEnumerable<object[]> StartedAndOpened
        => from started in Given
           from opened in Given.Where(each => each == "none" || each.StartsWith("a URI", StringComparison.Ordinal))
           where started != "none" || opened != "none"
           select new object[] { started, opened };

    public static IEnumerable<object[]> Roots => Given.Where(each => each != "none").Select(each => new object[] { each });

    [TestMethod]
    [DynamicData(nameof(StartedAndOpened))]
    public async Task TheHostHasTheModelOfAModule_HoweverTheFolderIsSpelled(string started, string opened)
    {
        await using var platform = new InProcessPlatform(
            InProcessPlatform.ProjectsOf((Project, [], null, "Program", "Public Sub Main() | Missing = 1 | End Sub")), Project, runsOneProgram: false);
        var settings = platform.Options.Value;
        settings.Workspace.WorkspaceUri = Spellings[started]() ?? string.Empty;
        var request = new InitializeParams { RootUri = Spellings[opened]() is { } uri ? DocumentUri.Parse(uri) : null! };

        // as the server's initialize settles the root, and as the host's composes the session of the one it is then initialized with.
        var root = CoreLanguageServerApp.TakeRoot(WorkspaceRootChoice.Of(request, settings.Workspace.WorkspaceUri).Root, settings.Workspace);
        Assert.IsNotNull(root);
        await ComposeAsync(platform, settings.Workspace.WorkspaceUri);
        await LoadAsync(platform, root);

        var documents = platform.Services.GetRequiredService<IWorkspaceDocumentService>();
        var asked = SymbolUri.Module(documents.WorkspaceRoot, "Program");
        var answer = await new HostSemanticsHandler(platform.Session, platform.Analyses).Handle(new HostSemanticsParams { ModuleUri = asked }, CancellationToken.None);

        Assert.AreEqual(asked.AbsoluteUri, PlatformJson.Deserialize<SemanticsPayload>(answer.Json)!.Modules.Single().Module.AbsoluteUri);
        Assert.AreEqual(SymbolUri.Root(documents.WorkspaceRoot).AbsoluteUri, platform.Session.WorkspaceRoot!.AbsoluteUri, "the root of the session is the server's");
    }

    // the host takes the root in the same form by itself, whoever starts it.
    [TestMethod]
    [DynamicData(nameof(Roots))]
    public async Task TheHostComposesItsSession_UnderTheFolder_WithNoSlashAtItsEnd(string spelling)
    {
        await using var platform = new InProcessPlatform(
            InProcessPlatform.ProjectsOf((Project, [], null, "Program", "Public Sub Main() | End Sub")), Project, runsOneProgram: false);

        await ComposeAsync(platform, Spellings[spelling]()!);

        Assert.AreEqual(FolderUri, platform.Session.WorkspaceRoot!.AbsoluteUri, ignoreCase: OperatingSystem.IsWindows());
    }

    // the root of a drive, or of a file system, is its separator.
    [TestMethod]
    public void TheRootOfADrive_KeepsItsSeparator()
    {
        var drive = Path.GetPathRoot(Folder)!;

        Assert.AreEqual(drive, CoreLanguageServerApp.TakeRoot(drive, new SdkWorkspaceOptions()));
        Assert.AreEqual(SymbolUri.Root(drive), SymbolUri.ProjectRootOf(SymbolUri.Module(drive, "Program")));
    }

    // the project a client opens a run session of, by its project file or by its folder.
    [TestMethod]
    [DynamicData(nameof(Roots))]
    public async Task ARunSession_IsOpenedOfTheProject_HoweverItsFolderIsSpelled(string spelling)
    {
        await using var platform = new InProcessPlatform(
            InProcessPlatform.ProjectsOf((Project, [], null, "Program", "Public Sub Main() | End Sub")), Project, runsOneProgram: false);
        await ComposeAsync(platform, Folder);
        await LoadAsync(platform, Folder);
        var folder = Spellings[spelling]()!;
        var file = Path.TrimEndingDirectorySeparator(folder) + "/" + ProjectFile.FileName;

        // one that is not of a project the host has is refused with an error.
        Assert.IsNotEmpty(await platform.Runs.OpenAsync(new Uri(folder), CancellationToken.None));
        Assert.IsNotEmpty(await platform.Runs.OpenAsync(new Uri(file), CancellationToken.None));
    }

    // a module asked for, defined or discarded under a root that no session has is said in the host's log, and one of the session's own is not.
    [TestMethod]
    public async Task ARootThatNoSessionHas_IsSaid()
    {
        await using var platform = new InProcessPlatform(
            InProcessPlatform.ProjectsOf((Project, [], null, "Program", "Public Sub Main() | End Sub")), Project, runsOneProgram: false);
        await ComposeAsync(platform, Folder);
        var log = new Recorder();
        var semantics = new HostSemanticsHandler(platform.Session, platform.Analyses, logger: log.For<HostSemanticsHandler>());
        var define = new DefineSymbolsHandler(platform.Session, platform.Analyses, Substitute.For<IErrorDetailsRecorder>(), log.For<DefineSymbolsHandler>());
        var discard = new HostDiscardHandler(platform.Session, platform.Analyses, log.For<HostDiscardHandler>(), platform.Runs);

        async Task<string[]> SaidOfAsync(string folder)
        {
            log.Entries.Clear();
            var (root, module) = (SymbolUri.Root(folder), SymbolUri.Module(folder, "Program"));
            _ = await semantics.Handle(new HostSemanticsParams { ModuleUri = module }, CancellationToken.None);
            _ = await semantics.Handle(new HostSemanticsParams { ModuleUri = module }, CancellationToken.None);
            _ = await define.Handle(new DefineSymbolsParams { WorkspaceRoot = root, ModuleUri = module, ModuleName = "Program", ModuleType = ModuleType.StdModule }, CancellationToken.None);
            _ = await discard.Handle(new HostDiscardParams { WorkspaceRoot = root, ModuleUri = module, ModuleName = "Program" }, CancellationToken.None);
            return [.. log.Entries.Where(entry => entry.Message.Contains("no session has a project at", StringComparison.OrdinalIgnoreCase)).Select(entry => entry.From)];
        }

        CollectionAssert.AreEqual(
            new[] { nameof(HostSemanticsHandler), nameof(DefineSymbolsHandler), nameof(HostDiscardHandler) }, await SaidOfAsync(Path.Combine(InProcessPlatform.Workspace, "Elsewhere")));
        Assert.IsEmpty(await SaidOfAsync(Folder));
    }

    private static Task ComposeAsync(InProcessPlatform platform, string root)
        => RDCoreConsoleEnvironmentHostApp.ComposeSessionAsync(root, platform.Options.Value, platform.Files, platform.Projects, platform.Session, NullLogger.Instance);

    // the workspace as the language server has it once it is loaded, its modules defined in the host.
    private static async Task LoadAsync(InProcessPlatform platform, string root)
    {
        platform.State.OnInitialize();
        await platform.Services.GetRequiredService<IWorkspaceService>().LoadAsync(root, [root], null, CancellationToken.None, null);
        await WorkspaceBringUp.LoadAsync(platform.Services.GetRequiredService<IParsingClientService>(),
            platform.Services.GetRequiredService<ISymbolSyncService>(), platform.Services.GetRequiredService<IWorkspaceProjects>(),
            Substitute.For<IWorkspaceRefresh>(), Substitute.For<IWorkProgressReporter>(), expected: null, Substitute.For<IDocumentDiagnosticsService>(),
            projectFiles: null, CancellationToken.None);
    }

    private sealed class Recorder
    {
        public ConcurrentQueue<(string From, string Message)> Entries { get; } = [];

        public ILogger<T> For<T>() => new Logger<T>(this);

        private sealed class Logger<T>(Recorder recorder) : ILogger<T>
        {
            public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;

            public bool IsEnabled(LogLevel logLevel) => true;

            public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter)
                => recorder.Entries.Enqueue((typeof(T).Name, formatter(state, exception)));
        }
    }
}
