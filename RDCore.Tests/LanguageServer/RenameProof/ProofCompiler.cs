using Microsoft.Extensions.Logging.Abstractions;
using Microsoft.Extensions.Options;
using RDCore.External;
using RDCore.Parsing;
using RDCore.Runtime.Composer;
using RDCore.Runtime.LanguageCore.Static;
using RDCore.Runtime.Semantics;
using RDCore.Runtime.Support.Host;
using RDCore.Runtime.Support.Host.Handlers;
using RDCore.SDK.Model.AST;
using RDCore.SDK.Model.Source;
using RDCore.SDK.Model.Symbols.Abstract;
using RDCore.SDK.Runtime;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Runtime.Libraries;
using RDCore.SDK.Server.Configuration;
using RDCore.SDK.Workspace;
using RDCore.SDK.Workspace.Forms;
using RDCore.Symbols;
using System.IO.Abstractions.TestingHelpers;

namespace RDCore.Tests.LanguageServer.RenameProof;

/// <summary>
/// A program as the platform loads it to run it: the session its names are bound in, and what keeps a module from loading.
/// </summary>
internal sealed class CompiledProgram(
    ProofProgram program, EnvironmentSessionProvider provider, DefineSymbolsHandler define, IReadOnlyList<ParsedModule> modules) : IDisposable
{
    public ProofProgram Program { get; } = program;

    public EnvironmentSessionProvider Provider { get; } = provider;

    public DefineSymbolsHandler Define { get; } = define;

    /// <summary>The modules of every project, the session's own first.</summary>
    public IReadOnlyList<ParsedModule> Modules { get; } = modules;

    /// <summary>The branches of an <c>#If</c> that the session excludes.</summary>
    public List<SourceLocation> Dead { get; } = [];

    /// <summary>What kept a module from being parsed.</summary>
    public List<string> Problems { get; } = [];

    /// <summary>The files whose code was loaded.</summary>
    public HashSet<int> Loaded { get; } = [];

    public void Dispose()
    {
        Provider.Image.Semantics.StopEvaluations();
        Provider.Dispose();
    }
}

/// <summary>
/// Compiles a program the way it is loaded to run (<see cref="WorkspaceProgramLoader"/>): this is what says what a name means, and no code of a rename does.
/// </summary>
internal sealed class ProofCompiler(ILibrarySource libraries)
{
    private readonly Dictionary<(string File, string Source, ReadOnlyMemory<byte> Companion), ModuleParseResult> _parses = [];

    // the symbols of the referenced libraries, which no rename changes.
    private IReadOnlyList<Symbol>? _librarySymbols;

    /// <summary>What each step took, over every program compiled.</summary>
    public Dictionary<string, TimeSpan> Times { get; } = [];

    /// <summary>Adds the time a step took since the last one, and starts the watch again.</summary>
    public void Took(string step, System.Diagnostics.Stopwatch watch)
    {
        Times[step] = Times.GetValueOrDefault(step) + watch.Elapsed;
        watch.Restart();
    }

    /// <summary>
    /// Compiles the program. With <paramref name="codeOf"/>, the short way: a file that did not change is not parsed again, and only the code of those files is
    /// loaded, among the declarations of every module. A program that references a project always goes the whole way, but for the code.
    /// </summary>
    public async Task<CompiledProgram> CompileAsync(ProofProgram program, IReadOnlySet<int>? codeOf = null)
    {
        var watch = System.Diagnostics.Stopwatch.StartNew();
        var fileSystem = new MockFileSystem();
        foreach (var each in program.Workspaces)
        {
            fileSystem.AddDirectory(each.Root);

            // the session reads which modules a file declares, its blocks' too, when it is composed.
            foreach (var module in each.Modules)
            {
                fileSystem.AddFile(Path.GetFullPath(Path.Combine(each.Root, module.RelativePath)), new MockFileData(module.Source));
            }
        }

        var options = Microsoft.Extensions.Options.Options.Create(new SdkAppOptions { Workspace = program.Settings });
        var workspace = program.Workspace;
        var provider = new EnvironmentSessionProvider(
            WorkspaceProgramLoader.InTheLanguageOf(workspace, RuntimeEnvironmentProfile.Default), fileSystem, NullLogger<EnvironmentSessionProvider>.Instance,
            libraries, ExternalWorld.None, options: options);
        provider.Compose(workspace.Project, workspace.RootUri,
            [.. workspace.ReferencedAtAnyDepth.Select(each => new ReferencedProject(each.Name, each.Workspace.Project))]);

        Took("compose the session", watch);
        var problems = new List<string>();
        var scope = provider.Session.Environment.Language.ImplicitDeclarationScope;
        IReadOnlyList<ParsedModule> own;
        IReadOnlyList<ReferencedProjectModules> referenced = [];
        ISymbolResolver resolver;
        DefineSymbolsHandler define;
        if (codeOf is null || workspace.ReferencedProjects.Count > 0)
        {
            var loader = new WorkspaceProgramLoader(fileSystem, new ErrorDetailsRecorder(), NullLoggerFactory.Instance, libraries, options);
            var composed = loader.ComposeWorkspace(provider, workspace, workspace.RootUri, problems, documents: null);
            (own, referenced, resolver, define) = (composed.Own, composed.Projects, composed.Composition.Resolver, composed.Define);
        }
        else
        {
            define = new DefineSymbolsHandler(
                provider,
                new ProjectAnalysisSessions(provider.Session.Environment, fileSystem, NullLogger<ProjectAnalysisSessions>.Instance, libraries, options),
                new ErrorDetailsRecorder(), NullLogger<DefineSymbolsHandler>.Instance);
            own = Parsed(program, define, problems);
            resolver = ComposedAlone(program, provider, own);
        }

        var files = FilesByUri(program);
        var compiled = new CompiledProgram(program, provider, define, [.. own, .. referenced.SelectMany(project => project.Modules)]);
        compiled.Problems.AddRange(problems);
        Took("parse and bind", watch);
        foreach (var definition in SessionDefinitions.Of(workspace.RootUri, own, resolver, scope, replace: true, referenced))
        {
            var written = DocumentsOf(definition.Module).Select(document => FileOf(files, document)).ToArray();
            var isCode = definition.Phase is SessionDefinitionPhase.Code;
            if (isCode && codeOf is not null && !written.Any(codeOf.Contains))
            {
                continue;
            }

            var request = definition.ToRequest();
            Took($"request, {definition.Phase}", watch);
            if (request is null)
            {
                continue;
            }

            var defined = await define.Handle(request, CancellationToken.None);
            Took($"define, {definition.Phase}", watch);
            if (definition is { Phase: SessionDefinitionPhase.Declare, Referenced: null })
            {
                compiled.Dead.AddRange(defined.DeadBranches);
            }

            if (isCode)
            {
                compiled.Loaded.UnionWith(written);

                // what the names mean is known once the code is loaded: what the code evaluates to is not asked.
                provider.Image.Semantics.StopEvaluations();
            }
        }

        return compiled;
    }

    /// <summary>The file of each document, by its address.</summary>
    public static IReadOnlyDictionary<string, int> FilesByUri(ProofProgram program)
    {
        var files = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var id = 0;
        foreach (var workspace in program.Workspaces)
        {
            foreach (var module in workspace.Modules)
            {
                files[workspace.DocumentOf(module).AbsoluteUri] = id++;
            }
        }

        return files;
    }

    /// <summary>The file a module is written in; none for a module that has no file of its own.</summary>
    public static IReadOnlyList<Uri> DocumentsOf(ParsedModule module) => module.Document is { } document ? [document] : [];

    /// <summary>The file at an address, a block's of the file included; -1 for none of the program's.</summary>
    public static int FileOf(IReadOnlyDictionary<string, int> files, Uri? document)
        => document is null ? -1
            : files.TryGetValue(document.AbsoluteUri, out var file) || files.TryGetValue(document.GetLeftPart(UriPartial.Path), out file) ? file
            : -1;

    // the modules of a project that references none, as WorkspaceProgramLoader parses them; a text that was parsed before is not parsed again.
    private IReadOnlyList<ParsedModule> Parsed(ProofProgram program, DefineSymbolsHandler define, List<string> problems)
    {
        var settings = Microsoft.Extensions.Options.Options.Create(program.Settings);
        var parts = new List<ModulePart>();
        foreach (var module in program.Workspace.Modules)
        {
            var file = program.Workspace.DocumentOf(module);
            var key = (file.AbsoluteUri, module.Source, module.Companion);
            if (!_parses.TryGetValue(key, out var parse))
            {
                parse = new ModuleParser(workspaceOptions: settings).Parse(file, module.Source) with
                {
                    Designer = FormDesigner.Read(module.RelativePath, module.Source, module.Companion, out _),
                };
                parse = define.Chosen(parse, module.Source, text => new ModuleParser(workspaceOptions: settings).Parse(file, text));

                // what is kept is the program as it was: an edited text is compiled once.
                if (_parses.Count < program.Files.Count)
                {
                    _parses[key] = parse;
                }
            }

            if (parse.SyntaxTree is null)
            {
                problems.Add($"{module.Name}: {string.Join("; ", parse.SyntaxErrors.Select(error => error.Description))}");
                continue;
            }

            parts.AddRange(ModulePart.PartsOf(file, module.Name, module.Type, parse));
        }

        var (modules, refused) = ParsedModule.Assemble(program.Workspace.RootUri, parts);
        problems.AddRange(refused.Select(invalid => $"{invalid.Name}: {string.Join("; ", invalid.Errors.Select(error => error.Description))}"));
        return modules;
    }

    // the names of a project that references none, as WorkspaceProgramLoader composes them.
    private ISymbolResolver ComposedAlone(ProofProgram program, EnvironmentSessionProvider provider, IReadOnlyList<ParsedModule> own)
    {
        var (workspace, environment) = (program.Workspace, provider.Session.Environment);
        var hosts = new Dictionary<string, DocClassType>(StringComparer.OrdinalIgnoreCase);
        for (var index = 0; index < workspace.Modules.Count; index++)
        {
            if (workspace.Project.Modules[index].Super is { } super)
            {
                hosts.TryAdd(workspace.Modules[index].Name, super);
            }
        }

        return WorkspaceSymbolResolver.ComposeWithScopes(
            workspace.RootUri, own.Select(module => (module.Uri, module.Kind, module.Parse)), new IntrinsicSymbolResolver(environment.Is64Bit),
            environment.Is64Bit, workspace.Project.Name, environment.Language.ImplicitDeclarationScope,
            _librarySymbols ??= [.. new LibrarySymbolProvider(workspace.RootUri, LibrarySymbolProvider.Load(libraries, workspace.Project, environment.Language), environment.Is64Bit)
                .ProvideSymbols()],
            hosts, ParsedModule.DirectivesOf(own)).Resolver;
    }
}
