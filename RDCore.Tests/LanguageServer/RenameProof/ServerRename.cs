using Microsoft.Extensions.Logging.Abstractions;
using NSubstitute;
using OmniSharp.Extensions.LanguageServer.Protocol;
using OmniSharp.Extensions.LanguageServer.Protocol.Models;
using RDCore.LanguageServer.Parsing;
using RDCore.LanguageServer.Refactoring;
using RDCore.LanguageServer.Symbols;
using RDCore.LanguageServer.Workspace;
using RDCore.LanguageServer.Workspace.Services;
using RDCore.Parsing;
using RDCore.Runtime.Support.Host.Handlers;
using RDCore.SDK.Model.AST;
using RDCore.SDK.Model.Source;
using RDCore.SDK.Runtime.Libraries;
using RDCore.SDK.Server;
using RDCore.SDK.Server.Configuration;
using RDCore.SDK.Workspace;
using RDCore.SDK.Workspace.Forms;
using RDCore.Symbols;
using System.IO.Abstractions.TestingHelpers;

namespace RDCore.Tests.LanguageServer.RenameProof;

/// <summary>What the client is asked before an edit is applied.</summary>
internal enum EditConfirmation
{
    None,
    LateBound,
    InString,
}

/// <summary>An edit of a rename, in the text as it was when the rename was asked for.</summary>
internal readonly record struct ProofEdit(int File, int Start, int End, string NewText, EditConfirmation Confirmation);

/// <summary>A program with the edits of a rename applied, and where each place of the program before it is now.</summary>
internal sealed class RenamedProgram(ProofProgram program, IReadOnlyList<ProofEdit> edits, IReadOnlyList<(int File, List<(int Start, int End, int Length)> Edits)> steps)
{
    public ProofProgram Program { get; } = program;

    public IReadOnlyList<ProofEdit> Edits { get; } = edits;

    /// <summary>The offset now of what was at an offset. What starts in an edited range starts where the range does.</summary>
    public int Map(int file, int offset)
    {
        foreach (var (edited, inFile) in steps)
        {
            if (edited != file)
            {
                continue;
            }

            var shift = 0;
            foreach (var (start, end, length) in inFile)
            {
                if (start > offset)
                {
                    break;
                }

                if (offset < end)
                {
                    offset = start;
                    break;
                }

                shift += length - (end - start);
            }

            offset += shift;
        }

        return offset;
    }
}

/// <summary>
/// The rename of the language server, asked of the services a client's request goes through, over a program held in memory.
/// </summary>
internal sealed class ServerRename
{
    private readonly ProofProgram _program;
    private readonly MockFileSystem _files;
    private readonly Uri[] _documents;
    private readonly Dictionary<string, int> _byPath = new(StringComparer.OrdinalIgnoreCase);
    private readonly RenameWorkspace _workspace;

    private ServerRename(ProofProgram program, Uri[] documents, MockFileSystem files, RenameWorkspace workspace)
    {
        (_program, _documents, _files, _workspace) = (program, documents, files, workspace);
        for (var id = 0; id < documents.Length; id++)
        {
            _byPath[PathOf(documents[id])] = id;
        }
    }

    private static string PathOf(Uri document) => Path.GetFullPath(DocumentUri.From(document).GetFileSystemPath());

    /// <summary>
    /// Opens the program in the server's services. The branches of an <c>#If</c> that are excluded are the compiler's, as the host tells them to the server.
    /// </summary>
    public static async Task<ServerRename> OpenAsync(CompiledProgram compiled, ILibrarySource libraries, IReadOnlyList<WrittenText> texts)
    {
        var program = compiled.Program;
        var primaryRoot = program.Workspace.Root;
        var fileSystem = new MockFileSystem();
        var settings = new SdkWorkspaceOptions
        {
            WorkspaceUri = primaryRoot,
            Language = compiled.Provider.Session.Environment.Language.Id,
            FileLevelStatements = program.Settings.FileLevelStatements,
        };
        var options = Microsoft.Extensions.Options.Options.Create(new SdkAppOptions { Workspace = settings });
        var files = ProofCompiler.FilesByUri(program);

        var open = new List<WorkspaceDocument>();
        var parses = new Dictionary<string, (WorkspaceDocument Document, ModuleParseResult Parse)>(StringComparer.OrdinalIgnoreCase);
        foreach (var file in program.Files)
        {
            var document = new WorkspaceDocument(file.RelativePath, file.Root, file.Source) { Companion = file.Companion, Super = file.Super };
            var uri = document.Id.Uri.ToUri();
            var parser = new ModuleParser(workspaceOptions: Microsoft.Extensions.Options.Options.Create(settings));
            var parse = parser.Parse(uri, ParsingClientService.ModuleSourceOf(document)) with
            {
                Designer = FormDesigner.Read(file.RelativePath, file.Source, file.Companion, out _),
            };

            // MS-VBAL §3.4: the module is read from its live lines when a block is split, as the service asks the host. The host has no session of another
            // project here.
            if (file.Root == primaryRoot)
            {
                parse = compiled.Define.Chosen(parse, file.Source,
                    text => new ModuleParser(workspaceOptions: Microsoft.Extensions.Options.Options.Create(settings)).Parse(uri, text));
            }

            open.Add(document);
            parses[uri.AbsoluteUri] = (document, parse);
            fileSystem.AddFile(Path.GetFullPath(document.Id.Uri.GetFileSystemPath()), new MockFileData(file.Source));
            if (!file.Companion.IsEmpty && FormDesigner.CompanionPathOf(Path.Combine(file.Root, file.RelativePath), file.Source) is { } companion)
            {
                fileSystem.AddFile(companion, new MockFileData(file.Companion.ToArray()));
            }
        }

        var documents = Substitute.For<IWorkspaceDocumentService>();
        documents.WorkspaceRoot.Returns(primaryRoot);
        documents.GetAllDocuments().Returns(open);
        documents.GetOpenLoneDocuments().Returns([]);
        documents.IsOpen(Arg.Any<TextDocumentIdentifier>()).Returns(true);
        documents.TryGetDocument(Arg.Any<Uri>(), out Arg.Any<WorkspaceDocument>()).Returns(call =>
        {
            var found = parses.TryGetValue(RDCoreDocument.FileOf(call.ArgAt<Uri>(0).AbsoluteUri), out var known);
            call[1] = known.Document;
            return found;
        });

        var parsing = Substitute.For<IParsingClientService>();
        parsing.ParseDocumentAsync(Arg.Any<Uri>(), Arg.Any<CancellationToken>()).Returns(call => Task.FromResult(parses[call.Arg<Uri>().AbsoluteUri].Parse));
        parsing.TryGetCached(Arg.Any<Uri>(), out Arg.Any<ModuleParseResult>()).Returns(call =>
        {
            var found = parses.TryGetValue(call.ArgAt<Uri>(0).AbsoluteUri, out var known);
            call[1] = known.Parse;
            return found;
        });
        parsing.TryGetCached(Arg.Any<Uri>(), Arg.Any<int>(), out Arg.Any<ModuleParseResult>()).Returns(call =>
        {
            var found = parses.TryGetValue(call.ArgAt<Uri>(0).AbsoluteUri, out var known);
            call[2] = known.Parse;
            return found;
        });

        var primary = Substitute.For<IProjectFileService>();
        primary.Project.Returns(new ProjectFile(primaryRoot, program.Workspace.Project));
        var projects = new WorkspaceProjects(primary, fileSystem);
        projects.Initialize(primaryRoot, program.Workspaces.Skip(1).Select(each => each.Root), program.Workspaces.Select(each => each.Root));
        foreach (var other in program.Workspaces.Skip(1))
        {
            projects.Add(new WorkspaceProject(other.Root, new ProjectFile(other.Root, other.Project)));
        }

        var referenced = new ReferencedLibraryService(primary, libraries, options, NullLogger<ReferencedLibraryService>.Instance);
        var branches = new ModuleLiveBranches(documents, parsing);
        foreach (var dead in compiled.Dead.GroupBy(each => ProofCompiler.FileOf(files, each.Uri)).Where(group => group.Key >= 0))
        {
            var uri = open[dead.Key].Id.Uri.ToUri();
            branches.Record(parses[uri.AbsoluteUri].Parse, [.. dead.Select(each => new SourceLocation(uri, each.Range))]);
        }

        var service = new RenameService(
            documents, parsing, new ReferencedProjectService(referenced, projects, documents, parsing, new IntrinsicSymbolResolver(), options), referenced,
            options, NullLogger<RenameService>.Instance, projects, stagedFiles: new StagedFiles(fileSystem), liveBranches: branches, librarySource: libraries);
        var workspace = await service.ComposeAsync(CancellationToken.None) ?? throw new InvalidOperationException("the server composed no workspace");
        return new ServerRename(program, [.. open.Select(document => document.Id.Uri.ToUri())], fileSystem, workspace) { Texts = texts };
    }

    private IReadOnlyList<WrittenText> Texts { get; init; } = [];

    /// <summary>What the server has the program as, for a question about what it knew.</summary>
    public RDCore.Runtime.LanguageCore.Refactoring.RenameContext? ContextOf(int file) => _workspace.DocumentOf(_documents[file])?.Part.Context;

    private Position PositionOf(int file, int offset)
    {
        var position = Texts[file].PositionOf(offset);
        return new Position(position.Line, position.Character);
    }

    private int FileOf(DocumentUri document) => _byPath.GetValueOrDefault(PathOf(document.ToUri()), -1);

    /// <summary>The name a rename there would rename, or why there is none.</summary>
    public (string? Name, string? Refusal) Prepare(int file, int offset)
    {
        var answer = _workspace.Prepare(_documents[file], PositionOf(file, offset), replacesFiles: true);
        return (answer.Value?.Placeholder, answer.Refusal);
    }

    public (WorkspaceEdit? Edit, string? Refusal) Rename(int file, int offset, string newName)
    {
        var answer = _workspace.Rename(_documents[file], PositionOf(file, offset), newName, replacesFiles: true);
        return (answer.Value, answer.Refusal);
    }

    /// <summary>Find All References there: each place, by file and offset, and the message that says the list is not complete.</summary>
    public (IReadOnlyList<(int File, int Offset)> Places, string? Incomplete) References(int file, int offset)
    {
        var (locations, incomplete) = _workspace.References(_documents[file], PositionOf(file, offset), includeDeclaration: true);
        return ([.. locations.Select(PlaceOf)], incomplete);
    }

    /// <summary>Go to Definition there: each place, by file and offset.</summary>
    public IEnumerable<(int File, int Offset)> Definitions(int file, int offset)
        => _workspace.Definitions(_documents[file], PositionOf(file, offset))
            .Select(link => PlaceOf(new Location { Uri = link.TargetUri, Range = link.TargetSelectionRange }));

    private (int File, int Offset) PlaceOf(Location location)
        => FileOf(location.Uri) is >= 0 and var file
            ? (file, Texts[file].OffsetOf(new SourcePosition(location.Range.Start.Line, location.Range.Start.Character)))
            : (-1, -1);

    /// <summary>
    /// The program with an edit applied as a client applies it: its changes in their order, each at the positions the ones before it left.
    /// </summary>
    /// <param name="edit">The edit.</param>
    /// <param name="confirmed">Whether what the client is asked to confirm is applied too.</param>
    /// <param name="newName">The new name, which a project that is renamed gets.</param>
    /// <exception cref="InvalidOperationException">The edit does not apply: it is of a document the program does not have, or edits overlap.</exception>
    public RenamedProgram Apply(WorkspaceEdit edit, bool confirmed, string newName)
    {
        var files = _program.Files.ToList();
        var byPath = new Dictionary<string, int>(_byPath, StringComparer.OrdinalIgnoreCase);
        var edits = new List<ProofEdit>();
        var steps = new List<(int File, List<(int Start, int End, int Length)> Edits)>();
        var staged = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        string? renamedRoot = null;
        foreach (var change in edit.DocumentChanges ?? throw new InvalidOperationException("the edit has no document changes"))
        {
            if (change.IsRenameFile)
            {
                var (from, to) = (PathOf(change.RenameFile!.OldUri.ToUri()), PathOf(change.RenameFile.NewUri.ToUri()));
                if (byPath.Remove(from, out var moved))
                {
                    byPath[to] = moved;
                    files[moved] = files[moved] with { RelativePath = Path.GetRelativePath(files[moved].Root, to) };
                }
                else if (StagedFiles.IsStaged(from))
                {
                    var owner = files.FindIndex(file => !file.Companion.IsEmpty
                        && FormDesigner.CompanionPathOf(Path.GetFullPath(Path.Combine(file.Root, file.RelativePath)), file.Source) is { } companion
                        && WorkspacePaths.Same(companion, to));
                    if (owner < 0)
                    {
                        throw new InvalidOperationException($"no form of the program has {Path.GetFileName(to)}");
                    }

                    files[owner] = files[owner] with { Companion = _files.File.ReadAllBytes(from) };
                }

                continue;
            }

            if (!change.IsTextDocumentEdit)
            {
                continue;
            }

            var document = change.TextDocumentEdit!;
            var path = PathOf(document.TextDocument.Uri.ToUri());
            if (!byPath.TryGetValue(path, out var id))
            {
                if (Path.GetFileName(path).Equals(ProjectFile.FileName, StringComparison.OrdinalIgnoreCase))
                {
                    renamedRoot = Path.GetDirectoryName(path);
                    continue;
                }

                throw new InvalidOperationException($"the edit is of {Path.GetFileName(path)}, which the program does not have");
            }

            var text = new WrittenText(id, files[id].Source);
            var inText = new List<(int Start, int End, int Length)>();
            var written = new System.Text.StringBuilder(files[id].Source);
            foreach (var one in document.Edits.OrderByDescending(each => each.Range.Start.Line).ThenByDescending(each => each.Range.Start.Character))
            {
                var confirmation = one is not AnnotatedTextEdit annotated ? EditConfirmation.None
                    : annotated.AnnotationId == RenameWorkspace.InString ? EditConfirmation.InString
                    : EditConfirmation.LateBound;
                var start = text.OffsetOf(new SourcePosition(one.Range.Start.Line, one.Range.Start.Character));
                var end = text.OffsetOf(new SourcePosition(one.Range.End.Line, one.Range.End.Character));
                edits.Add(new ProofEdit(id, start, end, one.NewText, confirmation));
                if (confirmation != EditConfirmation.None && !confirmed)
                {
                    continue;
                }

                if (inText.Count > 0 && inText[^1].Start < end)
                {
                    throw new InvalidOperationException($"two edits of {files[id].RelativePath} overlap at {text.PositionOf(start)}");
                }

                _ = written.Remove(start, end - start).Insert(start, one.NewText);
                inText.Add((start, end, one.NewText.Length));
            }

            inText.Reverse();
            steps.Add((id, inText));
            files[id] = files[id] with { Source = written.ToString() };
        }

        return new RenamedProgram(_program.With(files, renamedRoot, renamedRoot is null ? null : newName), edits, steps);
    }
}
