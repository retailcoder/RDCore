using RDCore.Runtime.Composer;
using RDCore.SDK.Server.Configuration;
using RDCore.SDK.Workspace;
using System.IO.Abstractions;
using System.IO.Abstractions.TestingHelpers;
using System.Text.Json;

namespace RDCore.Tests.LanguageServer.RenameProof;

/// <summary>
/// A file of a program that is renamed in memory: its text, and the binary file its designer names.
/// </summary>
internal sealed record class ProofFile(int Id, string Root, string RelativePath, string Source, ReadOnlyMemory<byte> Companion, DocClassType? Super);

/// <summary>
/// A project, with the projects it references, held in memory: what a rename is applied to, and what is compiled before and after it.
/// </summary>
internal sealed class ProofProgram
{
    public ProofProgram(string name, ProgramWorkspace workspace, SdkWorkspaceOptions settings)
    {
        Name = name;
        Workspace = workspace;
        Settings = settings;
        Workspaces = [workspace, .. workspace.ReferencedAtAnyDepth.Select(each => each.Workspace)];

        var files = new List<ProofFile>();
        foreach (var each in Workspaces)
        {
            for (var index = 0; index < each.Modules.Count; index++)
            {
                var module = each.Modules[index];
                files.Add(new ProofFile(files.Count, each.Root, module.RelativePath, module.Source, module.Companion, each.Project.Modules[index].Super));
            }
        }

        Files = files;
    }

    public string Name { get; }

    public ProgramWorkspace Workspace { get; }

    public SdkWorkspaceOptions Settings { get; }

    /// <summary>The project, then each project it references at any depth.</summary>
    public IReadOnlyList<ProgramWorkspace> Workspaces { get; }

    /// <summary>The files of every project, each at the index of its <see cref="ProofFile.Id"/>.</summary>
    public IReadOnlyList<ProofFile> Files { get; }

    /// <summary>
    /// The same program with other files at the same ids. The project whose root is <paramref name="renamedRoot"/> is named <paramref name="projectName"/>.
    /// </summary>
    public ProofProgram With(IReadOnlyList<ProofFile> files, string? renamedRoot = null, string? projectName = null)
    {
        var byPlace = Files.ToDictionary(file => (file.Root, file.RelativePath), file => files[file.Id]);
        return new ProofProgram(Name, Rebuilt(Workspace), Settings);

        bool IsRenamed(ProgramWorkspace workspace) => projectName is not null && renamedRoot is not null && WorkspacePaths.Same(workspace.Root, renamedRoot);

        ProgramWorkspace Rebuilt(ProgramWorkspace workspace)
        {
            var modules = new List<ProgramWorkspaceModule>();
            foreach (var module in workspace.Modules)
            {
                var file = byPlace[(workspace.Root, module.RelativePath)];
                if (ReferenceEquals(file.Source, module.Source) && file.RelativePath == module.RelativePath && file.Companion.Equals(module.Companion))
                {
                    modules.Add(module);
                    continue;
                }

                var declared = ModuleKinds.ModulesOf(new RDCoreModule { RelativeUri = file.RelativePath, Super = file.Super }, file.Source, Settings);
                modules.Add(new ProgramWorkspaceModule(declared[0].Name, declared[0].Kind, file.RelativePath, file.Source, file.Companion, module.CompanionProblem)
                {
                    Declared = declared,
                });
            }

            return workspace with
            {
                Project = workspace.Project with
                {
                    Name = IsRenamed(workspace) ? projectName! : workspace.Project.Name,
                    Modules =
                    [
                        .. workspace.Project.Modules.Zip(modules, (listed, module) => new RDCoreModule { RelativeUri = module.RelativePath, Super = listed.Super }),
                    ],
                },
                Modules = modules,
                ReferencedProjects =
                [
                    .. workspace.ReferencedProjects.Select(each => each with
                    {
                        Name = IsRenamed(each.Workspace) ? projectName! : each.Name,
                        Workspace = Rebuilt(each.Workspace),
                    }),
                ],
            };
        }
    }

    /// <summary>A project of the disk, which is read and never written.</summary>
    public static async Task<ProofProgram> ReadAsync(string folder)
    {
        var fileSystem = new FileSystem();
        var settings = new SdkWorkspaceOptions();
        var workspace = await ProgramWorkspace.LoadAsync(fileSystem, TestProjectFileLoader.Of(fileSystem), folder, workspace: settings);
        return new ProofProgram(workspace.Project.Name, workspace, settings);
    }

    /// <summary>The folder of the projects a test writes. Only their project files are on the disk, where the rename of a project reads them.</summary>
    public static string WrittenRoot { get; } = Path.Combine(Path.GetTempPath(), "rdcore-rename-proof");

    /// <summary>A project written by a test, and the projects it references: the first is the one the server runs.</summary>
    public static async Task<ProofProgram> WrittenAsync(SmallProgram program)
    {
        var root = WrittenRoot;
        var fileSystem = new MockFileSystem();
        foreach (var project in program.Projects)
        {
            var folder = Path.Combine(root, project.Name);
            fileSystem.AddDirectory(folder);
            foreach (var (file, text) in project.Files)
            {
                fileSystem.AddFile(Path.Combine(folder, file), new MockFileData(text));
            }

            foreach (var (file, bytes) in project.Companions)
            {
                fileSystem.AddFile(Path.Combine(folder, file), new MockFileData(bytes));
            }

            var projectFile = JsonSerializer.Serialize(new
            {
                Version = "1.3",
                ProjectInfo = new
                {
                    project.Name,
                    Modules = project.Files.Select(file => new { RelativeUri = file.File }).ToArray(),
                    References = project.References.Select(reference => new
                    {
                        Name = reference,
                        IsProject = program.Projects.Any(other => other.Name == reference),
                    }).ToArray(),
                    PrecompilerConstants = project.Constants,
                },
            });
            fileSystem.AddFile(Path.Combine(folder, ProjectFile.FileName), new MockFileData(projectFile));
            _ = Directory.CreateDirectory(folder);
            await File.WriteAllTextAsync(Path.Combine(folder, ProjectFile.FileName), projectFile);
        }

        // the projects are in one workspace: a reference to a project is found among the folders it loads.
        if (program.Projects.Count > 1)
        {
            fileSystem.AddFile(Path.Combine(root, WorkspaceFile.FileName),
                new MockFileData(JsonSerializer.Serialize(new { Folders = program.Projects.Select(project => project.Name).ToArray() })));
        }

        var settings = new SdkWorkspaceOptions { FileLevelStatements = program.HasBlocks };
        var workspace = await ProgramWorkspace.LoadAsync(
            fileSystem, TestProjectFileLoader.Of(fileSystem), Path.Combine(root, program.Projects[0].Name), workspace: settings);
        return new ProofProgram(program.Name, workspace, settings);
    }
}

/// <summary>A project of a small program.</summary>
internal sealed record class SmallProject(string Name, params (string File, string Text)[] Files)
{
    public IReadOnlyList<string> References { get; init; } = [];

    public IReadOnlyDictionary<string, string> Constants { get; init; } = new Dictionary<string, string>();

    public IReadOnlyList<(string File, byte[] Bytes)> Companions { get; init; } = [];
}

/// <summary>
/// A program written for one construct. The card is the one that says the construct is renamed wrong, when there is one.
/// </summary>
internal sealed record class SmallProgram(string Name, params IReadOnlyList<SmallProject> Projects)
{
    public string? Card { get; init; }

    public bool HasBlocks { get; init; }

    /// <summary>Names that are renamed to a name the program may have, which the server may refuse.</summary>
    public IReadOnlyList<(string Name, string NewName)> Chosen { get; init; } = [];
}
