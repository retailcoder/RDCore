using System.Diagnostics;
using System.Globalization;

namespace RDCore.Tests.Cli;

/// <summary>
/// The .NET processes a program runs in: its own, and each one started from it, with the assemblies each loaded.
/// </summary>
internal sealed class RecordedProcesses : IDisposable
{
    private readonly DirectoryInfo _folder = Directory.CreateTempSubdirectory("rdcore-processes-");

    /// <summary>
    /// Has <paramref name="start"/>'s process, and each one started from it, recorded from its start.
    /// </summary>
    public void Record(ProcessStartInfo start)
    {
        start.Environment["DOTNET_STARTUP_HOOKS"] = typeof(StartupHook).Assembly.Location;
        start.Environment["RDCORE_TESTS_RECORDED_PROCESSES"] = _folder.FullName;
    }

    /// <summary>
    /// The ids of the processes that started.
    /// </summary>
    public int[] Ids => [.. _folder.EnumerateFiles().Select(file => int.Parse(Path.GetFileNameWithoutExtension(file.Name), CultureInfo.InvariantCulture))];

    /// <summary>
    /// The names of the assemblies a process loaded, once it has ended.
    /// </summary>
    public string[] LoadedBy(int process) => File.ReadAllLines(Path.Combine(_folder.FullName, $"{process}.txt"));

    public void Dispose()
    {
        try
        {
            _folder.Delete(recursive: true);
        }
        catch (Exception exception) when (exception is IOException or UnauthorizedAccessException)
        {
            // the folder is a temporary one, which a process that is still ending holds.
        }
    }
}
