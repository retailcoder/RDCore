using System.Text;

/// <summary>
/// What .NET runs before the <c>Main</c> of each process a test starts with <see cref="RDCore.Tests.Cli.RecordedProcesses"/>: it writes the assemblies the
/// process loads to a file of its own.
/// </summary>
// the name, the absence of a namespace and Initialize are the runtime's (DOTNET_STARTUP_HOOKS). It uses the class library only: the other assemblies of the
// tests are not to be loaded in the process it records.
internal static class StartupHook
{
    public static void Initialize()
    {
        if (Environment.GetEnvironmentVariable("RDCORE_TESTS_RECORDED_PROCESSES") is not { Length: > 0 } folder)
        {
            return;
        }

        var file = new FileStream(Path.Combine(folder, $"{Environment.ProcessId}.txt"), FileMode.Append, FileAccess.Write, FileShare.ReadWrite, bufferSize: 0);
        AppDomain.CurrentDomain.AssemblyLoad += (_, loaded) => Write(file, loaded.LoadedAssembly.GetName().Name);
        foreach (var assembly in AppDomain.CurrentDomain.GetAssemblies())
        {
            Write(file, assembly.GetName().Name);
        }
    }

    private static void Write(FileStream file, string? name)
    {
        var line = Encoding.UTF8.GetBytes($"{name}\n");
        lock (file)
        {
            file.Write(line);
        }
    }
}
