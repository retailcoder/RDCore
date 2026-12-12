using RDCore.External.Native;
using RDCore.Runtime.Support.Host;
using RDCore.SDK.Server.Configuration;
using RDCore.Tests.Runtime.Libraries;
using System.Globalization;
using static RDCore.Tests.Cli.ModuleWorkspace;

namespace RDCore.Tests.Cli;

/// <summary>
/// A <c>Declare</c> of a library the execution policy trusts is called in the process that runs the program, where the host allows it and the program's
/// profile has that process's bitness; any other is called in the external host. These call the C library of the platform they run on.
/// </summary>
[TestClass]
[TestCategory("MS-VBAL 5.2.3.5 External Procedure Declaration")]
public sealed class DeclareInProcessTests
{
    // the C library as a Lib string names it, and the function of it that says which process called it.
    private static string CLibrary => OperatingSystem.IsWindows() ? "msvcrt" : OperatingSystem.IsMacOS() ? "libc.dylib" : "libc.so.6";

    private static string EntryPoint => OperatingSystem.IsWindows() ? "_getpid" : "getpid";

    private static string Program => "Attribute VB_Name = \"Program\"\r\n" + string.Join("\r\n",
        $"Private Declare PtrSafe Function ProcessId Lib \"{CLibrary}\" Alias \"{EntryPoint}\" () As Long",
        "Public Sub Main()",
        "Debug.Print ProcessId",
        "Debug.Print ProcessId",
        "End Sub") + "\r\n";

    // the program run with the machine's external host, and an in-process service where the host allows one.
    private static Task<string[]> Run(SdkLibraryImportsRuleOptions imports, bool hostAllows = true, bool otherBitness = false)
    {
        var world = MachineExternal.World;
        var libraries = new WorkspaceLibraries([], new InMemoryLibrarySource(),
            Outside: hostAllows ? world with { InProcessLibraries = new NativeCallService(UnsupportedNativePlatform.Instance) } : world);
        return RunAsync(Program, libraries, profile => profile with
        {
            Is64Bit = Environment.Is64BitProcess != otherBitness,
            Policy = new SdkExecutionPolicyOptions { LibraryImports = imports }.ToPolicy(),
        });
    }

    private static int[] ProcessIds(IEnumerable<string> output)
        => [.. output.Where(line => int.TryParse(line, NumberStyles.Integer, CultureInfo.InvariantCulture, out _))
            .Select(line => int.Parse(line, CultureInfo.InvariantCulture))];

    [TestMethod]
    public async Task ALibraryThePolicyTrusts_IsCalledInTheProcessThatRunsTheProgram()
    {
        var output = await Run(new() { TrustedLibraries = [CLibrary] });

        CollectionAssert.AreEqual(new[] { Environment.ProcessId, Environment.ProcessId }, ProcessIds(output));
        Assert.HasCount(2, output, "nothing is said of a library that runs where it is trusted to");
    }

    [TestMethod]
    public async Task ALibraryThePolicyDoesNotTrust_IsCalledInTheExternalHost()
    {
        var output = await Run(new());

        Assert.HasCount(2, ProcessIds(output));
        Assert.IsFalse(ProcessIds(output).Contains(Environment.ProcessId));
    }

    [TestMethod]
    public async Task AFunctionThePolicyWithdraws_FromALibraryItTrusts_IsCalledInTheExternalHost()
    {
        var output = await Run(new() { TrustedLibraries = [CLibrary], UntrustedFunctions = [$"{CLibrary}!{EntryPoint}"] });

        Assert.HasCount(2, ProcessIds(output));
        Assert.IsFalse(ProcessIds(output).Contains(Environment.ProcessId));
    }

    // no host allows it yet: a grant alone changes nothing.
    [TestMethod]
    public async Task ALibraryThePolicyTrusts_WhereTheHostAllowsNoneInProcess_IsCalledInTheExternalHost()
    {
        var output = await Run(new() { TrustedLibraries = [CLibrary] }, hostAllows: false);

        Assert.HasCount(2, ProcessIds(output));
        Assert.IsFalse(ProcessIds(output).Contains(Environment.ProcessId));
    }

    // a program written for the other bitness declares its handles another width: it keeps the external host, and is told so once, however many calls.
    [TestMethod]
    [TestCategory(TestCategories.Slow)]
    public async Task ALibraryThePolicyTrusts_ForAProfileOfTheOtherBitness_IsCalledInTheExternalHost_AndSaidOnce()
    {
        var output = await Run(new() { TrustedLibraries = [CLibrary] }, otherBitness: true);

        Assert.HasCount(2, ProcessIds(output));
        Assert.IsFalse(ProcessIds(output).Contains(Environment.ProcessId));
        var said = output.Where(line => !int.TryParse(line, NumberStyles.Integer, CultureInfo.InvariantCulture, out _)).ToArray();
        Assert.HasCount(1, said, string.Join("; ", output));
        StringAssert.Contains(said[0], CLibrary);
    }
}
