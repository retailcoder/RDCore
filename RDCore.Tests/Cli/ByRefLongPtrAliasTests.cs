using RDCore.Runtime.Compiled;
using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Runtime.Abstract.Execution;

namespace RDCore.Tests.Cli;

/// <summary>
/// A <c>LongPtr</c> is an alias of <c>LongLong</c> in a 64-bit environment and of <c>Long</c> in a 32-bit one (<strong>MS-VBAL §2.2</strong>), so a variable
/// declared as either name is one a <c>ByRef</c> parameter declared as the other is a second name for (<strong>MS-VBAL §5.3.1.11</strong>), in both engines,
/// and a variable of any other type is a mismatch.
/// </summary>
/// <remarks>
/// Each variable is 41, and the procedure given it adds 1: 42 is a variable passed by reference, 41 a copy. Observed in Excel (64-bit) for a variable, an
/// element of an array, a field of a record, a call bound late, and a mismatch between a <c>Long</c> and a <c>LongPtr</c>. The rows of an event, of
/// <c>CallByName</c>, of a <c>Variant</c> and of a 32-bit environment follow from MS-VBAL §2.2.
/// </remarks>
[TestClass]
[TestCategory("MS-VBAL 5.3.1.11 Procedure Invocation Argument Processing")]
public sealed class ByRefLongPtrAliasTests
{
    private static string Program(params string[] lines) => string.Join("\r\n", ["Attribute VB_Name = \"Program\"", "Option Explicit", .. lines, ""]);

    private static string Bump(string parameter) => $"Private Sub Bump(ByRef p As {parameter})\r\n    p = p + 1\r\nEnd Sub";

    // what the program printed, or the error it ended with; and what was compiled of it.
    private static async Task<(string Printed, IReadOnlyDictionary<string, CompilationResult> Compiled)> RunAsync(
        VBExecutionEngine engine, bool is64Bit, string program, IReadOnlyList<(string Name, string Source)> classes)
    {
        (string Printed, IReadOnlyDictionary<string, CompilationResult> Compiled) made = (string.Empty, new Dictionary<string, CompilationResult>());
        await ModuleWorkspace.InspectAsync(classes, program, (provider, run, _) =>
        {
            made = (run.Outcome is ExecutionOutcome.Completed
                ? string.Join(" | ", run.Output.Select(line => line.Trim()))
                : $"{run.Outcome} {run.ErrorNumber} {run.ErrorMessage}", CompiledExecutionTests.ByName(provider));
            return Task.CompletedTask;
        }, engine: engine, environment: profile => profile with { Is64Bit = is64Bit });
        return made;
    }

    // the program printing the same in both engines, each named in what is compared, so that a failure says which one differs; and each procedure named
    // compiled when the compiled engine runs it.
    private static async Task AssertPrintsAsync(string expected, bool is64Bit, string program, IReadOnlyList<(string Name, string Source)>? classes = null,
        params string[] compiled)
    {
        CompiledExecutionTests.RequirePayloads();
        var interpreted = await RunAsync(VBExecutionEngine.Interpreter, is64Bit, program, classes ?? []);
        var run = await RunAsync(VBExecutionEngine.Compiled, is64Bit, program, classes ?? []);

        Assert.AreEqual($"interpreter: {expected}; compiled: {expected}", $"interpreter: {interpreted.Printed}; compiled: {run.Printed}");
        foreach (var name in compiled)
        {
            Assert.IsTrue(run.Compiled.TryGetValue(name, out var result) && result.Body is not null, $"{name} is compiled");
        }
    }

    // both procedures are compiled in the compiled engine, whose call shares the variable's cell by its kind.
    [TestMethod]
    [DataRow(true, "LongLong", "LongPtr", DisplayName = "64-bit, a LongLong to a LongPtr")]
    [DataRow(true, "LongPtr", "LongLong", DisplayName = "64-bit, a LongPtr to a LongLong")]
    [DataRow(false, "Long", "LongPtr", DisplayName = "32-bit, a Long to a LongPtr")]
    [DataRow(false, "LongPtr", "Long", DisplayName = "32-bit, a LongPtr to a Long")]
    public async Task AVariable_GivenToAParameterOfTheOtherName_IsTheVariable(bool is64Bit, string variable, string parameter)
        => await AssertPrintsAsync("42", is64Bit, Program(
            Bump(parameter),
            $"Private Function Bumped() As {variable}",
            $"    Dim v As {variable}",
            "    v = 41",
            "    Bump v",
            "    Bumped = v",
            "End Function",
            "Public Sub Main()",
            "    Debug.Print Bumped()",
            "End Sub"), null, "Bump", "Bumped");

    // the one variable is of the same type and width under both names, and the caller's is still one that its own declared type is read and written as.
    [TestMethod]
    [DataRow(true, "LongLong", "LongPtr", "LongLong 20 8", DisplayName = "64-bit, a LongLong to a LongPtr")]
    [DataRow(true, "LongPtr", "LongLong", "LongLong 20 8", DisplayName = "64-bit, a LongPtr to a LongLong")]
    [DataRow(false, "Long", "LongPtr", "Long 3 4", DisplayName = "32-bit, a Long to a LongPtr")]
    [DataRow(false, "LongPtr", "Long", "Long 3 4", DisplayName = "32-bit, a LongPtr to a Long")]
    public async Task BothNames_SayTheSameOfTheVariable(bool is64Bit, string variable, string parameter, string type)
        => await AssertPrintsAsync($"41 {type} | 42 {type} | 42 {type} | 84 {type}", is64Bit, Program(
            $"Private Sub Change(ByRef p As {parameter})",
            "    Debug.Print p & \" \" & TypeName(p) & \" \" & VarType(p) & \" \" & LenB(p)",
            "    p = p + 1",
            "    Debug.Print p & \" \" & TypeName(p) & \" \" & VarType(p) & \" \" & LenB(p)",
            "End Sub",
            "Public Sub Main()",
            $"    Dim v As {variable}",
            "    v = 41",
            "    Change v",
            "    Debug.Print v & \" \" & TypeName(v) & \" \" & VarType(v) & \" \" & LenB(v)",
            "    v = v * 2",
            "    Debug.Print v & \" \" & TypeName(v) & \" \" & VarType(v) & \" \" & LenB(v)",
            "End Sub"));

    // the parameter is where the variable is, and is still the variable once its address is taken; it counts a loop as the variable would.
    [TestMethod]
    [DataRow(true, "LongLong", "LongPtr", DisplayName = "64-bit, a LongLong to a LongPtr")]
    [DataRow(true, "LongPtr", "LongLong", DisplayName = "64-bit, a LongPtr to a LongLong")]
    [DataRow(false, "Long", "LongPtr", DisplayName = "32-bit, a Long to a LongPtr")]
    [DataRow(false, "LongPtr", "Long", DisplayName = "32-bit, a LongPtr to a Long")]
    public async Task TheParameter_IsAtTheVariablesAddress_AndCountsALoopInIt(bool is64Bit, string variable, string parameter)
        => await AssertPrintsAsync("True | 4", is64Bit, Program(
            "Private At As LongPtr",
            $"Private Sub Count(ByRef p As {parameter})",
            "    Debug.Print VarPtr(p) = At",
            "    For p = 1 To 3",
            "    Next",
            "End Sub",
            "Public Sub Main()",
            $"    Dim v As {variable}",
            "    At = VarPtr(v)",
            "    Count v",
            "    Debug.Print v",
            "End Sub"));

    // passed on by reference, to a parameter of the first name and to a Variant, it is still the first caller's variable.
    [TestMethod]
    [DataRow(true, "LongLong", "LongPtr", "LongLong", DisplayName = "64-bit, a LongLong to a LongPtr")]
    [DataRow(true, "LongPtr", "LongLong", "LongLong", DisplayName = "64-bit, a LongPtr to a LongLong")]
    [DataRow(false, "Long", "LongPtr", "Long", DisplayName = "32-bit, a Long to a LongPtr")]
    [DataRow(false, "LongPtr", "Long", "Long", DisplayName = "32-bit, a LongPtr to a Long")]
    public async Task TheParameter_PassedOn_IsStillTheCallersVariable(bool is64Bit, string variable, string parameter, string type)
        => await AssertPrintsAsync($"{type} | 44", is64Bit, Program(
            $"Private Sub Outer(ByRef p As {parameter})",
            "    p = p + 1",
            "    Inner p",
            "    Held p",
            "End Sub",
            $"Private Sub Inner(ByRef q As {variable})",
            "    q = q + 1",
            "End Sub",
            "Private Sub Held(ByRef w As Variant)",
            "    w = w + 1",
            "    Debug.Print TypeName(w)",
            "End Sub",
            "Public Sub Main()",
            $"    Dim v As {variable}",
            "    v = 41",
            "    Outer v",
            "    Debug.Print v",
            "End Sub"));

    // an element of an array, a field of a record, an element of an array field, and a module variable; and nothing beside them is written.
    [TestMethod]
    [DataRow(true, "LongLong", "LongPtr", DisplayName = "64-bit, a LongLong to a LongPtr")]
    [DataRow(true, "LongPtr", "LongLong", DisplayName = "64-bit, a LongPtr to a LongLong")]
    [DataRow(false, "Long", "LongPtr", DisplayName = "32-bit, a Long to a LongPtr")]
    [DataRow(false, "LongPtr", "Long", DisplayName = "32-bit, a LongPtr to a Long")]
    public async Task AnElementAFieldAndAModuleVariable_AreGivenWhereTheyAre(bool is64Bit, string variable, string parameter)
        => await AssertPrintsAsync("0 42 0 | 0 42 0 42 0 0 | 42", is64Bit, Program(
            "Private Type TPlaces",
            $"    Before As {variable}",
            $"    F As {variable}",
            $"    G(0 To 2) As {variable}",
            $"    After As {variable}",
            "End Type",
            $"Private Kept As {variable}",
            Bump(parameter),
            "Public Sub Main()",
            $"    Dim a(0 To 2) As {variable}, x As TPlaces",
            "    a(1) = 41",
            "    Bump a(1)",
            "    Debug.Print a(0) & \" \" & a(1) & \" \" & a(2)",
            "    x.F = 41",
            "    x.G(1) = 41",
            "    Bump x.F",
            "    Bump x.G(1)",
            "    Debug.Print x.Before & \" \" & x.F & \" \" & x.G(0) & \" \" & x.G(1) & \" \" & x.G(2) & \" \" & x.After",
            "    Kept = 41",
            "    Bump Kept",
            "    Debug.Print Kept",
            "End Sub"));

    private static (string Name, string Source)[] Bumper(string parameter)
        =>
        [
            ("Bumper", ModuleWorkspace.ClassModule("Bumper", "Option Explicit",
                $"Public Sub Bump(ByRef p As {parameter})", "    p = p + 1", "End Sub",
                $"Public Sub BumpFirst(ByRef a() As {parameter})", "    a(0) = a(0) + 1", "End Sub")),
        ];

    // a call through an Object, whose arguments are matched to the parameters when it is made: a variable, and a whole array.
    [TestMethod]
    [DataRow(true, "LongLong", "LongPtr", DisplayName = "64-bit, a LongLong to a LongPtr")]
    [DataRow(true, "LongPtr", "LongLong", DisplayName = "64-bit, a LongPtr to a LongLong")]
    [DataRow(false, "Long", "LongPtr", DisplayName = "32-bit, a Long to a LongPtr")]
    [DataRow(false, "LongPtr", "Long", DisplayName = "32-bit, a LongPtr to a Long")]
    public async Task AVariableAndAnArray_GivenLateBound_AreGivenByReference(bool is64Bit, string variable, string parameter)
        => await AssertPrintsAsync("42 | 42", is64Bit, Program(
            "Public Sub Main()",
            $"    Dim o As Object, v As {variable}, a() As {variable}",
            "    Set o = New Bumper",
            "    v = 41",
            "    o.Bump v",
            "    Debug.Print v",
            "    ReDim a(0 To 1)",
            "    a(0) = 41",
            "    o.BumpFirst a",
            "    Debug.Print a(0)",
            "End Sub"), Bumper(parameter));

    // CallByName gives the variable as a call bound late does.
    [TestMethod]
    [DataRow(true, "LongLong", "LongPtr", DisplayName = "64-bit, a LongLong to a LongPtr")]
    [DataRow(true, "LongPtr", "LongLong", DisplayName = "64-bit, a LongPtr to a LongLong")]
    [DataRow(false, "Long", "LongPtr", DisplayName = "32-bit, a Long to a LongPtr")]
    [DataRow(false, "LongPtr", "Long", DisplayName = "32-bit, a LongPtr to a Long")]
    public async Task AVariable_GivenByCallByName_IsTheVariable(bool is64Bit, string variable, string parameter)
        => await AssertPrintsAsync("42", is64Bit, Program(
            "Public Sub Main()",
            $"    Dim b As New Bumper, v As {variable}",
            "    v = 41",
            "    CallByName b, \"Bump\", VbMethod, v",
            "    Debug.Print v",
            "End Sub"), Bumper(parameter));

    // a RaiseEvent gives the event's parameter the variable.
    [TestMethod]
    [DataRow(true, "LongLong", "LongPtr", DisplayName = "64-bit, a LongLong to a LongPtr")]
    [DataRow(true, "LongPtr", "LongLong", DisplayName = "64-bit, a LongPtr to a LongLong")]
    [DataRow(false, "Long", "LongPtr", DisplayName = "32-bit, a Long to a LongPtr")]
    [DataRow(false, "LongPtr", "Long", DisplayName = "32-bit, a LongPtr to a Long")]
    public async Task AVariable_RaisedToAnEventParameterOfTheOtherName_IsTheVariable(bool is64Bit, string variable, string parameter)
        => await AssertPrintsAsync("42", is64Bit, Program(
            "Public Sub Main()",
            "    Dim l As New Listener",
            "    l.Go",
            "End Sub"),
            [
                ("Widget", ModuleWorkspace.ClassModule("Widget", "Option Explicit", $"Public Event Changed(ByRef n As {parameter})",
                    "Public Sub Fire()", $"    Dim v As {variable}", "    v = 41", "    RaiseEvent Changed(v)", "    Debug.Print v", "End Sub")),
                ("Listener", ModuleWorkspace.ClassModule("Listener", "Option Explicit", "Private WithEvents w As Widget",
                    "Public Sub Go()", "    Set w = New Widget", "    w.Fire", "End Sub",
                    $"Private Sub w_Changed(ByRef n As {parameter})", "    n = n + 1", "End Sub")),
            ]);

    // a control, which the alias has no part in: what is in parentheses, or computed, is a value the parameter is given a copy of (MS-VBAL §5.6.6).
    [TestMethod]
    [DataRow(true, "LongLong", "LongPtr", DisplayName = "64-bit, a LongLong to a LongPtr")]
    [DataRow(false, "Long", "LongPtr", DisplayName = "32-bit, a Long to a LongPtr")]
    public async Task AValueOfTheVariable_IsACopy(bool is64Bit, string variable, string parameter)
        => await AssertPrintsAsync("41", is64Bit, Program(
            Bump(parameter),
            "Public Sub Main()",
            $"    Dim v As {variable}",
            "    v = 41",
            "    Bump (v)",
            "    Bump v + 0",
            "    Debug.Print v",
            "End Sub"));

    // an Enum is the declared type Long (MS-VBAL §5.2.3.4). The Long parameter is a control, which the alias has no part in; a 32-bit
    // LongPtr is a Long.
    [TestMethod]
    [DataRow(true, "Long", DisplayName = "64-bit, to a Long")]
    [DataRow(false, "LongPtr", DisplayName = "32-bit, to a LongPtr")]
    public async Task AVariableOfAnEnum_IsGivenAsTheLongItIs(bool is64Bit, string parameter)
        => await AssertPrintsAsync("42", is64Bit, Program(
            "Private Enum Colour",
            "    Red = 41",
            "End Enum",
            Bump(parameter),
            "Public Sub Main()",
            "    Dim v As Colour",
            "    v = Red",
            "    Bump v",
            "    Debug.Print v",
            "End Sub"));

    // a variable of a type the parameter's name does not stand for in the environment. The last row of each environment is a control, with no LongPtr in it.
    [TestMethod]
    [DataRow(true, "Long", "LongPtr", DisplayName = "64-bit, a Long to a LongPtr")]
    [DataRow(true, "LongPtr", "Long", DisplayName = "64-bit, a LongPtr to a Long")]
    [DataRow(true, "Variant", "LongPtr", DisplayName = "64-bit, a Variant to a LongPtr")]
    [DataRow(true, "LongLong", "Long", DisplayName = "64-bit, a LongLong to a Long")]
    [DataRow(false, "Integer", "LongPtr", DisplayName = "32-bit, an Integer to a LongPtr")]
    [DataRow(false, "LongPtr", "Integer", DisplayName = "32-bit, a LongPtr to an Integer")]
    [DataRow(false, "Integer", "Long", DisplayName = "32-bit, an Integer to a Long")]
    public async Task AVariableOfAnotherType_IsAByRefArgumentTypeMismatch(bool is64Bit, string variable, string parameter)
    {
        var errors = await ModuleWorkspace.LoadErrorsAsync([], Program(
            Bump(parameter),
            "Public Sub Main()",
            $"    Dim v As {variable}",
            "    Bump v",
            "End Sub"), profile => profile with { Is64Bit = is64Bit });

        StringAssert.Contains(string.Join(" | ", errors), "ByRef argument type mismatch");
    }
}
