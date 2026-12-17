using NSubstitute;
using RDCore.Runtime.Compiled;
using RDCore.Runtime.Execution;
using RDCore.Runtime.Semantics;
using RDCore.Runtime.Support.Host;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Model.Symbols.Abstract;
using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Runtime.Abstract.Execution;
using static RDCore.Tests.Cli.CompiledDirectCallTests;

namespace RDCore.Tests.Cli;

/// <summary>
/// A call of a plain procedure (<c>ProcedureAnalysis.IsPlain</c>) makes no activation unless it is handed to the interpreter: an error, a break and what the
/// interpreter evaluates are then what they are when the interpreter makes the call, with what the procedure did until there.
/// </summary>
[TestClass]
public sealed class CompiledPlainCallTests
{
    // a cap on a hang, not a budget.
    private static readonly TimeSpan Patience = TimeSpan.FromMinutes(5);

    private const string Procedures = """
        Private Function Add(ByVal A As Long, ByVal B As Long) As Long
            Add = A + B
        End Function
        Private Sub Increment(ByRef N As Long)
            N = N + 1
        End Sub
        Private Function Both(ByRef A As Long, ByRef B As Long) As Long
            A = A + 1
            B = B * 2
            Both = A + B
        End Function
        Private Function WriteThenDivide(ByRef A As Long, ByVal D As Long) As Long
        10  A = A + 100
        20  WriteThenDivide = 9
        30  WriteThenDivide = A \ D
        40  A = -1
        End Function
        Private Function SumOf(ByRef Seen As Long, ByVal N As Integer, ByVal Each As Integer) As Integer
            Dim I As Integer, J As Integer
            For I = 1 To N
                For J = N To 1 Step -1
                    Seen = Seen + 1
                    If J = 2 Then Exit For
                Next
                SumOf = SumOf + Each
            Next
        End Function
        Private Function Pick(ByVal N As Long, ByVal D As Long) As Long
            Select Case N
                Case 1: Pick = 10
                Case 2 To 4: Pick = 20
                Case 10 \ D: Pick = 40
                Case Else: Pick = -1
            End Select
            Pick = Pick + D \ D
        End Function
        Private Function Half(ByVal X As Long) As Long
            Dim D As Double
            D = X / 2
            Half = D
        End Function
        Private Function Through(ByVal D As Long) As Long
            Through = 50
            Through = WriteThenDivide(Through, D) + 1
        End Function
        """;

    private static string Calling(string statements) => Program(
        ["Public Sub Main()", "    Caller", "End Sub", "Private Sub Caller()", "    Dim L As Long, M As Long, I As Long", .. statements.Split('|'), "End Sub",
            .. Procedures.Split('\n').Select(line => line.TrimEnd('\r'))]);

    // the program run with engine: what was observed of it, and how many calls Caller made of plain procedures with no activation, and of how many an
    // activation was made.
    private static async Task<(string Observed, long Plain, long Late)> RunAsync(string program, VBExecutionEngine engine)
    {
        (string, long, long) seen = default;
        using var running = CompiledExecution.Running(engine);
        await ModuleWorkspace.InspectAsync([], program, (provider, run, _) =>
        {
            var bodies = engine is VBExecutionEngine.Compiled ? provider.Image.Compiler.Results.Select(result => result.Result.Body).OfType<CompiledBody>().ToArray() : [];
            seen = (Observed(run), bodies.Sum(body => body.PlainCalls), bodies.Where(body => body.Plain is not null).Sum(body => body.ActivationsMade));
            return Task.CompletedTask;
        }, engine: engine);
        return seen;
    }

    [TestMethod]
    [DataRow("For I = 1 To 100|L = Add(L, I)|Increment M|Next|Debug.Print L; M", "5050  100", 200, DisplayName = "a function, and a variable passed by reference")]
    [DataRow("L = 3|M = Both(L, L)|Debug.Print L; M|L = Both(L, L)|Debug.Print L", "8  16 ; 36", 2, DisplayName = "one variable given to two parameters")]
    [DataRow("L = 3|L = Both(L, L)|Debug.Print L", "16", 1, DisplayName = "the variable assigned is the one given")]
    [DataRow("L = 5|Increment (L)|Increment L + 1|Increment 7|Debug.Print L", "5", 3, DisplayName = "a value given by reference")]
    [DataRow("L = Add(Add(1, 2), Add(3, 4)) * Add(1, 1)|If Add(1, 1) = 2 Then Debug.Print L", "20", 5, DisplayName = "calls inside expressions")]
    [DataRow("Add 1, 2|Debug.Print Pick(1, 1); Pick(3, 1); Pick(10, 1); Pick(50, 1)", "11  21  41  0", 5, DisplayName = "a function called as a statement; a Select Case")]
    public async Task ACallThatRunsToItsEnd_MakesNoActivation(string statements, string printed, int calls)
    {
        CompiledExecutionTests.RequirePayloads();
        var program = Calling(statements);
        var (interpreted, _, _) = await RunAsync(program, VBExecutionEngine.Interpreter);
        var (compiled, plain, late) = await RunAsync(program, VBExecutionEngine.Compiled);

        Assert.AreEqual(interpreted, compiled);
        StringAssert.Contains(compiled, printed);
        if (!CompiledExecution.HandsOverAtRandom)
        {
            Assert.AreEqual((calls, 0L), (plain, late));
        }
    }

    // each of these is handed to the interpreter: what it did until then, the error, its line and its stack are the interpreter's.
    [TestMethod]
    [DataRow("L = 5|L = WriteThenDivide(L, 0)", DisplayName = "not handled")]
    [DataRow("L = Through(0)", DisplayName = "not handled, two calls deep")]
    [DataRow("On Error Resume Next|L = 5|M = 1|M = WriteThenDivide(L, 0)|Debug.Print L; M; Err.Number; Erl", DisplayName = "after it wrote its caller's variable")]
    [DataRow("On Error GoTo Failed|L = 5|M = WriteThenDivide(L, M)|Debug.Print L; M|Exit Sub|Failed:|Debug.Print L; M; Err.Number; Erl; Err.Source|M = 3|Resume", DisplayName = "resumed")]
    [DataRow("On Error Resume Next|M = 7|M = SumOf(L, 5, 9000)|Debug.Print L; M; Err.Number", DisplayName = "in the middle of two loops")]
    [DataRow("On Error Resume Next|M = 7|M = Pick(50, 0)|Debug.Print M; Err.Number", DisplayName = "in a Case")]
    [DataRow("On Error Resume Next|M = 7|M = Pick(1, 0)|Debug.Print M; Err.Number", DisplayName = "after a Select Case")]
    [DataRow("On Error Resume Next|M = 7|M = Add(1, 2) + Add(2147483647, L + 1) + Add(3, 4)|Debug.Print M; Err.Number", DisplayName = "inside an expression")]
    [DataRow("For I = 1 To 9|L = L + Half(I)|Next|Debug.Print L", DisplayName = "no error: an operation compiled code declines")]
    public async Task ACallHandedToTheInterpreter_IsWhatTheInterpreterMakesOfIt(string statements)
    {
        CompiledExecutionTests.RequirePayloads();
        var program = Calling(statements);
        var (interpreted, _, _) = await RunAsync(program, VBExecutionEngine.Interpreter);
        var (compiled, plain, late) = await RunAsync(program, VBExecutionEngine.Compiled);

        Assert.AreEqual(interpreted, compiled);
        if (!CompiledExecution.HandsOverAtRandom)
        {
            Assert.IsGreaterThan(0L, plain, "the call began with no activation");
            Assert.IsGreaterThan(0L, late, "its activation was made");
        }
    }

    // the stack has no room for a call where it has none when the interpreter makes it: error 28, at the same depth.
    [TestMethod]
    [TestCategory(TestCategories.Slow)]
    public async Task ACallWhereTheStackIsFull_IsOutOfStackSpace_AtTheSameDepth()
    {
        CompiledExecutionTests.RequirePayloads();
        var program = Program("Private Deepest As Long", "Public Sub Main()", "    On Error Resume Next", "    Recurse 1", "    Debug.Print Deepest; Err.Number", "End Sub",
            "Private Sub Recurse(ByVal N As Long)", "    Dim L As Long", "    L = Add(N, 0)", "    Deepest = L", "    Recurse N + 1", "End Sub",
            "Private Function Add(ByVal A As Long, ByVal B As Long) As Long", "    Add = A + B", "End Function");
        var (interpreted, _, _) = await RunAsync(program, VBExecutionEngine.Interpreter);
        var (compiled, plain, _) = await RunAsync(program, VBExecutionEngine.Compiled);

        Assert.AreEqual(interpreted, compiled);
        StringAssert.Contains(compiled, " 28");
        if (!CompiledExecution.HandsOverAtRandom)
        {
            Assert.IsGreaterThan(1000L, plain);
        }
    }

    // a program cancelled while a plain procedure goes round a loop that never ends stops there, the procedure and its caller on the stack.
    [TestMethod]
    public async Task ALoopOfAPlainProcedure_IsStopped_WhereItGoesRound()
    {
        CompiledExecutionTests.RequirePayloads();
        using var running = CompiledExecution.Running(VBExecutionEngine.Compiled);
        await ModuleWorkspace.InspectAsync([], Program(
            "Public Sub Main()", "    Caller 0", "End Sub",
            "Public Sub Again()", "    Caller 1", "End Sub",
            "Private Sub Caller(ByVal T As Long)", "    Dim L As Long", "    L = Spin(T)", "End Sub",
            "Private Function Spin(ByVal T As Long) As Long", "    Do While T > 0", "        Spin = Spin Xor 1", "    Loop", "End Function"),
            async (provider, _, _) =>
            {
                var spin = BodyOf(provider, "Spin");
                Assert.IsNotNull(spin.Plain, "Spin is plain");
                using var cancellation = new CancellationTokenSource();
                var session = provider.Session;
                SessionWipe.End(session);
                session.Halt.Clear();
                var pipeline = RuntimeExecutionPipeline.Create(session, provider.Image, Substitute.For<IErrorDetailsRecorder>(), cancellation.Token);
                Assert.IsTrue(session.Symbols.TryResolveValue("Program", GlobalSymbols.UnresolvedSymbol, out var module));
                Assert.IsTrue(session.Symbols.TryResolveValue("Again", module!, out var again));
                var made = BodyOf(provider, "Caller").PlainCalls;
                var run = Task.Factory.StartNew(() => pipeline.Invoker.Invoke((VBTypeMemberSymbol)again!, session.Symbols.Resolver, []),
                    CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
                await spin.Looked.WaitAsync(Patience);
                await cancellation.CancelAsync();
                _ = await run.WaitAsync(Patience);

                Assert.AreEqual(RuntimeHaltKind.Break, session.Halt.Pending);
                Assert.IsTrue(session.Halt.Location?.Range.Start.Line is >= 11 and <= 13, $"in the loop: line {session.Halt.Location?.Range.Start.Line}");
                if (!CompiledExecution.HandsOverAtRandom)
                {
                    Assert.AreEqual(made + 1, BodyOf(provider, "Caller").PlainCalls);
                }
            }, engine: VBExecutionEngine.Compiled);
    }
}
