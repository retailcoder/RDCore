using NSubstitute;
using RDCore.Runtime.Execution;
using RDCore.SDK.Model.Values;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Runtime.Shared;

namespace RDCore.Tests.Runtime.Execution;

/// <summary>
/// A program is over, or a handler of one of its events waits at a stop: never both. Each request that starts or resumes the program is answered once, with the
/// next stop or with the program's end.
/// </summary>
[TestClass]
public sealed class SuspendableExecutionTests
{
    // caps on a hang, not budgets: every wait is on the event itself.
    private static readonly TimeSpan Patience = TimeSpan.FromMinutes(1);
    private const int HangCap = 180_000;

    /// <summary>
    /// How the program's own code ends.
    /// </summary>
    public enum Ending
    {
        Success,
        Failure,
        Exception,
    }

    private static readonly RuntimeSemanticsEvaluationResult Succeeded = RuntimeSemanticsEvaluationResult.Success(VBVoidValue.Void);

    private static readonly RuntimeSemanticsEvaluationResult Failed = RuntimeSemanticsEvaluationResult.InternalError();

    private static RuntimeSemanticsEvaluationResult End(Ending ending) => ending switch
    {
        Ending.Success => Succeeded,
        Ending.Failure => Failed,
        _ => throw new InvalidOperationException("the program's code threw"),
    };

    private static async Task AssertIsTheEndAsync(Ending ending, Task<ExecutionStop> answer)
    {
        if (ending is Ending.Exception)
        {
            _ = await Assert.ThrowsExactlyAsync<InvalidOperationException>(() => answer.WaitAsync(Patience));
            return;
        }

        var stop = await answer.WaitAsync(Patience);
        Assert.IsFalse(stop.IsSuspended, "the program is over");
        Assert.AreEqual(End(ending), stop.Result!.Value);
    }

    [TestMethod]
    [Timeout(HangCap)]
    [DataRow(Ending.Success, null)]
    [DataRow(Ending.Success, StepKind.Into)]
    [DataRow(Ending.Failure, null)]
    [DataRow(Ending.Exception, null)]
    public async Task AProgramWhoseCodeEndsWhileAHandlerIsStopped_IsOverOnceTheHandlerWentOn(Ending ending, StepKind? step)
    {
        using var program = new HeldProgram(() => End(ending));
        var said = new List<string>();
        var started = program.StartAsync();
        var handled = program.Raise(gate =>
        {
            said.Add(gate.Suspend(RuntimeHaltKind.Break, null).ToString());
            said.Add("handler done");
        });

        Assert.IsTrue((await started.WaitAsync(Patience)).IsSuspended, "the start is answered by the handler's stop");
        Assert.IsTrue(await program.EndWaitsAsync().WaitAsync(Patience), "the program ended while its handler was stopped");
        Assert.IsTrue(program.Execution.IsSuspended, "the handler is still stopped");

        var answer = step is { } kind ? program.Execution.StepAsync(kind) : program.Execution.ResumeAsync();
        await AssertIsTheEndAsync(ending, answer);

        await handled.WaitAsync(Patience);
        CollectionAssert.AreEqual(new[] { nameof(SuspensionDecision.Resume), "handler done" }, said);
        Assert.IsTrue(program.IsOver);
    }

    [TestMethod]
    [Timeout(HangCap)]
    public async Task AHandlerThatStopsAgain_AfterTheProgramsCodeEnded_AnswersTheResume_AndTheNextResumeIsAnsweredByTheEnd()
    {
        using var program = new HeldProgram(() => Succeeded);
        var said = new List<SuspensionDecision>();
        var started = program.StartAsync();
        var handled = program.Raise(gate =>
        {
            said.Add(gate.Suspend(RuntimeHaltKind.Break, null));
            said.Add(gate.Suspend(RuntimeHaltKind.Break, null));
        });

        Assert.IsTrue((await started.WaitAsync(Patience)).IsSuspended, "the start is answered by the first stop");
        Assert.IsTrue(await program.EndWaitsAsync().WaitAsync(Patience), "the program ended while its handler was stopped");

        Assert.IsTrue((await program.Execution.ResumeAsync().WaitAsync(Patience)).IsSuspended, "the first resume is answered by the second stop");
        await AssertIsTheEndAsync(Ending.Success, program.Execution.ResumeAsync());

        await handled.WaitAsync(Patience);
        CollectionAssert.AreEqual(new[] { SuspensionDecision.Resume, SuspensionDecision.Resume }, said);
    }

    [TestMethod]
    [Timeout(HangCap)]
    [DataRow(Ending.Success)]
    [DataRow(Ending.Failure)]
    [DataRow(Ending.Exception)]
    public async Task AHandlerAbandonedAfterTheProgramsCodeEnded_IsUnwound_AndTheProgramIsOver(Ending ending)
    {
        using var program = new HeldProgram(() => End(ending));
        var said = new List<string>();
        var started = program.StartAsync();
        var handled = program.Raise(gate =>
        {
            said.Add(gate.Suspend(RuntimeHaltKind.Break, null).ToString());
            said.Add("handler unwound");
        });

        Assert.IsTrue((await started.WaitAsync(Patience)).IsSuspended, "the start is answered by the handler's stop");
        Assert.IsTrue(await program.EndWaitsAsync().WaitAsync(Patience), "the program ended while its handler was stopped");

        await Task.Run(program.Execution.Abandon).WaitAsync(Patience);

        CollectionAssert.AreEqual(new[] { nameof(SuspensionDecision.Abandon), "handler unwound" }, said);
        Assert.IsTrue(program.IsOver, "the program's thread ran to its end");
        Assert.IsFalse(program.Execution.IsSuspended);
        await handled.WaitAsync(Patience);
    }

    [TestMethod]
    [Timeout(HangCap)]
    [DataRow(Ending.Success)]
    [DataRow(Ending.Failure)]
    [DataRow(Ending.Exception)]
    public async Task AHandlerThatStopsOnceTheProgramIsOver_IsAbandoned(Ending ending)
    {
        using var program = new HeldProgram(() => End(ending));
        var started = program.StartAsync();
        program.LetEnd();
        await AssertIsTheEndAsync(ending, started);

        // the handler got hold of the gate before the program was over, and stops at it after.
        program.GiveTheTurnUp();
        SuspensionDecision? decision = null;
        await program.Raise(gate => decision = gate.Suspend(RuntimeHaltKind.Break, null)).WaitAsync(Patience);

        Assert.AreEqual(SuspensionDecision.Abandon, decision);
        Assert.IsFalse(program.Execution.IsSuspended, "nothing waits in a program that is over");
        _ = Assert.ThrowsExactly<InvalidOperationException>(() => { _ = program.Execution.ResumeAsync(); });
    }

    /// <summary>
    /// A program in its session's turn whose own code gives the turn up, and returns when it is let. Its end is seen where it happens: it takes the session's gate
    /// away. One that ends while a handler is stopped is held there, on its own thread, for the test to say so.
    /// </summary>
    private sealed class HeldProgram : IDisposable
    {
        private readonly SessionTurn _turn = new();
        private readonly ManualResetEventSlim _let = new();
        private readonly ManualResetEventSlim _never = new();
        private readonly TaskCompletionSource<bool> _waits = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly Func<RuntimeSemanticsEvaluationResult> _end;
        private volatile Thread? _ending;
        private volatile bool _isOver;

        public HeldProgram(Func<RuntimeSemanticsEvaluationResult> end)
        {
            _end = end;
            var halt = Substitute.For<ISessionHalt>();
            var session = Substitute.For<IRuntimeSession>();
            session.Halt.Returns(halt);
            session.Turn.Returns(new WatchedTurn(_turn, OnYield));
            Execution = new SuspendableExecution(session);
            halt.When(it => it.Gate = null).Do(_ => OnOver());
            _turn.Enter();
        }

        public SuspendableExecution Execution { get; }

        public bool IsOver => _isOver;

        public Task<ExecutionStop> StartAsync() => Execution.StartAsync(() =>
        {
            using (_turn.Yield())
            {
                _let.Wait();
            }

            _ending = Thread.CurrentThread;
            return _end();
        });

        // an event of the program, handled on a thread that serves the calls made to it while it waits.
        public Task Raise(Action<IExecutionGate> handler) => Task.Factory.StartNew(
            () => _turn.RunEvent(() => handler(Execution), span => _never.Wait(span)),
            CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);

        public void LetEnd() => _let.Set();

        // lets the program's code return, and answers whether the program then waits for the handler that is stopped, or ends.
        public Task<bool> EndWaitsAsync()
        {
            LetEnd();
            return _waits.Task;
        }

        public void GiveTheTurnUp() => _ = _turn.Yield();

        // the program's code returned, and its thread gives the turn up: it waits.
        private void OnYield()
        {
            if (Thread.CurrentThread == _ending)
            {
                _ = _waits.TrySetResult(true);
            }
        }

        private void OnOver()
        {
            if (Execution.IsSuspended)
            {
                _ = _waits.TrySetResult(false);
                _never.Wait();
            }

            _isOver = true;
        }

        public void Dispose()
        {
            LetEnd();
            if (_waits.Task is { IsCompletedSuccessfully: true, Result: false })
            {
                // the program's thread is held for good: ending the program would wait for it.
                return;
            }

            Execution.Dispose();
        }
    }

    /// <summary>
    /// The session's turn, which says when a thread gives it up through the session.
    /// </summary>
    private sealed class WatchedTurn(SessionTurn turn, Action yielding) : ISessionTurn
    {
        public event Action<bool>? Running
        {
            add => turn.Running += value;
            remove => turn.Running -= value;
        }

        public bool IsOpenForEvents => turn.IsOpenForEvents;

        public bool IsRunning => turn.IsRunning;

        public bool RunsAnEventOfTheProgram => turn.RunsAnEventOfTheProgram;

        public bool RunsAnEventOfTheSession => turn.RunsAnEventOfTheSession;

        public Action<TimeSpan>? ServeOfTheCallingThread => turn.ServeOfTheCallingThread;

        public Func<IDisposable>? EventScope
        {
            get => turn.EventScope;
            set => turn.EventScope = value;
        }

        public void Enter() => turn.Enter();

        public void Exit() => turn.Exit();

        public IDisposable Yield()
        {
            yielding();
            return turn.Yield();
        }

        public void Pump() => turn.Pump();

        public IDisposable Waiting() => turn.Waiting();

        public void RunEvent(Action handle) => turn.RunEvent(handle);

        public void RunEvent(Action handle, Action<TimeSpan> serve) => turn.RunEvent(handle, serve);

        public IDisposable Stopped() => turn.Stopped();

        public IDisposable Alongside() => turn.Alongside();
    }
}
