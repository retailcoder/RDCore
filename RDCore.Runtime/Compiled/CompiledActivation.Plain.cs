using System.Runtime.CompilerServices;
using RDCore.Runtime.Execution;
using RDCore.SDK.Model.Errors.Abstract;
using RDCore.SDK.Runtime.Abstract.Execution;

namespace RDCore.Runtime.Compiled;

// the calls compiled code makes of a plain procedure (ProcedureAnalysis.IsPlain), which make no activation: the caller's activation is all its code is given,
// and what it makes the callee's of when the call is handed to the interpreter.
public sealed partial class CompiledActivation
{
    // the number (DirectEntryEpoch) at which the activation last found that it calls a plain procedure with no activation: that it makes calls directly
    // (MayEnterDirectly), that no debugger looks at the stack, and that the stack has room for an activation above this one, should one be needed. -1 when it
    // has not. The activation's own place of the stack is the same for as long as it runs.
    private long _plainAt = -1;

    private readonly SessionErrorState? _errors;

    private IVBRaisableError? Untrappable => _errors is { } errors ? errors.Untrappable : _session.Errors.Untrappable;

    /// <summary>
    /// Whether the plain procedure numbered <paramref name="callee"/> of the body is called now with no activation. When not, the call is made as any is
    /// (<see cref="EnterDirectly"/>), which decides why not: no room on the stack, a debugger, the interpreter wanted, a procedure loaded again.
    /// </summary>
    /// <param name="callee">The number of the call among the body's callees.</param>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public bool MayCallPlainly(int callee)
    {
        if (_plainAt >= 0 && DirectEntryEpoch == _plainAt && _invoker.Image is { } image && ReferenceEquals(_body.DirectAt(callee)!.Image, image)
            && Untrappable is null && !_executor.IsCancellationPending)
        {
            _body.CountPlainCall();
            return true;
        }

        return FindsPlainCall(callee);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private bool FindsPlainCall(int callee)
    {
        if (!MayEnterDirectly() || !IsCurrent(_body.DirectAt(callee)!) || _halt.Gate is not null || _stack is not { HasRoom: true })
        {
            return false;
        }

        _plainAt = _directAt;
        _body.CountPlainCall();
        return true;
    }

    /// <summary>
    /// Whether the plain procedure this activation called is handed to the interpreter at the back edge of a loop, as <see cref="ShouldWalkBack"/> says it of
    /// an activation: its code looks once in as many polls as an activation does (<see cref="PollsBeforeLook"/>).
    /// </summary>
    /// <param name="site">The call (<see cref="EnterLate"/>).</param>
    [MethodImpl(MethodImplOptions.NoInlining)]
    public bool StopsPlainCall(long site)
    {
        _body.DirectAt((int)site)!.Body!.NoteLook();
        return CompiledExecution.WalksBackAtRandom || _executor.IsCancellationPending || _halt.WantsInterpreter;
    }

    /// <summary>How many polls of a plain procedure's code go by before the next looks (<see cref="StopsPlainCall"/>).</summary>
    public const int PollsBeforeLook = PollInterval;

    /// <summary>How many polls of the plain procedure called at <paramref name="site"/> go by before the first that looks, under the random walk-back.</summary>
    /// <param name="site">The call (<see cref="EnterLate"/>).</param>
    public int RandomPollsOf(long site)
    {
        // under the random walk-back, what follows a call made directly follows this one too (ProcedureEmitter.EmitPlainCall): nothing waited before it.
        _suspensionsBeforeCall = Suspensions;
        return _body.DirectAt((int)site)!.Body!.NextRandomSafepoint();
    }

    // the activation of a plain procedure this one called, made because the interpreter was given the call, and how the interpreter's run of it ended: until
    // the call is ended (ReturnedLate).
    private CompiledActivation? _late;
    private RuntimeExecutionOutcome _lateOutcome;

    /// <summary>Whether the plain procedure the activation just called was handed to the interpreter: it returned nothing, and <see cref="ReturnedLate"/> says what it did.</summary>
    public bool HasLateCall => _late is not null;

    /// <summary>
    /// Makes the activation of the plain procedure this one is calling, whose code ran with none until now, and puts it on the stack: the one
    /// <see cref="EnterDirectly"/> would have made at the call. Its code then gives it what it holds - the cells passed to it by reference, its variables, its
    /// loops - and hands it to the interpreter (<see cref="Interpret"/>).
    /// </summary>
    /// <param name="site">The call: the offset of the instruction that makes it in the high half, its number among the body's callees in the low one.</param>
    public CompiledActivation EnterLate(long site)
    {
        var callee = (int)site;
        var direct = _body.DirectAt(callee)!;
        SetCall((int)(site >> 32), callee);
        _failed = null;
        var activation = ActivationOf(direct, direct.Body!, _stack!);
        _stack!.PushLight(activation);
        activation.EnteredBy(this);
        _suspensionsBeforeCall = Suspensions;
        return activation;
    }

    /// <summary>Keeps what the interpreter's run of the plain procedure this activation called did, for when its code returned (<see cref="ReturnedLate"/>).</summary>
    /// <param name="callee">The activation <see cref="EnterLate"/> made.</param>
    /// <param name="outcome">How the interpreter's run of it ended.</param>
    public void EndLate(CompiledActivation callee, RuntimeExecutionOutcome outcome) => (_late, _lateOutcome) = (callee, outcome);

    /// <summary>
    /// Ends the call numbered <paramref name="call"/>, of a plain procedure that was handed to the interpreter, as <see cref="ReturnedDirectly"/> ends one.
    /// </summary>
    /// <param name="call">The number of the call among the body's callees.</param>
    /// <param name="integral">What the callee returned, when it is of an integral kind.</param>
    /// <param name="floating">What the callee returned, when it is of a floating-point kind.</param>
    /// <returns>Whether the call returned.</returns>
    public bool ReturnedLate(int call, out long integral, out double floating)
    {
        var callee = _late!;
        _late = null;
        return ReturnedDirectly(call, callee, _lateOutcome, out integral, out floating);
    }
}
