using RDCore.Runtime.Execution;
using System.Reflection;
using System.Reflection.Emit;

namespace RDCore.Runtime.Compiled;

// the entry of a plain procedure (ProcedureAnalysis.IsPlain), which a compiled caller calls: static R Plain(CompiledActivation caller, long site, parameters...),
// R what the procedure returns, held as compiled code holds it. Its code is the typed entry's, but that it is given no activation of its own: where the
// typed entry hands its activation to the interpreter, this one has the caller's make it first (CompiledActivation.EnterLate), takes it for its first argument,
// and goes on as the typed entry does. What it returns is then nothing: the caller asks its own activation (CompiledActivation.HasLateCall).
internal sealed partial class ProcedureEmitter
{
    private const short SiteArgument = 1;
    private const short FirstPlainParameter = 2;

    private bool _isPlain;
    private LocalBuilder? _polls;

    /// <summary>What the plain entry of the procedure of <paramref name="analysis"/> returns: what a caller reads of it.</summary>
    internal static Type PlainReturnOf(ProcedureAnalysis analysis) => analysis.ResultKind is { } kind ? ClrTypeOf(kind) : typeof(void);

    /// <summary>Writes the plain entry of the procedure of <paramref name="analysis"/>.</summary>
    public static void EmitPlain(ProcedureAnalysis analysis, MethodBuilder plain, IReadOnlyDictionary<int, SourcePoint>? lines)
        => new ProcedureEmitter(analysis, [], plain.GetILGenerator()) { _lines = lines, _isPlain = true }.Emit();

    private void EmitPlainEntry()
    {
        for (var i = 0; i < _analysis.Parameters.Count; i++)
        {
            var (slot, _, byReference) = _analysis.Parameters[i];
            _il.Emit(OpCodes.Ldarg, (short)(i + FirstPlainParameter));
            _il.Emit(OpCodes.Stloc, byReference ? _cells[slot] : _slots[slot]);
        }

        _polls = _il.DeclareLocal(typeof(int));
        if (CompiledExecution.WalksBackAtRandom)
        {
            _il.Emit(OpCodes.Ldarg_0);
            _il.Emit(OpCodes.Ldarg, SiteArgument);
            _il.Emit(OpCodes.Call, Activation.GetMethod(nameof(CompiledActivation.RandomPollsOf))!);
        }
        else
        {
            _il.Emit(OpCodes.Ldc_I4, CompiledActivation.PollsBeforeLook);
        }

        _il.Emit(OpCodes.Stloc, _polls);
    }

    // a poll of the typed entry (CompiledActivation.ShouldWalkBack), counted in a local.
    private void EmitPlainPoll(int offset)
    {
        var goesOn = _il.DefineLabel();
        _il.Emit(OpCodes.Ldloc, _polls!);
        _il.Emit(OpCodes.Ldc_I4_1);
        _il.Emit(OpCodes.Sub);
        _il.Emit(OpCodes.Stloc, _polls!);
        _il.Emit(OpCodes.Ldloc, _polls!);
        _il.Emit(OpCodes.Ldc_I4_0);
        _il.Emit(OpCodes.Bgt, goesOn);
        _il.Emit(OpCodes.Ldc_I4, CompiledActivation.PollsBeforeLook);
        _il.Emit(OpCodes.Stloc, _polls!);
        _il.Emit(OpCodes.Ldarg_0);
        _il.Emit(OpCodes.Ldarg, SiteArgument);
        _il.Emit(OpCodes.Call, Activation.GetMethod(nameof(CompiledActivation.StopsPlainCall))!);
        _il.Emit(OpCodes.Brtrue, WalkBackAt(offset));
        _il.MarkLabel(goesOn);
    }

    private void EmitPlainExit()
    {
        if (_result is { } result)
        {
            _il.Emit(OpCodes.Ldloc, result);
        }

        _il.Emit(OpCodes.Ret);
    }

    // the activation made, given the cells of the parameters passed by reference, every variable, the result and the loops, and run by the interpreter from the
    // instruction at pc. A CLR exception that goes by it takes it off the stack, as it does one the caller entered (CompiledActivation.AbandonDirectCall).
    private void EmitPlainWalkBack()
    {
        var caller = _il.DeclareLocal(typeof(CompiledActivation));
        var outcome = _il.DeclareLocal(typeof(RuntimeExecutionOutcome));
        _il.MarkLabel(_walkBack);
        _il.Emit(OpCodes.Ldarg_0);
        _il.Emit(OpCodes.Stloc, caller);
        _il.Emit(OpCodes.Ldarg_0);
        _il.Emit(OpCodes.Ldarg, SiteArgument);
        _il.Emit(OpCodes.Call, Activation.GetMethod(nameof(CompiledActivation.EnterLate))!);
        _il.Emit(OpCodes.Starg, (short)0);
        _il.BeginExceptionBlock();
        foreach (var (slot, _, byReference) in _analysis.Parameters)
        {
            if (byReference)
            {
                _il.Emit(OpCodes.Ldarg_0);
                _il.Emit(OpCodes.Ldc_I4, _cellNumbers[slot]);
                _il.Emit(OpCodes.Ldloc, _cells[slot]);
                _il.Emit(OpCodes.Call, Activation.GetMethod(nameof(CompiledActivation.TakeReference))!);
            }
        }

        EmitSpill();
        _il.Emit(OpCodes.Ldarg_0);
        _il.Emit(OpCodes.Ldloc, _pc);
        _il.Emit(OpCodes.Call, Activation.GetMethod(nameof(CompiledActivation.Interpret))!);
        _il.Emit(OpCodes.Stloc, outcome);
        _il.BeginFaultBlock();
        _il.Emit(OpCodes.Ldloc, caller);
        _il.Emit(OpCodes.Ldarg_0);
        _il.Emit(OpCodes.Call, Activation.GetMethod(nameof(CompiledActivation.AbandonDirectCall))!);
        _il.EndExceptionBlock();
        _il.Emit(OpCodes.Ldloc, caller);
        _il.Emit(OpCodes.Ldarg_0);
        _il.Emit(OpCodes.Ldloc, outcome);
        _il.Emit(OpCodes.Call, Activation.GetMethod(nameof(CompiledActivation.EndLate))!);
        if (_analysis.ResultKind is { } kind)
        {
            LoadZero(kind);
        }

        _il.Emit(OpCodes.Ret);
    }

    // the plain entry of the procedure call calls, when it has one and the call reads what it returns as the scalar it is, or lets go of it.
    private MethodInfo? PlainEntryOf(CallStep call)
        => call is { VariantTarget: null, TextTarget: null } && _analysis.Callees[call.Callee] is { Use: CallUse.Statement or CallUse.Read, HoldsWhatItReturns: false }
            ? _directs[call.Callee]?.Body?.Plain
            : null;

    // the call made of a plain entry, when it may be (CompiledActivation.MayCallPlainly), what it returned in integral or floating: to plainly when its code
    // ran to its end, where nothing it did can have changed what compiled code goes on with; to returned when the interpreter ended it. Falls through when
    // the call is to be made as any is.
    private void EmitPlainCall(CallStep call, MethodInfo plain, Operand[] arguments, LocalBuilder integral, LocalBuilder floating, Label plainly, Label returned)
    {
        var otherwise = _il.DefineLabel();
        _il.Emit(OpCodes.Ldarg_0);
        _il.Emit(OpCodes.Ldc_I4, call.Callee);
        _il.Emit(OpCodes.Call, Activation.GetMethod(nameof(CompiledActivation.MayCallPlainly))!);
        _il.Emit(OpCodes.Brfalse, otherwise);

        var given = EmitTemporaries(call, arguments);
        _il.Emit(OpCodes.Ldarg_0);
        _il.Emit(OpCodes.Ldc_I8, ((long)call.Offset << 32) | (uint)call.Callee);
        for (var i = 0; i < given.Length; i++)
        {
            Load(given[i], call.Arguments[i].Kind);
        }

        _il.Emit(OpCodes.Call, plain);
        if (plain.ReturnType != typeof(void))
        {
            if (_analysis.Callees[call.Callee].Result is null)
            {
                _il.Emit(OpCodes.Pop);
            }
            else
            {
                _il.Emit(OpCodes.Stloc, plain.ReturnType == typeof(long) ? integral : floating);
            }
        }

        _il.Emit(OpCodes.Ldarg_0);
        _il.Emit(OpCodes.Call, Activation.GetProperty(nameof(CompiledActivation.HasLateCall))!.GetMethod!);
        _il.Emit(OpCodes.Brfalse, CompiledExecution.WalksBackAtRandom ? returned : plainly);
        _il.Emit(OpCodes.Ldarg_0);
        _il.Emit(OpCodes.Ldc_I4, call.Callee);
        _il.Emit(OpCodes.Ldloca, integral);
        _il.Emit(OpCodes.Ldloca, floating);
        _il.Emit(OpCodes.Call, Activation.GetMethod(nameof(CompiledActivation.ReturnedLate))!);
        _il.Emit(OpCodes.Brfalse, Fail(CallFailedAt(call.Offset)));
        _il.Emit(OpCodes.Br, returned);
        _il.MarkLabel(otherwise);
    }
}
