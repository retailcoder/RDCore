namespace RDCore.Runtime.Compiled;

// what makes a procedure plain: what its compiled code does touches nothing but its own locals and the cells of the parameters passed to it by reference, so
// nothing of an activation is needed to run it - only to hand it to the interpreter.
internal sealed partial class ProcedureAnalysis
{
    private bool? _isPlain;

    /// <summary>
    /// Whether the procedure is plain: a procedure of a standard module whose parameters, variables and result are scalars, with no error handler, that calls
    /// nothing and holds nothing in a cell but the parameters passed to it by reference (MS-VBAL §5.3.1.11). A compiled caller calls it through an entry of
    /// its own, which makes no activation: one is made only when the call is handed to the interpreter - at an error, or when the program is to stop
    /// (<see cref="CompiledActivation.EnterLate"/>).
    /// </summary>
    public bool IsPlain => _isPlain ??= HoldsOnlyScalars() && Steps.TrueForAll(IsPlainStep);

    private bool HoldsOnlyScalars()
        => !HandlesErrors && !NeedsFrame && MeSlot is null && Callees.Count == 0 && Libraries.Count == 0 && Fields.Count == 0 && MemberFields.Count == 0
            && News.Count == 0 && _variantSlots.Count == 0 && _objectSlots.Count == 0 && _aliasSlots.Count == 0 && TextSlots.Count == 0
            && !ResultIsObject && !ResultIsText && !ResultIsVariant
            && _cellSlots.Count == Parameters.Count(parameter => parameter.ByReference);

    private static bool IsPlainStep(CompiledStep step) => step switch
    {
        LetStep let => IsPlainValue(let.Value),
        BranchStep branch => IsPlainValue(branch.Condition),
        LoopBackStep loopBack => IsPlainValue(loopBack.Condition),
        ForOpenStep open => IsPlainValue(open.Start) && IsPlainValue(open.End) && IsPlainValue(open.Step),
        SelectStep select => IsPlainValue(select.Selector),
        CaseStep @case => @case.Clauses.All(clause => IsPlainValue(clause.Lower) && (clause.Upper is null || IsPlainValue(clause.Upper))),
        JumpStep or ForNextStep or ExitStep => true,
        _ => false,
    };

    private static bool IsPlainValue(PayloadNode node) => node switch
    {
        SlotNode or ResultNode or ConstantNode or SelectorNode => true,
        ConvertNode convert => IsPlainValue(convert.Operand),
        IntegralNode integral => IsPlainValue(integral.Left) && IsPlainValue(integral.Right),
        LogicalNode logical => IsPlainValue(logical.Left) && IsPlainValue(logical.Right),
        PowerNode power => IsPlainValue(power.Left) && IsPlainValue(power.Right),
        CompareNode compare => IsPlainValue(compare.Left) && IsPlainValue(compare.Right),
        NotNode not => IsPlainValue(not.Operand),
        NegateNode negate => IsPlainValue(negate.Operand),
        StoreNode store => IsPlainValue(store.Value),
        ExtendedCompareNode compare => IsPlainValue(compare.Left) && IsPlainValue(compare.Right),
        ExtendedSignNode sign => IsPlainValue(sign.Value),
        _ => false,
    };

    private static bool IsPlainValue(ExtendedNode node) => node switch
    {
        WidenNode widen => IsPlainValue(widen.Operand),
        ExtendedOperationNode operation => IsPlainValue(operation.Left) && IsPlainValue(operation.Right),
        ExtendedNegateNode negate => IsPlainValue(negate.Operand),
        ExtendedApplyNode applied => IsPlainValue(applied.Argument),
        _ => false,
    };
}
