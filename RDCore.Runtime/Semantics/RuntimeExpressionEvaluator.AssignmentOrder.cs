using RDCore.Runtime.Execution;
using RDCore.Runtime.LanguageCore.Binding;
using RDCore.Runtime.LanguageCore.Static;
using RDCore.Runtime.LanguageCore.Symbols;
using RDCore.SDK.Model.AST.Abstract;
using RDCore.SDK.Model.AST.Expressions;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Model.Symbols.Abstract;
using RDCore.SDK.Model.Symbols.VBProject;
using RDCore.SDK.Model.Types;
using RDCore.SDK.Model.Types.Complex;
using RDCore.SDK.Runtime.Abstract;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Runtime.Shared;
using RDCore.SDK.Semantics;
using System.Collections.Immutable;
using System.Runtime.CompilerServices;

namespace RDCore.Runtime.Semantics;

public sealed partial class RuntimeExpressionEvaluator
{
    // the arguments of the accessor call an assignment is, evaluated ahead of its target in the activation that runs it, until the target is evaluated.
    private (ICallStackFrame? Frame, ArgumentCalls? Calls) _accessorArguments;

    // MS-VBA evaluates an assignment whose target is a call of an accessor as the accessor's call statement, the value its last argument (observed in
    // Excel): the calls among the target's arguments are made first, then those inside the arguments of its owner's member calls, then the value is
    // evaluated, then the other arguments, right to left, and the owner last (EvaluateArgumentsFirst); an accessor bound late, in the order of a
    // call bound late (ArgumentOrder's remarks). MS-VBAL §5.4.3.8 and §5.4.3.9 do not say. The assignment is made with what they evaluated to known,
    // and failed when one of them raised an error; the temporaries they made are put in their order once the owner is evaluated
    // (SettleAccessorArguments).
    internal TResult WithAccessorArgumentsFirst<TState, TResult>(IRuntimeSession session, RuntimeEvaluationContext context, ExpressionNode target,
        ExpressionNode? owner, ImmutableArray<ExpressionNode> arguments, ExpressionNode value, bool isSet, TState state,
        Func<TState, RuntimeSemanticsEvaluationResult?, TResult> assign)
    {
        var calls = EvaluateArgumentsFirst(session, context, owner is null ? null : BoundTreeOf(session, owner, context), default, arguments.Add(value),
            statement: true, lateBound: BoundTreeOf(session, target, context) is BoundMember { IsLateBound: true }
                || target is IndexExpressionNode late && IsLateBoundDefaultMember(session, context, late, isSet),
            out var error, target is IndexExpressionNode indexed ? (indexed, isSet) : null);
        if (calls is null)
        {
            return assign(state, error);
        }

        var outer = _accessorArguments;
        _accessorArguments = (session.CallStack.Current, calls);
        try
        {
            return assign(state, null);
        }
        finally
        {
            _accessorArguments = outer;
            calls.End();
        }
    }

    // whether an assignment is to the default member of an expression declared Object, a call bound late as `o.Item(1) = value` is: what is indexed is no
    // array, and the index is given to no accessor of the member the target names. One declared Variant can hold an array, which only its value tells.
    // A target's declared types do not change, so it is found once for each target.
    private bool IsLateBoundDefaultMember(IRuntimeSession session, RuntimeEvaluationContext context, IndexExpressionNode target, bool isSet)
    {
        if (!_lateBoundDefaultMembers.TryGetValue(target, out var isLateBound))
        {
            isLateBound = new StrongBox<bool>(DeclaredTypeOf(session, target.Callee, context) is VBObjectType
                && !(target.Callee is MemberAccessExpressionNode member
                    && !IndexParametersOf(session, context, ReachedThrough(member, context), member.Member.IdentifierName, isSet).IsEmpty));
            _lateBoundDefaultMembers.AddOrUpdate(target, isLateBound);
        }

        return isLateBound.Value;
    }

    private readonly ConditionalWeakTable<IndexExpressionNode, StrongBox<bool>> _lateBoundDefaultMembers = [];

    // the parameter an index of an assigned property is given to, which the declared class of the property's object says before the object is evaluated: a
    // parameter of the member the target names, or of the default member of the class of what is indexed (MS-VBAL §5.6.13). Null for the value assigned, and
    // where only the value says what it is indexed by: one declared Variant.
    private VBParameterSymbol? IndexParameterOf(IRuntimeSession session, RuntimeEvaluationContext context, IndexExpressionNode target,
        ExpressionNode argument, bool isSet)
    {
        var parameters = target.Callee is MemberAccessExpressionNode member
            ? IndexParametersOf(session, context, ReachedThrough(member, context), member.Member.IdentifierName, isSet)
            : [];
        if (parameters.IsEmpty)
        {
            parameters = IndexParametersOf(session, context, target.Callee, memberName: null, isSet);
        }

        if (parameters.IsEmpty || MappedArguments(parameters, target.Arguments) is not { Mapped: { } mapped } map)
        {
            return null;
        }

        var written = WrittenValueOf(argument);
        for (var i = 0; i < Math.Min(parameters.Length, mapped.Length); i++)
        {
            if (mapped[i] is { } given && ReferenceEquals(WrittenValueOf(given), written))
            {
                return parameters[i];
            }
        }

        return !map.ParamArrayArguments.IsDefaultOrEmpty && map.ParamArrayArguments.Any(given => ReferenceEquals(WrittenValueOf(given), written))
            ? parameters[^1]
            : null;
    }

    // what a member of the class an expression is declared as, its default member when none is named, is indexed by when it is assigned: the parameters of its
    // Property Let or Property Set before the value's, or those of the function or Property Get whose result is assigned through (MS-VBAL §5.4.3.8, §5.4.3.9).
    private ImmutableArray<VBParameterSymbol> IndexParametersOf(IRuntimeSession session, RuntimeEvaluationContext context, ExpressionNode? expression,
        string? memberName, bool isSet)
    {
        if (expression is null || DeclaredTypeOf(session, expression, context) is not VBClassType { Symbol: var snapshot })
        {
            return [];
        }

        var declared = VBProjectSymbol.ResolveClass(session.Symbols.Resolver, snapshot) ?? snapshot;
        memberName ??= ObjectDefaultMember.Of(declared, RDCore.External.Automation.AutomationInvocation.Get)?.Name;
        var member = PropertyBinding.Bind(
            ProjectVisibility.MembersSeenFrom(declared.DefaultInterfaceMembers, declared, ProjectVisibility.ProjectOf(session.Symbols, context.Scope))
                .Where(candidate => string.Equals(candidate.Name, memberName, StringComparison.OrdinalIgnoreCase)),
            isSet ? PropertyUse.SetTarget : PropertyUse.LetTarget);
        if (member is not (VBProcedureMemberSymbol or VBReturningMemberSymbol))
        {
            return [];
        }

        var parameters = MemberParameters.WithoutMe(MemberParameters.Of(member));
        return member is VBPropertyLetMemberSymbol or VBPropertySetMemberSymbol && !parameters.IsEmpty ? parameters.RemoveAt(parameters.Length - 1) : parameters;
    }

    // the owner of an assignment's target is evaluated: the temporaries the arguments of the accessor call it is and the owner made are put in their order,
    // when the activation that evaluated them runs the assignment.
    internal void SettleAccessorArguments(IRuntimeSession session)
    {
        if (_accessorArguments is { Calls: { } calls, Frame: var frame } && ReferenceEquals(frame, session.CallStack.Current))
        {
            calls.Settle();
            _accessorArguments = (frame, null);
        }
    }
}
