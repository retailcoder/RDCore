using RDCore.Runtime.LanguageCore.Instructions;
using RDCore.Runtime.LanguageCore.Plans;
using RDCore.Runtime.LanguageCore.StdLib;
using RDCore.Runtime.LanguageCore.StdLib.Abstract;
using RDCore.SDK.Model;
using RDCore.SDK.Model.AST.Abstract;
using RDCore.SDK.Model.AST.Declarations;
using RDCore.SDK.Model.AST.Expressions;
using RDCore.SDK.Model.AST.Statements;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Model.Symbols.Abstract;
using RDCore.SDK.Model.Symbols.Operators;
using RDCore.SDK.Model.Types;
using RDCore.SDK.Model.Types.Abstract;
using RDCore.SDK.Model.Types.Complex;
using RDCore.SDK.Model.Values.Abstract;
using RDCore.SDK.Model.Values.Intrinsic;
using RDCore.SDK.Semantics;
using RDCore.SDK.Semantics.Flags;
using RDCore.SDK.Semantics.Flow;
using System.Collections.Immutable;
using System.Runtime.CompilerServices;

namespace RDCore.Runtime.LanguageCore.Flow;

/// <summary>
/// Finds the subtypes the <c>Variant</c> automatic locals of a procedure may hold (<see cref="VariantSubtypes"/>): at each read, those of the definitions that
/// reach it (<see cref="VariantReadFact"/>), and over the procedure, those its writes give each variable. Finds too which of its additions concatenate
/// (<strong>MS-VBAL §5.6.9.3.2</strong>), whatever path the code takes to them.
/// </summary>
/// <remarks>
/// <para>
/// The subtype of a definition is that of the value an assignment gives: the declared type of the value (<c>v = 1</c> is an <c>Integer</c>), or, when that is
/// <c>Variant</c>, what the values it is made of tell: a copy of another variable, an element of an array, a member of a <c>Type</c>, texts joined by an
/// operator, a function of the library. It is <c>Empty</c> for a variable's initial value. Any other definition - a loop's control variable, an argument a call
/// may assign, a file statement's input, an object's default member - gives a subtype that is not known.
/// </para>
/// <para>
/// No subtype is stated when the pass could not see every expression of the body, or when a jump lands nowhere
/// (<see cref="ControlFlowImprecision.UnresolvedJump"/>). The paths are those of <see cref="ErrorHandlingStates"/>, which has the edges of a <c>Resume</c>; a
/// <c>GoSub</c> has every edge its <c>Return</c> may take.
/// </para>
/// </remarks>
public static class VariantSubtypeAnalysis
{
    /// <summary>
    /// What the analysis of a procedure found: each read's subtypes, the subtype an evaluation in written order is to take a read to have, and each
    /// variable's subtypes.
    /// </summary>
    /// <param name="Reads">The reads, in the order they are written in.</param>
    /// <param name="ReadSubtypes">
    /// By the read's expression, the subtype of each read where an evaluation in written order holds a value that may not be the one reaching it: the one
    /// subtype that reaches it, or <c>Variant</c> when that is not known. A read it does not name holds the value that reaches it.
    /// </param>
    /// <param name="Assigned">The subtypes the writes of each variable give it.</param>
    /// <param name="Concatenations">
    /// By the expression of each addition (<c>+</c>) that may be a concatenation, whether it is one every time it runs: each operand is a <c>String</c>, or
    /// one is and the other is <c>Empty</c>.
    /// </param>
    public sealed record class Result(
        ImmutableArray<VariantReadFact> Reads,
        ImmutableDictionary<SyntaxNodeId, VBType> ReadSubtypes,
        ImmutableDictionary<SemanticId, VariantSubtypes> Assigned,
        ImmutableDictionary<SyntaxNodeId, bool> Concatenations);

    /// <summary>
    /// Finds the subtypes of the procedure's <c>Variant</c> automatic locals, and its concatenations.
    /// </summary>
    /// <param name="model">What the static pass found out about the body.</param>
    /// <param name="instructions">The lowered body.</param>
    /// <param name="scopes">The scopes of the workspace, which tell what kind of variable each binding is.</param>
    /// <param name="variantLocals">The automatic local variables of the procedure that are declared <c>Variant</c>, and are not arrays.</param>
    /// <param name="automaticLocals">
    /// All of its automatic local variables, which hold their initial value when it starts; <paramref name="variantLocals"/> when it is not given, and the
    /// initial value of any other is then not known.
    /// </param>
    /// <param name="accesses">The definitions and uses of its variables, when they are already known.</param>
    /// <returns>What was found; empty when nothing could be established.</returns>
    public static Result Of(
        ProcedureSemanticModel model, InstructionList instructions, ScopeTree scopes, IReadOnlySet<SemanticId> variantLocals,
        IReadOnlySet<SemanticId>? automaticLocals = null, DefinitionsAndUses? accesses = null)
    {
        accesses ??= DefinitionsAndUses.Of(instructions, model, scopes);
        bool IsVariant(SyntaxNode expression)
            => model.Expressions.TryGetValue(expression.Identity, out var fact) && fact.DeclaredType is VBVariantType;

        // the paths are only followed for what they can tell: a Variant local, an addition of a Variant, a Variant the procedure assigns.
        ErrorHandlingStates? states = null;
        if (model.IsFullyAnalyzed && (variantLocals.Count > 0 || accesses.Additions.Any(each => IsVariant(each.Addition))
            || accesses.Definitions.Any(definition => definition is { Kind: VariableDefinitionKind.Assignment, Expression: { } target } && IsVariant(target))))
        {
            var graph = ControlFlowGraph.Of(instructions, model);
            states = graph.Imprecision.HasFlag(ControlFlowImprecision.UnresolvedJump) ? null : ErrorHandlingStates.Of(graph);
        }

        var values = new ValueSubtypes(model, accesses, states, automaticLocals ?? variantLocals,
            scopes.TryGetScope(model.Procedure.Uri, out var scope) ? scope.EnclosingModuleDirectives()?.Base ?? 0 : 0);
        var concatenations = ImmutableDictionary.CreateBuilder<SyntaxNodeId, bool>();
        // in the order of the instructions, and from the last within each: each addition finds what the ones before it, and those it is made of, give.
        foreach (var (offset, addition) in accesses.Additions.Reverse().OrderBy(each => each.Offset))
        {
            if (model.Expressions.TryGetValue(addition.Identity, out var fact) && fact.DeclaredType is null or VBVariantType or VBUnknownType or VBStringType)
            {
                concatenations[addition.Identity] = fact.DeclaredType is VBStringType || values.IsConcatenation(addition, offset);
            }
        }

        var reads = new List<VariantReadFact>();
        var readSubtypes = ImmutableDictionary.CreateBuilder<SyntaxNodeId, VBType>();
        if (states is null)
        {
            return new Result([], readSubtypes.ToImmutable(), ImmutableDictionary<SemanticId, VariantSubtypes>.Empty, concatenations.ToImmutable());
        }

        foreach (var use in accesses.Uses.Where(use => !states.At(use.Offset).IsEmpty))
        {
            // a write to a part of the variable reads the rest of it, and passing it by reference may be how it is given a value: neither reads its subtype.
            var isLocal = variantLocals.Contains(use.Variable);
            if (use.Expression is not SimpleNameExpressionNode name || !isLocal && !IsVariant(name)
                || accesses.DefinitionsAt(use.Offset).Any(definition => definition.Variable == use.Variable && !definition.IsComplete))
            {
                continue;
            }

            var (definitions, held) = values.ReadOf(use.Variable, use.Offset);
            var read = VariantSubtypes.OfTypes(held.Listed());
            if (isLocal)
            {
                reads.Add(new VariantReadFact(use.Variable.Uri, name.IdentifierName, name.SourceLocation, read));
            }

            // an evaluation in written order holds, at the read, what the last definition written before it left. When the subtype is not known, that is the best
            // there is where that one alone reaches the read, and of a variable that code of another procedure may write.
            if (!read.IsComplete && (!isLocal || definitions is [var only] && only == accesses.Definitions
                .Where(definition => definition.Variable == use.Variable && definition.Offset < use.Offset)
                .MaxBy(definition => definition.Offset)))
            {
                continue;
            }

            readSubtypes[name.Identity] = read.OnlySubtype is not null ? OneOf(held.Types) : VBVariantType.TypeInfo;
        }

        var assigned = accesses.Definitions
            .Where(definition => variantLocals.Contains(definition.Variable)
                && definition.Kind is not VariableDefinitionKind.Entry && !states.At(definition.Offset).IsEmpty)
            .GroupBy(definition => definition.Variable)
            .ToImmutableDictionary(writes => writes.Key, writes => VariantSubtypes.OfTypes(writes.SelectMany(write => values.GivenBy(write).Listed())));

        return new Result(
            [.. reads.DistinctBy(read => read.Location.Range).OrderBy(read => read.Location.Range.Start)], readSubtypes.ToImmutable(), assigned,
            concatenations.ToImmutable());
    }

    // MS-VBAL §2.2: of the one type under its two names, the one that says LongPtr, whichever is written first.
    private static VBType OneOf(IReadOnlyList<VBType?> subtypes)
        => subtypes.FirstOrDefault(type => DeclaredTypeKinds.IsLongPtr(type) == true && type!.Equals(subtypes[0])) ?? subtypes[0]!;

    // what is known of the subtypes a value may have: some of them, whether they are all, and whether it may be Null, which + and most functions of the library
    // make Null of anything (MS-VBAL §5.6.9.3). An object stands for the value of its default member, which may be Null.
    private sealed record class Held(ImmutableArray<VBType> Types, bool IsComplete, bool MayBeNull)
    {
        public static Held Nothing { get; } = new([], IsComplete: true, MayBeNull: false);
        public static Held NotKnown { get; } = new([], IsComplete: false, MayBeNull: true);
        public static Held NotNull { get; } = new([], IsComplete: false, MayBeNull: false);

        public static Held Of(VBType type) => new([type is VBFixedStringType ? VBStringType.TypeInfo : type], IsComplete: true, type is VBNullType || IsObject(type));

        public static bool IsObject(VBType type) => type is VBObjectType or VBClassType;

        // MS-VBAL §2.2: two types that differ by the name LongPtr alone are equal, and both are kept.
        public Held Or(Held other) => new(
            [.. Types, .. other.Types.Where(type => !Types.Any(held => held.Equals(type) && DeclaredTypeKinds.IsLongPtr(held) == DeclaredTypeKinds.IsLongPtr(type)))],
            IsComplete && other.IsComplete, MayBeNull || other.MayBeNull);

        public bool IsMoreThan(Held other) => Types.Length > other.Types.Length || IsComplete != other.IsComplete || MayBeNull != other.MayBeNull;

        // the value a Let-assignment gives: that of an object's default member, in place of the object (MS-VBAL §5.4.3.8).
        public Held LetCoerced() => Types.Any(IsObject) ? new([.. Types.Where(type => !IsObject(type))], IsComplete: false, MayBeNull: true) : this;

        // as VariantSubtypes takes them: null for the subtype of a value that is not known.
        public IEnumerable<VBType?> Listed() => IsComplete && Types.Length > 0 ? Types : Types.Append<VBType?>(null);
    }

    // the subtypes of the values of a procedure's expressions. A read is what the definitions that reach it give, and a definition what the reads in its value
    // give: a loop makes them go round, and they are found again until none has more. Without states, no path is known, and no variable's value is.
    private sealed class ValueSubtypes(
        ProcedureSemanticModel model, DefinitionsAndUses accesses, ErrorHandlingStates? states, IReadOnlySet<SemanticId> automaticLocals, int optionBase)
    {
        // the most steps into a variable that are followed: v = v(0) in a loop goes one deeper every time.
        private const int Depth = 8;

        private readonly Dictionary<(int Offset, SemanticId Variable, string Path), Read> _reads = [];
        private readonly Dictionary<SyntaxNodeId, Held> _additions = [];
        private readonly Lazy<Dictionary<SyntaxNodeId, ArgumentFact>> _arguments = new(
            () => model.Arguments.DistinctBy(argument => argument.Argument).ToDictionary(argument => argument.Argument));

        // the rounds that ended with nothing more to find: what they read is final.
        private readonly HashSet<int> _settled = [];

        private int _round;
        private bool _isStale;

        private sealed class Read(IReadOnlyList<VariableDefinition> definitions, bool areAll)
        {
            public IReadOnlyList<VariableDefinition> Definitions => definitions;
            public bool AreAll => areAll;
            public Held Held { get; set; } = Held.Nothing;
            public int Round { get; set; }
        }

        // MS-VBAL §5.6.9.3.2; RD-VBAL §5.6.9.3.2: the addition is a concatenation when it is of every two subtypes its operands may have.
        public bool IsConcatenation(VBBinaryOperatorExpressionNode addition, int offset)
            => (_additions[addition.Identity] = Settled(() => HeldBy(addition, [], offset))) is { IsComplete: true, Types: [VBStringType] };

        public (IReadOnlyList<VariableDefinition> Definitions, Held Held) ReadOf(SemanticId variable, int offset)
        {
            var whole = new VariablePart(variable, []);
            var held = Settled(() => HeldBy(whole, offset));
            return (_reads[(offset, variable, string.Empty)].Definitions, held);
        }

        public Held GivenBy(VariableDefinition definition) => Settled(() => GivenBy(definition, []));

        private Held Settled(Func<Held> find)
        {
            Held held;
            do
            {
                _round++;
                _isStale = false;
                held = find();
            }
            while (_isStale);
            _settled.Add(_round);
            return held;
        }

        private Held HeldBy(VariablePart part, int offset)
        {
            if (states is null || part.Path.Length > Depth)
            {
                return Held.NotKnown;
            }

            var key = (offset, part.Variable, string.Concat(part.Path.Select(step => step ?? "()")));
            if (!_reads.TryGetValue(key, out var read))
            {
                var (definitions, areAll) = DefinitionsOf(part, offset);
                // an argument the instruction itself passes by reference may be written before the variable is read.
                areAll &= !accesses.DefinitionsAt(offset).Any(definition => definition.Variable == part.Variable && IsArgument(definition)
                    && part.WrittenAt(definition.Path).MayOverlap && !IsLibraryArgument(definition));
                _reads.Add(key, read = new Read(definitions, areAll));
            }

            if (read.Round == _round || _settled.Contains(read.Round))
            {
                return read.Held;
            }

            // a value made of thousands of others, each in the one before: no more is known of it.
            if (!RuntimeHelpers.TryEnsureSufficientExecutionStack())
            {
                return Held.NotKnown;
            }

            read.Round = _round;
            var held = read.Definitions.Aggregate(read.AreAll ? read.Held : read.Held.Or(Held.NotKnown), (all, definition) => all.Or(GivenBy(definition, part.Path)));
            if (held.IsMoreThan(read.Held))
            {
                read.Held = held;
                _isStale = true;
            }

            return held;
        }

        private (IReadOnlyList<VariableDefinition> Definitions, bool AreAll) DefinitionsOf(VariablePart part, int offset)
            => ReachingDefinitions.Before(states!, accesses, offset, part,
                isSeenByCallees: part.Variable != model.Procedure && accesses.OutliveTheActivation.Contains(part.Variable));

        private bool IsArgument(VariableDefinition definition)
            => definition.Expression is { } argument && model.Expressions.TryGetValue(argument.Identity, out var fact)
               && fact.Flags.HasFlag(ValueExpressionSemanticFlags.PassedAsArgument);

        // a function of the library is given the variable to read it, whatever its declaration says, unless its type library takes it by reference: Len(v).
        private bool IsLibraryArgument(VariableDefinition definition)
            => IsArgument(definition) && _arguments.Value.TryGetValue(definition.Expression!.Identity, out var argument)
               && argument is { IsLibrary: true, Mechanism: ParameterKind.ExplicitByVal };

        // the subtypes a definition gives the part of its variable at a path.
        private Held GivenBy(VariableDefinition definition, ImmutableArray<string?> path)
        {
            if (definition.Kind is VariableDefinitionKind.Entry)
            {
                return definition.Variable == model.Procedure || automaticLocals.Contains(definition.Variable) ? Held.Of(VBEmptyType.TypeInfo) : Held.NotKnown;
            }

            if (IsLibraryArgument(definition))
            {
                return Held.Nothing;
            }

            if (definition.Path.Length > path.Length)
            {
                return Held.NotKnown;
            }

            var rest = path.RemoveRange(0, definition.Path.Length);
            // an element is Let-coerced to the type of its array's elements (MS-VBAL §5.4.3.8), which a Variant that holds the array doesn't declare.
            if (rest.IsEmpty && definition.Expression is IndexExpressionNode { Callee: var array } && DeclaredTypeOf(array) is null)
            {
                return ItemTypesIn(array, definition.Offset).Aggregate(Held.Nothing, (all, item) => all.Or(item switch
                {
                    null => Held.NotKnown,
                    VBVariantType => ValueGivenBy(definition, rest),
                    _ => Held.IsObject(item) ? Held.NotKnown : Held.Of(item),
                }));
            }

            return ValueGivenBy(definition, rest);
        }

        // the type of the elements of each array a Variant may hold: null for one that is not known.
        private IEnumerable<VBType?> ItemTypesIn(ExpressionNode array, int offset)
        {
            if (accesses.PartOf(offset, array) is not { } part)
            {
                return [null];
            }

            var (definitions, areAll) = DefinitionsOf(part, offset);
            // an element that is written, and a ReDim Preserve, leave the array of the type it is; an Empty initial value has no element to write.
            var arrays = definitions.Where(definition => definition.Path.Length <= part.Path.Length
                    && !(definition.Kind is VariableDefinitionKind.Entry && automaticLocals.Contains(definition.Variable))
                    && accesses.Instructions.Items.ElementAtOrDefault(definition.Offset)?.Node is not RedimDeclarationNode { IsPreserve: true, AsType: null, TypeHint: null })
                .Select(definition => definition.Path.Length == part.Path.Length && definition.Offset >= 0
                    ? accesses.Instructions.Items[definition.Offset].Node switch
                    {
                        RedimDeclarationNode { AsType: null, TypeHint: null } => VBVariantType.TypeInfo,
                        AssignmentStatementNode { Value: ArrayExpressionNode } => VBVariantType.TypeInfo,
                        AssignmentStatementNode assignment when DeclaredTypeOf(assignment.Value) is VBArrayType { ItemType: var item } => item,
                        AssignmentStatementNode { Value: IndexExpressionNode { Callee: var called } }
                            when model.Expressions.GetValueOrDefault(called.Identity)?.Binding is { } binding
                                && StdLibSymbolReader.QualifiedNameOf(binding.Uri)?.ToUpperInvariant() is "STRINGS.SPLIT" or "STRINGS.FILTER" => VBStringType.TypeInfo,
                        _ => (VBType?)null,
                    }
                    : null);
            return areAll ? arrays : arrays.Append(null);
        }

        // what the statement that a definition is of gives, or a part of it.
        private Held ValueGivenBy(VariableDefinition definition, ImmutableArray<string?> rest)
        {
            return accesses.Instructions.Items[definition.Offset].Node switch
            {
                AssignmentStatementNode assignment when !ReferenceEquals(assignment.Target, definition.Expression) => Held.NotKnown,
                AssignmentStatementNode { Kind: AssignmentKind.Set } assignment
                    => rest.IsEmpty && DeclaredTypeOf(assignment.Value) is { } type ? Held.Of(type) : Held.NotKnown,
                AssignmentStatementNode assignment when rest.IsEmpty || assignment.Kind is AssignmentKind.ImplicitLet or AssignmentKind.ExplicitLet
                    => HeldBy(assignment.Value, rest, definition.Offset).LetCoerced(),
                // the elements of an array of another type than Variant are of a declared type, unless a Variant holds the array.
                RedimDeclarationNode { AsType: null, TypeHint: null } redim when !rest.IsEmpty && ReferenceEquals(redim.Target, definition.Expression)
                    => Held.Of(VBEmptyType.TypeInfo),
                KeywordStatementNode { Token: Tokens.Erase } erase when !rest.IsEmpty && erase.Inputs.Any(input => ReferenceEquals(input, definition.Expression))
                    => Held.Of(VBEmptyType.TypeInfo),
                _ => Held.NotKnown,
            };
        }

        private VBType? DeclaredTypeOf(SyntaxNode expression)
            => model.Expressions.TryGetValue(expression.Identity, out var fact) && fact.DeclaredType is not (VBVariantType or VBUnknownType) ? fact.DeclaredType : null;

        // the subtypes of the value of an expression, or of the part of that value at a path.
        private Held HeldBy(ExpressionNode expression, ImmutableArray<string?> path, int offset)
        {
            if (expression is NamedArgumentNode named)
            {
                return HeldBy(named.Value, path, offset);
            }

            var fact = model.Expressions.GetValueOrDefault(expression.Identity);
            if (path.IsEmpty)
            {
                if (_additions.TryGetValue(expression.Identity, out var found))
                {
                    return found;
                }

                if ((DeclaredTypeOf(expression) ?? fact?.ConstantValue?.TypeInfo) is { } type)
                {
                    // an object is read as its default member (MS-VBAL §5.6.2.2), of the type that is declared as.
                    return !Held.IsObject(type) ? Held.Of(type)
                        : fact?.DefaultMember is { TypeKind: DeclaredTypeKind.Intrinsic, IsArray: false, DeclaredType: VBTypeNames.VBString } ? Held.Of(VBStringType.TypeInfo)
                        : Held.NotKnown;
                }
            }
            else if (DeclaredTypeOf(expression) is VBArrayType { ItemType: not (VBVariantType or VBUnknownType) and var item } && path.Length == 1)
            {
                return Held.IsObject(item) ? Held.NotKnown : Held.Of(item);
            }

            switch (expression)
            {
                case VBUnaryOperatorExpressionNode { Token: OperatorSymbolNames.UnaryArithmeticPrecedenceOp or OperatorSymbolNames.UnaryLetCoerceOp } parentheses:
                    return HeldBy(parentheses.Operand, path, offset);
                case ArrayExpressionNode array when !path.IsEmpty:
                    return ElementsOf(array.Elements, optionBase, path, offset);
                case VBBinaryOperatorExpressionNode binary:
                    return ResultOf(binary, offset);
                // the element of an array has no binding: what is bound is a call.
                case IndexExpressionNode { Callee: var called } index when fact?.Binding is not null:
                    return ResultOf(called, index.Arguments, path, offset);
                default:
                    return accesses.PartOf(offset, expression) is { } part ? HeldBy(part with { Path = part.Path.AddRange(path) }, offset)
                        : expression is IndexExpressionNode element ? HeldBy(element.Callee, path.Insert(0, accesses.ElementOf(element)), offset)
                        : ResultOf(expression, [], path, offset);
            }
        }

        private Held ResultOf(VBBinaryOperatorExpressionNode operation, int offset)
        {
            // MS-VBAL §5.6.9.4: & is a String, but for two operands that are Null. The right operand is looked at first: a text built up of many has them on the left.
            var right = HeldBy(operation.Right, [], offset);
            if (operation.Token == Tokens.ConcatOp && !right.MayBeNull)
            {
                return Held.Of(VBStringType.TypeInfo);
            }

            var left = HeldBy(operation.Left, [], offset);
            if (operation.Token == Tokens.ConcatOp && !left.MayBeNull)
            {
                return Held.Of(VBStringType.TypeInfo);
            }

            var other = left.MayBeNull || right.MayBeNull ? Held.NotKnown : Held.NotNull;
            if (operation.Token != Tokens.AdditionOp || !left.IsComplete || !right.IsComplete)
            {
                return other;
            }

            // a number is given no type of its own: a Variant's widens when it overflows.
            return left.Types.SelectMany(_ => right.Types, (one, another) => OperationPlanner.ForValues(Tokens.AdditionOp, one, another).EffectiveType)
                .Aggregate(Held.Nothing, (all, type) => all.Or(type is VBStringType or VBNullType ? Held.Of(type) : other));
        }

        // what a function of the standard library returns, when it is declared Variant (MS-VBAL §6.1.2). Any other call is not known.
        private Held ResultOf(ExpressionNode called, ImmutableArray<ExpressionNode> arguments, ImmutableArray<string?> path, int offset)
        {
            if (called is MemberAccessExpressionNode { Owner: var owner } && (owner is null
                    || model.Expressions.GetValueOrDefault(owner.Identity)?.Classification is not ExpressionClassification.Namespace)
                || model.Expressions.GetValueOrDefault(called.Identity) is not { Binding: { } binding } fact
                || StdLibSymbolReader.QualifiedNameOf(binding.Uri)?.ToUpperInvariant() is not { } name)
            {
                return Held.NotKnown;
            }

            ExpressionNode? Argument(int position, string parameter)
                => arguments.OfType<NamedArgumentNode>().FirstOrDefault(named => named.Name.Equals(parameter, StringComparison.OrdinalIgnoreCase))
                    ?? (arguments.ElementAtOrDefault(position) is { } given and not (NamedArgumentNode or MissingArgumentNode) ? given : null);
            Held Given(int position, string parameter) => Argument(position, parameter) is { } argument ? HeldBy(argument, [], offset) : Held.Nothing;

            if (!path.IsEmpty)
            {
                return name switch
                {
                    "STRINGS.SPLIT" or "STRINGS.FILTER" when path.Length == 1 => Held.Of(VBStringType.TypeInfo),
                    "_HIDDENMODULE.ARRAY" => ElementsOf(arguments, 0, path, offset),
                    _ => Held.NotKnown,
                };
            }

            switch (name)
            {
                case "CONVERSION.CVAR":
                    return Given(0, "expression").LetCoerced();
                case "INTERACTION.IIF":
                    return Given(1, "truePart").Or(Given(2, "falsePart"));
                case "INTERACTION.GETSETTING":
                    return Held.Of(VBStringType.TypeInfo).Or(Given(3, "defaultValue"));
                case "DATETIME.NOW" or "DATETIME.DATE" or "DATETIME.TIME":
                    return Held.Of(VBDateType.TypeInfo);
                // these give Null, or whatever they are given, when no argument is Null.
                case "INTERACTION.CHOOSE" or "INTERACTION.SWITCH" or "INTERACTION.CALLBYNAME" or "INTERACTION.GETJSONSETTING" or "INTERACTION.MACSCRIPT":
                    return Held.NotKnown;
            }

            // any other is Null when an argument it takes as a Variant is; one it takes as another type cannot be (error 94).
            if (arguments.Any(argument => argument is not MissingArgumentNode && IsTakenAsVariant(argument) && HeldBy(argument, [], offset).MayBeNull))
            {
                return Held.NotKnown;
            }

            var isText = fact.StringForm is not null || name == "INTERACTION.PARTITION"
                || name == "STRINGS.STRCONV" && Argument(1, "conversion") is { } conversion
                    && model.Expressions.GetValueOrDefault(conversion.Identity)?.ConstantValue is VBNumericTypedValue constant
                    && ((int)constant.AsDouble & (int)VBStrConv.VBFromUnicode) == 0;
            return isText ? Held.Of(VBStringType.TypeInfo) : Held.NotNull;
        }

        // what the array of the values has at the path: the element a constant subscript names, or any of them.
        private Held ElementsOf(ImmutableArray<ExpressionNode> values, int lowerBound, ImmutableArray<string?> path, int offset)
            => values.Where((_, index) => path[0] is not { } element || element == $"({index + lowerBound})")
                .Aggregate(Held.Nothing, (all, value) => all.Or(HeldBy(value, path.RemoveAt(0), offset)));

        private bool IsTakenAsVariant(ExpressionNode argument)
            => !_arguments.Value.TryGetValue((argument is NamedArgumentNode named ? named.Value : argument).Identity, out var given)
               || given.IsParamArray || given.ParameterType == VBTypeNames.VBVariant;
    }
}
