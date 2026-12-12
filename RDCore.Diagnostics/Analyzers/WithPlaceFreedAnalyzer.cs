using OmniSharp.Extensions.LanguageServer.Protocol.Models;
using RDCore.Diagnostics.Model;
using RDCore.SDK.Extensibility.Diagnostics;
using RDCore.SDK.Model.AST.Abstract;
using RDCore.SDK.Model.AST.Declarations;
using RDCore.SDK.Model.AST.Expressions;
using RDCore.SDK.Model.AST.Statements;
using RDCore.SDK.Model.Source;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Platform.Protocol;

namespace RDCore.Diagnostics.Analyzers;

/// <summary>
/// <c>RDC11055</c>: a statement inside a <c>With</c> block that frees or replaces the dynamic array the block's place is in, where MS-VBA raises no error 10
/// and keeps reading the memory it has freed.
/// </summary>
/// <remarks>
/// <para>
/// Observed in Excel, and the only two shapes it measured: an <c>Erase</c> of a fixed array reached through blocks nested in each other (<c>With f(0)</c>,
/// <c>With .Dyn(1)</c>, <c>Erase f</c>), and an assignment of the record that holds the dynamic array (<c>a(0) = r</c>, <c>f(0) = r</c> and <c>d = r</c> in a
/// block on <c>.Dyn(1)</c> of it). Neither is refused, because no block's own expression locks what the statement frees: a block locks the arrays its own
/// expression subscripts, and a fixed one only when a resizable one comes after it in that same expression. <c>With f(0).Dyn(1)</c> as one block locks
/// <c>f</c>, MS-VBA raises 10 and so does RD-VBA, and it is not reported. RD-VBA keeps the old element in the inner block.
/// </para>
/// <para>
/// A place is followed from its root name, which is found by the binding of its <see cref="ExpressionFactDto"/>, not by how it is written. The array of a
/// name or a field is resizable or fixed as its declaration in the module is: when that is not the module's, nothing is reported.
/// </para>
/// </remarks>
internal sealed class WithPlaceFreedAnalyzer : IModuleAnalyzer
{
    public IReadOnlyList<RDCoreDiagnosticCode> Codes => [RDCoreDiagnosticId.WithPlaceFreedInsideTheBlock.ToCode()];

    public IEnumerable<AnalyzerFinding> Analyze(ModuleAnalysisContext context)
    {
        if (context.ParseResult.SyntaxTree is not { } module || context.Semantics is not { } semantics)
        {
            return [];
        }

        var places = new Places(module, semantics);
        var blocks = module.Descendants().OfType<WithStatementNode>().ToList();
        return blocks
            .SelectMany(block => block.Descendants().Where(IsFreeing).Select(statement => (statement, block)))
            .GroupBy(pair => pair.statement.Identity)
            .Where(group => places.FreesThePlaceOf(group.First().statement, [.. group.Select(pair => pair.block)]))
            .Select(group => new AnalyzerFinding(
                RDCoreDiagnosticId.WithPlaceFreedInsideTheBlock.ToCode(), group.First().statement.SourceLocation.Range, DiagnosticSeverity.Warning,
                RDCoreDiagnosticsResources.WithPlaceFreedInsideTheBlock_Message));
    }

    private static bool IsFreeing(SyntaxNode node)
        => node is KeywordStatementNode { Inputs: [SimpleNameExpressionNode] } erase && string.Equals(erase.Token, "Erase", StringComparison.OrdinalIgnoreCase)
            || node is AssignmentStatementNode { Kind: AssignmentKind.ImplicitLet or AssignmentKind.ExplicitLet };

    // the places of the With blocks of a module, as the static pass bound the names written in them.
    private sealed class Places(ModuleNode module, ModuleSemanticsDto semantics)
    {
        private readonly Dictionary<SyntaxNodeId, ExpressionFactDto> _facts
            = semantics.Procedures.SelectMany(procedure => procedure.Expressions).DistinctBy(fact => fact.Node).ToDictionary(fact => fact.Node);

        // whether a statement, in the blocks it is in (the outermost first), frees what the place of one of them is in, with no block's own expression
        // locking it.
        public bool FreesThePlaceOf(SyntaxNode statement, IReadOnlyList<WithStatementNode> enclosing)
        {
            var own = enclosing.Select(block => Steps(block.WithExpression, [])).ToList();
            var placeOf = new List<List<ExpressionNode>?>();
            foreach (var block in enclosing)
            {
                placeOf.Add(Steps(block.WithExpression, placeOf.Count == 0 ? [] : placeOf[^1] ?? []));
            }

            return statement switch
            {
                KeywordStatementNode { Inputs: [SimpleNameExpressionNode erased] }
                    => IsFixedArray(erased) && placeOf.Any(place => Reaches(place, erased)) && !own.Any(steps => Reaches(steps, erased)),
                AssignmentStatementNode { Target: var target }
                    => Steps(target, placeOf[^1] ?? []) is { Count: 1 or 2 } held && IsOneOfTheMeasuredRoots(held) && placeOf.Any(place => Holds(place, held)),
                _ => false,
            };
        }

        // the names, members and subscripts of an expression written from its root; a leading dot continues from the place of the block it is in.
        private static List<ExpressionNode>? Steps(ExpressionNode expression, List<ExpressionNode> enclosing) => expression switch
        {
            SimpleNameExpressionNode => [expression],
            MemberAccessExpressionNode { Owner: null } => [.. enclosing, expression],
            MemberAccessExpressionNode { Owner: { } owner } => Steps(owner, enclosing) is { } owned ? [.. owned, expression] : null,
            IndexExpressionNode index => Steps(index.Callee, enclosing) is { } called ? [.. called, expression] : null,
            _ => null,
        };

        // a place that starts with the fixed array a statement erases, subscripts it, and has a resizable array's subscript after it.
        private bool Reaches(List<ExpressionNode>? place, SimpleNameExpressionNode erased)
            => place is { Count: >= 3 } && place[0] is SimpleNameExpressionNode root && place[1] is IndexExpressionNode && SameBinding(root, erased)
                && place.Skip(2).Any(IsResizableSubscript);

        // a place that starts with the record a statement assigns, and then goes into a resizable array field of it: [a, a(0)] or [f, f(0)] or [d], then
        // .Dyn, then .Dyn(1).
        private bool Holds(List<ExpressionNode>? place, List<ExpressionNode> held)
            => place is { } && place.Count >= held.Count + 2 && held.Select((step, at) => Same(step, place[at])).All(same => same)
                && place[held.Count] is MemberAccessExpressionNode && place.Skip(held.Count).Any(IsResizableSubscript);

        // the three shapes measured: an element of an array variable, and a record variable.
        private bool IsOneOfTheMeasuredRoots(List<ExpressionNode> held)
            => held is [SimpleNameExpressionNode] or [SimpleNameExpressionNode, IndexExpressionNode];

        private bool IsResizableSubscript(ExpressionNode step)
            => step is IndexExpressionNode { Callee: var callee } && IsArray(callee) && IsResizable(callee) == true;

        private bool IsFixedArray(SimpleNameExpressionNode name) => IsArray(name) && IsResizable(name) == false;

        private bool IsArray(ExpressionNode node) => _facts.TryGetValue(node.Identity, out var fact) && fact.IsArray;

        private Uri? BindingOf(ExpressionNode node) => _facts.TryGetValue(node.Identity, out var fact) ? fact.Binding : null;

        private bool SameBinding(ExpressionNode left, ExpressionNode right)
            => BindingOf(left) is { } binding && binding.AbsoluteUri == BindingOf(right)?.AbsoluteUri;

        // the same place written twice, from the symbols its names are bound to; a subscript is the same only when it is the same constant or the same
        // variable.
        private bool Same(ExpressionNode left, ExpressionNode right) => (left, right) switch
        {
            (SimpleNameExpressionNode, SimpleNameExpressionNode) or (MemberAccessExpressionNode, MemberAccessExpressionNode) => SameBinding(left, right),
            (IndexExpressionNode a, IndexExpressionNode b) => a.Arguments.Length == b.Arguments.Length
                && a.Arguments.Zip(b.Arguments).All(pair => pair is (LiteralExpressionNode, LiteralExpressionNode)
                    ? ExpressionEquivalence.AreEquivalent(pair.First, pair.Second)
                    : pair is (SimpleNameExpressionNode, SimpleNameExpressionNode) && SameBinding(pair.First, pair.Second)),
            _ => false,
        };

        // whether the array a name or a field is declared as is resizable (Dim a() As T) or fixed (Dim f(1) As T), or null when its declaration is not one
        // of the module's with an array clause.
        private bool? IsResizable(ExpressionNode callee)
        {
            if (BindingOf(callee) is not { } binding)
            {
                return null;
            }

            var declared = semantics.Declarations.FirstOrDefault(declaration => declaration.Symbol.AbsoluteUri == binding.AbsoluteUri);
            var clause = declared is null
                ? module.Descendants().OfType<MemberDeclarationNode>()
                    .Where(type => type.MemberKind == MemberKind.UserDefinedType)
                    .SelectMany(type => type.Children.OfType<MemberDeclarationNode>().Select(field => (Type: type, Field: field)))
                    .Where(pair => string.Equals(
                        SymbolUri.PathOf(binding), $"{SymbolUri.ModuleNameOf(binding)}.{pair.Type.Name}]Type.{pair.Field.Name}", StringComparison.OrdinalIgnoreCase))
                    .Select(pair => pair.Field.Children.OfType<ArrayBoundsNode>().FirstOrDefault())
                    .FirstOrDefault()
                : module.Descendants().OfType<VariableDeclarationNode>()
                    .FirstOrDefault(variable => variable.NameRange == declared.Location.Range)?.Children.OfType<ArrayBoundsNode>().FirstOrDefault();
            return clause?.IsResizable;
        }
    }
}
