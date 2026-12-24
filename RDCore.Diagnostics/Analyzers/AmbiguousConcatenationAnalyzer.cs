using OmniSharp.Extensions.LanguageServer.Protocol.Models;
using RDCore.Diagnostics.Model;
using RDCore.SDK.Model;
using RDCore.SDK.Model.AST.Abstract;
using RDCore.SDK.Model.AST.Expressions;
using RDCore.SDK.Model.Types;
using RDCore.SDK.Platform.Protocol;
using RDCore.SDK.Semantics;
using RDCore.SDK.Semantics.Runtime.Operators;
using RDCore.SDK.Extensibility.Diagnostics;

namespace RDCore.Diagnostics.Analyzers;

/// <summary>
/// <c>RDC11006</c>: the addition operator concatenates two <c>String</c> values (<strong>MS-VBAL §5.6.9.3.2</strong>), or a <c>String</c> and
/// <c>Empty</c>, as MS-VBA does.
/// </summary>
/// <remarks>
/// That the <em>effective type</em> of the operation is <c>String</c> is a fact the language core states about it
/// (<see cref="RDCore.SDK.Platform.Protocol.OperatorFactDto"/>): <c>+</c> then concatenates, which <c>&amp;</c> says without the reader having to know the types
/// of both operands. The evaluation follows no path, and what it finds in a <c>Variant</c> variable may be a number when the code runs, which <c>+</c> adds: the
/// addition of one is only reported when a <c>String</c>, or <c>Empty</c>, is all that reaches the read (<see cref="SDK.Semantics.Flow.VariantReadFact"/>). What
/// is <c>Empty</c> and is neither the literal nor such a read, an element of an array for one, is not reported either. Nothing is reported for a procedure that
/// was not evaluated.
/// </remarks>
internal sealed class AmbiguousConcatenationAnalyzer : IModuleAnalyzer
{
    public IReadOnlyList<RDCoreDiagnosticCode> Codes => [RDCoreDiagnosticId.AmbiguousConcatenation.ToCode()];

    public AnalysisPhase Phase => AnalysisPhase.Runtime;

    public IEnumerable<AnalyzerFinding> Analyze(ModuleAnalysisContext context)
    {
        if (context.ParseResult.SyntaxTree is not { } module || context.Semantics is not { } semantics)
        {
            return [];
        }

        var additions = module.Descendants().OfType<VBBinaryOperatorExpressionNode>().Where(binary => binary.Token == Tokens.AdditionOp)
            .DistinctBy(binary => binary.Identity).ToDictionary(binary => binary.Identity);

        var variants = semantics.Procedures.SelectMany(procedure => procedure.Expressions)
            .Where(fact => fact is { Classification: ExpressionClassification.Variable, DeclaredType: VBTypeNames.VBVariant }).Select(fact => fact.Node).ToHashSet();

        // whether the operand is a String or Empty whenever the code runs, as far as the facts say.
        bool IsNeverANumber(ExpressionNode operand, InputIndex index, OperatorFactDto addition, ProcedureSemanticsDto procedure) => operand switch
        {
            LiteralExpressionNode => true,
            SimpleNameExpressionNode when variants.Contains(operand.Identity)
                => (procedure.VariantReads ?? []).Any(read => read.Location.Range == operand.SourceLocation.Range
                    && read.Subtypes.OnlySubtype is VBTypeNames.VBString or VBTypeNames.VBEmpty),
            _ => !procedure.Runtime!.Conversions.Any(conversion => conversion.Node == addition.Node && conversion.Operand == index
                && conversion.Source == VBTypeNames.VBEmpty),
        };

        return semantics.Procedures
            .SelectMany(procedure => (procedure.Runtime?.Operations ?? [])
                .Where(op => op.Operator == Tokens.AdditionOp
                    && (op.ArithmeticOpSemanticFlags?.HasFlag(ArithmeticOperatorSemanticFlags.VBStringEffectiveType) ?? false)
                    && additions.TryGetValue(op.Node, out var addition)
                    && IsNeverANumber(addition.Left, InputIndex.BinaryLeftOperand, op, procedure)
                    && IsNeverANumber(addition.Right, InputIndex.BinaryRightOperand, op, procedure)))
            .Select(op => new AnalyzerFinding(
                RDCoreDiagnosticId.AmbiguousConcatenation.ToCode(),
                (op.OperatorLocation ?? op.Location).Range,
                DiagnosticSeverity.Information,
                AnalyzerMessages.Format(
                    RDCoreDiagnosticsResources.AmbiguousConcatenation_Message,
                    op.Operator)));
    }
}
