using RDCore.SDK.Model.AST.Abstract;
using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Model.Symbols.VBProject;
using System.Collections.Immutable;

namespace RDCore.Runtime.Semantics;

/// <summary>
/// The call of an accessor an assignment's target is (<strong>MS-VBAL §5.4.3.8</strong>, <strong>§5.4.3.9</strong>), as the declared types of the target
/// tell it before anything is evaluated.
/// </summary>
/// <param name="Scopes">The scopes the declarations were found in.</param>
/// <param name="IsCall">Whether the target is the call of an accessor; when it is not, the rest says nothing.</param>
/// <param name="Owner">What the accessor is called on; <see langword="null"/> for the object of the enclosing <c>With</c> block.</param>
/// <param name="Arguments">The arguments of the target, the value assigned not among them.</param>
/// <param name="IndexParameters">
/// The parameters the arguments are given to; empty when only the value of the target tells: a <c>Variant</c> holds an object or an array.
/// </param>
/// <param name="IsLateBound">Whether the accessor is called through an <c>Object</c> or a <c>Variant</c>.</param>
internal sealed record class AccessorCall(ScopeTree Scopes, bool IsCall, ExpressionNode? Owner, ImmutableArray<ExpressionNode> Arguments,
    ImmutableArray<VBParameterSymbol> IndexParameters, bool IsLateBound);
