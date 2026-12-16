using RDCore.SDK.Model.Symbols;
using RDCore.SDK.Model.Symbols.VBProject;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Model.Types;
using RDCore.SDK.Model.Types.Abstract;

namespace RDCore.Runtime.Semantics;

/// <summary>
/// The type a parameter is declared as, as the composition has it where the member is used.
/// </summary>
/// <remarks>
/// A library is read a class at a time: a member's parameter of the class that declares the member names a class that is not read yet, and is declared as the
/// name qualified by the library (<see cref="VBUnresolvedType"/>). It is resolved where the member is used, in the library that qualifies it
/// (<see cref="CurrentTypes"/>). Every read of a parameter's type that decides what an argument is given, or what an omitted one is, asks here.
/// </remarks>
internal static class ParameterTypes
{
    /// <summary>
    /// The type of <paramref name="parameter"/> as the composition has it now; its declared type when that is not a name still to resolve.
    /// </summary>
    /// <remarks>
    /// Only a <see cref="VBUnresolvedType"/> is asked of <see cref="CurrentTypes"/>: it gives any other type as it is, a class by looking it up again, which
    /// every call would pay for.
    /// </remarks>
    /// <param name="resolver">The resolver names are bound by, as the composition has it now.</param>
    /// <param name="parameter">The parameter of the member in use.</param>
    internal static VBType Current(ISymbolResolver? resolver, VBParameterSymbol parameter)
        => parameter.ResolvedType is VBUnresolvedType unresolved ? CurrentTypes.Of(resolver, unresolved) : parameter.ResolvedType;
}
