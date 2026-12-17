using RDCore.SDK.Model.Values.Bindings;
using RDCore.SDK.Model.Values.Runtime;
using RDCore.SDK.Runtime.Abstract.Execution;
using RDCore.SDK.Runtime.Shared;

namespace RDCore.Runtime.Execution.Frames;

/// <summary>
/// The argument of a <c>ByRef</c> parameter that is a variable held in a cell of the caller's activation: the cell itself, which the
/// parameter's slot holds too, so that the parameter is a second name for the variable (<strong>MS-VBAL §5.3.1.11</strong>) without the variable being
/// given an address.
/// </summary>
/// <remarks>
/// What a <see cref="VBRuntimeReference"/> is with an address, this is with a cell: only the procedure invoker reads it, to lay the parameter out.
/// </remarks>
/// <param name="Cell">The cell of the caller's variable.</param>
/// <param name="ReferencedType">
/// The declared type of the caller's variable when the parameter, a <c>Variant</c>, does not have it (<see cref="CallStackFrame.TryGetReferencedType"/>);
/// <see langword="null"/> when it does.
/// </param>
internal sealed record class CellReference(IBindingHandle Cell, SDK.Model.Types.Abstract.VBType? ReferencedType = null) : IRuntimeValue
{
    /// <inheritdoc/>
    public object BoxedValue => Cell.Value.BoxedValue;

    /// <summary>
    /// Makes a call of a member of a library, which reads a variable at an address and not a cell: each cell reference among
    /// <paramref name="arguments"/> is given as the address of its cell, which a cell bound nowhere is lent for as long as the call runs.
    /// </summary>
    public static T CallAtAddresses<T>(IRuntimeSession session, IRuntimeValue[] arguments, int first, Func<IRuntimeValue[], T> call)
    {
        List<MemoryAddress>? lent = null;
        try
        {
            for (var index = first; index < arguments.Length; index++)
            {
                if (arguments[index] is CellReference shared)
                {
                    var size = shared.ReferencedType?.DefaultValue.Size ?? sizeof(long);
                    var address = (shared.Cell as IAddressedCell)?.Address;
                    if (address is null && session.Storage.TryAllocate(size, shared.Cell, out var made))
                    {
                        (lent ??= []).Add(made);
                        address = made;
                    }

                    arguments[index] = address is { } at ? new VBRuntimeReference(at, shared.ReferencedType) : shared.Cell.Value;
                }
            }

            return call(arguments);
        }
        finally
        {
            lent?.ForEach(address => session.Storage.TryDeallocate(address));
        }
    }
}
