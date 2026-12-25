using RDCore.Runtime.LanguageCore.Instructions;
using RDCore.SDK.Semantics;

namespace RDCore.Runtime.LanguageCore.Flow;

/// <summary>
/// Tells whether an error raised in a procedure leaves it because no <c>On Error</c> statement of it handles one (<strong>MS-VBAL §5.4.4.1</strong>).
/// </summary>
/// <remarks>
/// <para>
/// <c>On Error GoTo</c> a label or a line number and <c>On Error Resume Next</c> handle an error; <c>On Error GoTo 0</c> and <c>On Error GoTo -1</c> handle
/// none. One such statement anywhere in the body is enough: what runs before it is not looked at.
/// </para>
/// <para>
/// A procedure none of whose instructions can raise an error (<see cref="ControlFlowGraph.CanRaise"/>) leaves none unhandled. No graph is built: with no
/// handler to reach, the instructions alone answer.
/// </para>
/// </remarks>
public static class UnhandledErrorsAnalysis
{
    /// <summary>
    /// Tells whether the procedure leaves errors unhandled.
    /// </summary>
    /// <param name="instructions">Its lowered body.</param>
    /// <param name="model">What the static pass found out about it.</param>
    /// <returns><see langword="true"/> when it has no handler and an instruction that can raise an error.</returns>
    public static bool Of(InstructionList instructions, ProcedureSemanticModel model)
    {
        if (instructions.Items.Any(instruction => instruction.Kind is InstructionKind.OnErrorGoTo or InstructionKind.OnErrorResumeNext))
        {
            return false;
        }

        var raiseFree = RaiseFreeAssignments.Of(instructions, model);
        return instructions.Items.Any(instruction => ControlFlowGraph.CanRaiseError(instruction.Kind) && !raiseFree.Contains(instruction.Offset));
    }
}
