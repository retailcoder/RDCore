using RDCore.SDK.Model.Values.Runtime;
using RDCore.SDK.Runtime.Abstract.Execution;
using System.Runtime.CompilerServices;

namespace RDCore.Runtime.Execution.External.Application;

// the clipboard as a session's program holds it. What it says is the system's, so it keeps nothing; a program that has both libraries can name both objects.
internal sealed class SessionClipboard : ISessionGlobalObject
{
    private static readonly ConditionalWeakTable<IRuntimeSession, SessionClipboard> VisualBasic = [];
    private static readonly ConditionalWeakTable<IRuntimeSession, SessionClipboard> RDForms = [];

    public static SessionClipboard Of(IRuntimeSession session, bool rdForms) => (rdForms ? RDForms : VisualBasic).GetValue(session, _ => new SessionClipboard());

    VBRuntimeObjectId? ISessionGlobalObject.Object { get; set; }
}
