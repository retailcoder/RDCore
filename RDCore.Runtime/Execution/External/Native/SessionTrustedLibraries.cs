using RDCore.SDK.Runtime.Abstract.Execution;
using System.Runtime.CompilerServices;

namespace RDCore.Runtime.Execution.External.Native;

// what a session has said about its trusted libraries: a library whose grant it cannot use is said once a session, however many runs and calls reach it,
// since the reason holds for the whole session.
internal sealed class SessionTrustedLibraries
{
    private static readonly ConditionalWeakTable<IRuntimeSession, SessionTrustedLibraries> Sessions = [];

    private readonly HashSet<string> _noticed = new(StringComparer.Ordinal);

    public static SessionTrustedLibraries Of(IRuntimeSession session) => Sessions.GetValue(session, _ => new SessionTrustedLibraries());

    // whether the library, canonical, has not been said yet; it has been once this answers true.
    public bool IsFirstNotice(string library)
    {
        lock (_noticed)
        {
            return _noticed.Add(library);
        }
    }
}
