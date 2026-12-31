using Microsoft.Extensions.Logging.Abstractions;
using NSubstitute;
using OmniSharp.Extensions.LanguageServer.Protocol.Models;
using OmniSharp.Extensions.LanguageServer.Protocol.Server;
using RDCore.LanguageServer.Diagnostics;
using RDCore.LanguageServer.Runtime;
using RDCore.LanguageServer.Symbols;
using RDCore.LanguageServer.Workspace;
using RDCore.LanguageServer.Workspace.Services;
using RDCore.LanguageServer.Workspace.States;
using RDCore.SDK.Server;
using RDCore.SDK.Server.Progress;

namespace RDCore.Tests.LanguageServer;

/// <summary>
/// A pull of every module while the workspace is being defined in the environment host: each module is asked about once the host is free.
/// </summary>
[TestClass]
public sealed class WorkspacePullDuringASyncTests
{
    // a cap on a hang, not a budget.
    private static readonly TimeSpan SafetyCap = TimeSpan.FromMinutes(5);

    private static readonly string Root = Path.Combine(Path.GetTempPath(), "rdcore-pull-during-sync-ws");

    private readonly ISymbolSyncService _symbols = Substitute.For<ISymbolSyncService>();

    // what is asked of the host, or waited for, in the order it is.
    private readonly List<string> _asked = [];

    private WorkspaceDiagnosticHandler Handler()
    {
        var documents = Substitute.For<IWorkspaceDocumentService>();
        documents.WorkspaceRoot.Returns(Root);
        documents.GetAllDocuments().Returns([new WorkspaceDocument("First.bas", Root, ""), new WorkspaceDocument("Second.bas", Root, "")]);
        var diagnostics = Substitute.For<IDocumentDiagnosticsService>();
        diagnostics.GetAsync(Arg.Any<Uri>(), Arg.Any<string?>(), Arg.Any<CancellationToken>(), Arg.Any<IProgress<WorkProgressStep>?>()).Returns(call =>
        {
            _asked.Add(Path.GetFileName(call.Arg<Uri>().LocalPath));
            return Task.FromResult(DocumentDiagnosticsResult.Fresh(1, []));
        });
        return new(documents, new DocumentStateProvider(NullLogger<DocumentStateProvider>.Instance), diagnostics, Substitute.For<IDocumentLifecycleService>(),
            _symbols, new WorkProgressReporter(), new IncomingDocumentChanges(), Substitute.For<ILanguageServerFacade>(),
            Substitute.For<OmniSharp.Extensions.JsonRpc.ISerializer>(), new OpenDialogs());
    }

    [TestMethod]
    [Timeout(600_000, CooperativeCancellation = true)]
    public async Task EachModule_IsAskedAbout_OnceTheHostIsFree()
    {
        // the host is free before the first module, and a sync has it before the second.
        var waitingForSecond = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var synced = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        _symbols.WhenNotHeldAsync(Arg.Any<CancellationToken>()).Returns(_ =>
        {
            _asked.Add("wait");
            if (_asked.Count == 1)
            {
                return Task.CompletedTask;
            }

            waitingForSecond.TrySetResult();
            return synced.Task;
        });

        var pull = Handler().Handle(new WorkspaceDiagnosticParams(), CancellationToken.None);
        // a pull that does not wait ends without asking to.
        _ = await Task.WhenAny(waitingForSecond.Task, pull).WaitAsync(SafetyCap);
        CollectionAssert.AreEqual(new[] { "wait", "First.bas", "wait" }, _asked, string.Join(" | ", _asked));

        synced.SetResult();
        var report = await pull.WaitAsync(SafetyCap);
        CollectionAssert.AreEqual(new[] { "wait", "First.bas", "wait", "Second.bas" }, _asked, string.Join(" | ", _asked));
        Assert.HasCount(2, report.Items);
    }

    [TestMethod]
    [Timeout(600_000, CooperativeCancellation = true)]
    public async Task APullTheClientCancels_WaitsNoLonger()
    {
        var waiting = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        _symbols.WhenNotHeldAsync(Arg.Any<CancellationToken>()).Returns(call =>
        {
            waiting.TrySetResult();
            return Task.Delay(Timeout.InfiniteTimeSpan, call.Arg<CancellationToken>());
        });
        using var cancelled = new CancellationTokenSource();

        var pull = Handler().Handle(new WorkspaceDiagnosticParams(), cancelled.Token);
        _ = await Task.WhenAny(waiting.Task, pull).WaitAsync(SafetyCap);
        await cancelled.CancelAsync();

        await Assert.ThrowsAsync<OperationCanceledException>(() => pull.WaitAsync(SafetyCap));
        Assert.IsEmpty(_asked);
    }
}
