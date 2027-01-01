using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging.Abstractions;
using Microsoft.Extensions.Options;
using NSubstitute;
using RDCore.LanguageServer;
using RDCore.LanguageServer.Debugging;
using RDCore.LanguageServer.Diagnostics;
using RDCore.LanguageServer.Parsing;
using RDCore.LanguageServer.Runtime;
using RDCore.LanguageServer.Symbols;
using RDCore.LanguageServer.Workspace.Services;
using RDCore.SDK.Client;
using RDCore.SDK.Extensibility;
using RDCore.SDK.Platform;
using RDCore.SDK.Server;
using RDCore.SDK.Server.Configuration;
using RDCore.SDK.Server.Progress;
using RDCore.SDK.Server.Services;
using RDCore.SDK.Server.Services.States;

namespace RDCore.Tests.LanguageServer;

/// <summary>
/// The language server starts its parse server and environment host before it discovers its extensions, and starts an extension only once the discovery,
/// which checks the extensions' files, is over. The server is run up to its pipe, which no client connects to.
/// </summary>
[TestClass]
public sealed class ChildrenStartBeforeDiscoveryTests
{
    private readonly List<string> _order = [];
    private readonly CancellationTokenSource _stop = new();
    private readonly WorkspaceSettled _settled = new();

    [TestMethod]
    public async Task TheCoreChildrenStartBeforeTheDiscovery_AndAnExtensionAfterIt()
    {
        await StartUpToItsPipeAsync(() => { });

        CollectionAssert.AreEqual(new[] { "parsing server", "environment host", "discovery begins", "discovery ends", "extension" }, _order);
    }

    // a server that stops while it discovers its extensions settles nothing, at once: its children are not left to wait out the discovery.
    [TestMethod]
    public async Task AServerThatStopsDuringTheDiscovery_CancelsWhatItsChildrenWaitFor()
    {
        var canceledDuringDiscovery = false;

        await StartUpToItsPipeAsync(() =>
        {
            _stop.Cancel();
            canceledDuringDiscovery = _settled.WaitAsync(CancellationToken.None).IsCanceled;
        });

        Assert.IsTrue(canceledDuringDiscovery);
    }

    private IRDCoreClientApp Child(string name)
    {
        var child = Substitute.For<IRDCoreClientApp>();
        child.When(started => started.RunAsync(Arg.Any<IServiceProvider>(), Arg.Any<string[]>())).Do(_ => _order.Add(name));
        child.WaitForTerminalAsync().Returns(new TaskCompletionSource().Task);
        return child;
    }

    private async Task StartUpToItsPipeAsync(Action duringDiscovery)
    {
        var state = Substitute.For<IServerStateProvider>();
        state.ProcessTokenSource.Returns(_stop);
        var transport = Substitute.For<ILanguageServerProtocolTransportLayer>();
        transport.ConfigureServer().Returns(_ =>
        {
            _stop.Cancel();
            throw new OperationCanceledException(_stop.Token);
        });

        var registered = new List<IRDCoreClientApp>();
        var extension = Child("extension");
        var parsingServer = Child("parsing server");
        var environmentHost = Child("environment host");
        var orchestration = Substitute.For<IPlatformOrchestrationService>();
        orchestration.ParsingService.Returns(parsingServer);
        orchestration.RuntimeEnvironment.Returns(environmentHost);
        orchestration.Extensions.Returns(registered);
        orchestration.When(service => service.RegisterExtension(Arg.Any<ExtensionInfo>(), Arg.Any<Func<RDCoreServerProxyFactory, IRDCoreClientApp>>()))
            .Do(_ => registered.Add(extension));

        // read as it is enumerated, as the platform's discovery is: an extension is given once it is checked, and the next is checked after.
        IEnumerable<ExtensionInfo> Discovery()
        {
            _order.Add("discovery begins");
            duringDiscovery();
            yield return new ExtensionInfo
            {
                Name = "Some.Extension.exe", Title = "Some.Extension", Version = new Version(1, 0), Publisher = "", PublisherWebUrl = "", Description = "",
                FileHash = "", Capabilities = [],
            };
            _order.Add("discovery ends");
        }

        var extensions = Substitute.For<IExtensionsProvider>();
        extensions.Discover().Returns(_ => Discovery());

        var documents = Substitute.For<IWorkspaceDocumentService>();
        var parsing = Substitute.For<IParsingClientService>();
        var diagnostics = Substitute.For<IDocumentDiagnosticsService>();
        var publisher = Substitute.For<IDiagnosticsPublisher>();
        using var app = new CoreLanguageServerApp(Options.Create(new SdkAppOptions()), state, Substitute.For<IPlatformCompositionService>(), orchestration,
            extensions, Substitute.For<IHealthCheckService<CoreLanguageServerApp>>(), transport, Substitute.For<IWorkspaceService>(), documents,
            Substitute.For<IWorkspaceProjects>(), parsing, Substitute.For<ISymbolSyncService>(), diagnostics, publisher,
            new EditStatusPublication(Substitute.For<IEditStatusMonitor>(), documents, parsing, diagnostics, publisher, NullLogger<EditStatusPublication>.Instance),
            Substitute.For<IClientInteractionRelay>(), Substitute.For<ISessionStopRelay>(), Substitute.For<IWorkProgressReporter>(),
            Substitute.For<IWorkspaceRefresh>(), NullLogger<CoreLanguageServerApp>.Instance, settled: _settled);

        await app.RunAsync(Substitute.For<IServiceProvider>(), []);
    }
}
