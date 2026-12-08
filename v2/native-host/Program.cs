// ─────────────────────────────────────────────────────────────────────────────
//  SlideNavigator AI v2.0 — Native Messaging Host
//  Program.cs — entry point
//
//  Replaces the VSTO C# add-in (BridgeServer.cs) from v1.0.
//  Communicates with the Office.js add-in via the Chrome Native Messaging
//  protocol over stdin/stdout instead of a local HTTP port.
//
//  Architecture change from v1.0:
//    v1.0:  Office.js add-in  →  HTTP POST localhost:5001  →  VSTO add-in
//    v2.0:  Office.js add-in  →  chrome.runtime.sendNativeMessage  →  this EXE
//
//  Build (self-contained single-file, Windows x64):
//    dotnet publish -r win-x64 -c Release
//    Output: publish\SlideNavigatorHost.exe  (~60 MB, zero external dependencies)
// ─────────────────────────────────────────────────────────────────────────────

using System;
using System.Runtime.Versioning;
using System.Threading;
using System.Threading.Tasks;

namespace SlideNavigatorHost;

[SupportedOSPlatform("windows")]
internal static class Program
{
    static async Task<int> Main(string[] args)
    {
        // ── Logger ────────────────────────────────────────────────────────────
        // CRITICAL: Logger must write to a FILE only — never to stdout or stderr.
        // Any stray byte on stdout corrupts the Native Messaging framing protocol
        // and causes the browser / Edge WebView2 relay to silently drop the connection.
        var logger = new Logger();
        logger.Info($"SlideNavigatorHost v{BuildInfo.Version} starting  pid={Environment.ProcessId}");
        logger.Info($"CommandLine: {Environment.CommandLine}");

        // ── PowerPoint COM bridge ─────────────────────────────────────────────
        var bridge = new PowerPointBridge(logger);

        // ── Graceful shutdown ─────────────────────────────────────────────────
        // When the host exits for any reason, delete the hidden zoom-duplicate
        // slides so the presentation file is not left in a dirty state.
        var cts = new CancellationTokenSource();

        AppDomain.CurrentDomain.ProcessExit += (_, _) =>
        {
            logger.Info("ProcessExit — running cleanup-zoom before exit");
            RunCleanupSync(bridge, logger);
        };

        Console.CancelKeyPress += (_, e) =>
        {
            e.Cancel = true;
            logger.Info("CancelKeyPress — running cleanup-zoom before exit");
            RunCleanupSync(bridge, logger);
            cts.Cancel();
        };

        // ── Native Messaging message loop ─────────────────────────────────────
        var host = new NativeMessagingHost(bridge, logger);
        try
        {
            await host.RunAsync(cts.Token);
        }
        catch (OperationCanceledException)
        {
            // Expected on clean shutdown — not an error
        }
        catch (Exception ex)
        {
            logger.Error($"Fatal error in message loop: {ex}");
            return 1;
        }

        logger.Info("SlideNavigatorHost exiting normally");
        return 0;
    }

    /// <summary>
    /// Runs cleanup-zoom on an STA thread and blocks until complete (or 5 s timeout).
    /// Must be synchronous because ProcessExit handlers have a limited time budget.
    /// </summary>
    private static void RunCleanupSync(PowerPointBridge bridge, Logger logger)
    {
        try
        {
            var thread = new Thread(() =>
            {
                try   { bridge.CleanupZoom(); }
                catch (Exception ex) { logger.Warning($"Cleanup-zoom during shutdown threw: {ex.Message}"); }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();

            // Allow up to 5 seconds; ProcessExit callbacks must finish quickly
            if (!thread.Join(5_000))
                logger.Warning("Cleanup-zoom did not finish within 5 s shutdown window");
        }
        catch (Exception ex)
        {
            logger.Warning($"RunCleanupSync outer exception: {ex.Message}");
        }
    }
}

/// <summary>Single source of truth for the host application version.</summary>
internal static class BuildInfo
{
    public const string Version = "2.0.0";
}
