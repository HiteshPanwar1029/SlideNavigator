// ─────────────────────────────────────────────────────────────────────────────
//  NativeMessagingHost.cs
//  Implements the Chrome Native Messaging wire protocol over stdin / stdout.
//
//  WIRE FORMAT (identical in both directions):
//    ┌─────────────────────────────┬──────────────────────────────────────────┐
//    │  4 bytes (uint32 LE)        │  N bytes (UTF-8 JSON payload)            │
//    │  length of JSON in bytes    │                                          │
//    └─────────────────────────────┴──────────────────────────────────────────┘
//
//  The host reads one framed message, dispatches it to PowerPointBridge,
//  then writes back exactly one framed response.  Loop repeats until stdin
//  reaches EOF (the browser / Edge WebView2 relay has closed the connection).
//
//  !! CRITICAL STDOUT RULE !!
//    Nothing may ever be written to stdout except framed JSON responses.
//    Console.Write, Console.WriteLine, Debug.Print — all forbidden.
//    Even a single stray byte corrupts the 4-byte length prefix that the
//    browser uses to delimit messages, breaking the entire protocol silently.
//    All diagnostics go to Logger (file only).
//
//  Chrome's hard message-size limit is 1 MB per message in either direction.
//  We honour that limit and return an error response for oversized messages.
// ─────────────────────────────────────────────────────────────────────────────

using System;
using System.IO;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Threading;
using System.Threading.Tasks;
using System.Runtime.Versioning;

namespace SlideNavigatorHost;

[SupportedOSPlatform("windows")]
internal sealed class NativeMessagingHost
{
    // Chrome's enforced upper limit for a single Native Messaging message
    private const int MaxMessageBytes = 1 * 1024 * 1024; // 1 MB

    private readonly PowerPointBridge _bridge;
    private readonly Logger           _logger;

    // stdout is written from a single async loop, but the lock ensures
    // correctness if we ever add background push notifications later.
    private readonly SemaphoreSlim _writeLock = new(1, 1);

    // Re-usable JSON serializer options — slightly faster than the static defaults
    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        WriteIndented = false,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
    };

    public NativeMessagingHost(PowerPointBridge bridge, Logger logger)
    {
        _bridge = bridge;
        _logger = logger;
    }

    // ─────────────────────────────────────────────────────────────────────────
    //  Main message loop
    // ─────────────────────────────────────────────────────────────────────────

    public async Task RunAsync(CancellationToken ct)
    {
        // Open the raw binary streams.
        // NEVER use Console.In / Console.Out — they add TextReader/Writer wrappers
        // with encoding translation and a potential BOM that corrupt the 4-byte
        // length prefix framing.
        await using var stdin  = Console.OpenStandardInput();
        await using var stdout = Console.OpenStandardOutput();

        _logger.Info("NativeMessagingHost: message loop started — waiting for first message");

        while (!ct.IsCancellationRequested)
        {
            // ── Step 1: read the 4-byte length prefix ─────────────────────────
            byte[]? lenBuf = await ReadExactAsync(stdin, 4, ct);
            if (lenBuf is null)
            {
                // stdin reached EOF — browser closed connection cleanly
                _logger.Info("NativeMessagingHost: stdin EOF — shutting down");
                return;
            }

            uint msgLen = BitConverter.ToUInt32(lenBuf, 0);

            if (msgLen == 0)
            {
                _logger.Warning("Received zero-length message — skipping");
                continue;
            }

            if (msgLen > MaxMessageBytes)
            {
                _logger.Warning($"Message length {msgLen} exceeds 1 MB limit — draining and returning error");
                await DrainAsync(stdin, (int)msgLen, ct);
                await WriteFramedAsync(stdout, ErrorPayload("Message exceeds 1 MB limit"), ct);
                continue;
            }

            // ── Step 2: read the JSON payload ─────────────────────────────────
            byte[]? msgBuf = await ReadExactAsync(stdin, (int)msgLen, ct);
            if (msgBuf is null)
            {
                _logger.Warning("NativeMessagingHost: stdin closed mid-message — shutting down");
                return;
            }

            string jsonIn = Encoding.UTF8.GetString(msgBuf);
            _logger.Debug($"RX {msgLen}B: {Cap(jsonIn, 300)}");

            // ── Step 3: dispatch and get a response ───────────────────────────
            string jsonOut;
            try
            {
                jsonOut = Dispatch(jsonIn);
            }
            catch (Exception ex)
            {
                _logger.Error($"Unhandled exception in Dispatch: {ex}");
                jsonOut = ErrorPayload(ex.Message);
            }

            _logger.Debug($"TX {jsonOut.Length}B: {Cap(jsonOut, 300)}");

            // ── Step 4: write the framed response ─────────────────────────────
            await WriteFramedAsync(stdout, jsonOut, ct);
        }
    }

    // ─────────────────────────────────────────────────────────────────────────
    //  Dispatcher — routes incoming JSON to the correct PowerPointBridge method
    // ─────────────────────────────────────────────────────────────────────────

    private string Dispatch(string json)
    {
        JsonNode? msg;
        try
        {
            msg = JsonNode.Parse(json);
        }
        catch (JsonException ex)
        {
            return ErrorPayload($"JSON parse error: {ex.Message}");
        }

        if (msg is null) return ErrorPayload("Null or empty message");

        string type = msg["type"]?.GetValue<string>() ?? string.Empty;
        _logger.Info($"Dispatch: type='{type}'");

        switch (type)
        {
            // ── ping ──────────────────────────────────────────────────────────
            case "ping":
                return _bridge.Ping();

            // ── goto ──────────────────────────────────────────────────────────
            case "goto":
            {
                var node = msg["slideIndex"];
                if (node is null)
                    return ErrorPayload("'goto' requires a 'slideIndex' field");
                if (!TryGetInt(node, out int idx))
                    return ErrorPayload("'slideIndex' must be an integer");
                return _bridge.Goto(idx);
            }

            // ── next ──────────────────────────────────────────────────────────
            case "next":
                return _bridge.Next();

            // ── prev ──────────────────────────────────────────────────────────
            case "prev":
                return _bridge.Prev();

            // ── skip-animations ───────────────────────────────────────────────
            // slideIndex is forwarded for logging; the bridge uses the view's
            // live current position via GetClickCount/GetClickIndex.
            case "skip-animations":
            {
                int idx = 0;
                var node = msg["slideIndex"];
                if (node is not null) TryGetInt(node, out idx);
                return _bridge.SkipAnimations(idx);
            }

            // ── prepare-zoom ──────────────────────────────────────────────────
            case "prepare-zoom":
                return _bridge.PrepareZoom();

            // ── cleanup-zoom ──────────────────────────────────────────────────
            case "cleanup-zoom":
                return _bridge.CleanupZoom();

            default:
                return ErrorPayload($"Unknown message type: '{type}'");
        }
    }

    // ─────────────────────────────────────────────────────────────────────────
    //  I/O helpers
    // ─────────────────────────────────────────────────────────────────────────

    /// <summary>
    /// Reads exactly <paramref name="count"/> bytes from <paramref name="stream"/>.
    /// Returns null if EOF is reached before all bytes arrive.
    /// </summary>
    private static async Task<byte[]?> ReadExactAsync(
        Stream stream, int count, CancellationToken ct)
    {
        var buf   = new byte[count];
        int total = 0;

        while (total < count)
        {
            int n = await stream.ReadAsync(buf.AsMemory(total, count - total), ct);
            if (n == 0) return null; // EOF
            total += n;
        }

        return buf;
    }

    /// <summary>Discards <paramref name="bytes"/> bytes from the stream.</summary>
    private static async Task DrainAsync(Stream stream, int bytes, CancellationToken ct)
    {
        var   scratch = new byte[4096];
        int   drained = 0;
        while (drained < bytes)
        {
            int want = Math.Min(scratch.Length, bytes - drained);
            int n    = await stream.ReadAsync(scratch.AsMemory(0, want), ct);
            if (n == 0) return;
            drained += n;
        }
    }

    /// <summary>
    /// Writes a framed Native Messaging response:
    ///   [ 4-byte LE length ][ UTF-8 JSON ]
    /// Protected by _writeLock so concurrent calls cannot interleave bytes.
    /// </summary>
    private async Task WriteFramedAsync(Stream stdout, string json, CancellationToken ct)
    {
        byte[] payload  = Encoding.UTF8.GetBytes(json);
        byte[] lenBytes = BitConverter.GetBytes((uint)payload.Length);

        await _writeLock.WaitAsync(ct);
        try
        {
            await stdout.WriteAsync(lenBytes.AsMemory(0, 4), ct);
            await stdout.WriteAsync(payload.AsMemory(), ct);
            await stdout.FlushAsync(ct);
        }
        finally
        {
            _writeLock.Release();
        }
    }

    // ─────────────────────────────────────────────────────────────────────────
    //  Utility
    // ─────────────────────────────────────────────────────────────────────────

    private static string ErrorPayload(string message)
        => JsonSerializer.Serialize(new { ok = false, error = message }, JsonOpts);

    private static bool TryGetInt(JsonNode node, out int value)
    {
        try
        {
            value = node.GetValue<int>();
            return true;
        }
        catch
        {
            value = 0;
            return false;
        }
    }

    private static string Cap(string s, int max)
        => s.Length <= max ? s : string.Concat(s.AsSpan(0, max), "…");
}
