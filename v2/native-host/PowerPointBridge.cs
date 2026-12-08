// ─────────────────────────────────────────────────────────────────────────────
//  PowerPointBridge.cs
//  All PowerPoint COM interop operations.
//
//  THREADING MODEL:
//    PowerPoint's COM object model requires an STA (Single-Threaded Apartment)
//    thread. This class is designed to be called from any thread: every public
//    method spins up a short-lived STA thread, runs the COM work, marshals any
//    exception back to the caller, and returns a JSON string result.
//
//    Pattern used throughout:
//      string result = RunOnSta(() => { /* COM work */ return "{...}"; });
//
//  POWERPOINT ATTACHMENT:
//    Marshal.GetActiveObject("PowerPoint.Application") attaches to the already-
//    running PowerPoint process. This is the same technique used by the v1.0
//    VSTO bridge, but called from a standalone .NET 8 process instead of from
//    inside PowerPoint's own AppDomain.
//
//  ZOOM FEATURE:
//    Identical logic to v1.0's BridgeServer.cs PrepareZoom/CleanupZoom, but
//    ported to .NET 8's type system.
//    - Duplicate slides are named  "ZoomSlide_{origIdx}_{shapeName}"
//      so the zoom map can be rebuilt if this process restarts.
//    - Shape removal uses Left = -10000 (off-canvas move), NOT shape.Delete(),
//      because Delete() on placeholder shapes throws a COMException and
//      corrupts the COM shapes enumerator.
//    - Animations are stripped from zoom slides so GotoSlide doesn't land on
//      an empty canvas with all content hidden behind entrance animations.
//
//  JSON RETURN CONTRACT:
//    Every public method returns either:
//      { "ok": true, ...additional fields }
//    or:
//      { "ok": false, "error": "human-readable message" }
// ─────────────────────────────────────────────────────────────────────────────

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text.Json;
using System.Threading;
using Microsoft.Office.Interop.PowerPoint;

// ── Namespace disambiguation ───────────────────────────────────────────────────
//
// Both Microsoft.Office.Core and Microsoft.Office.Interop.PowerPoint define a
// type called "Shape".  A blanket "using Microsoft.Office.Core;" would make
// every unqualified "Shape" reference ambiguous → CS0104.
//
// Solution: do NOT import Microsoft.Office.Core as a namespace.
// Instead, alias only the three specific Core types actually used in this file.
// Everything else (Shape, Slide, Application, SlideShowView, etc.) then
// unambiguously resolves to Microsoft.Office.Interop.PowerPoint.
//
using MsoTriState    = Microsoft.Office.Core.MsoTriState;
using MsoShapeType   = Microsoft.Office.Core.MsoShapeType;

namespace SlideNavigatorHost;

[SupportedOSPlatform("windows")]
internal sealed class PowerPointBridge
{
    private readonly Logger _logger;

    // ── Zoom state ────────────────────────────────────────────────────────────
    // Key: original 1-based slide index
    // Value: the 1-based index of the hidden zoom-duplicate slide
    private readonly Dictionary<int, int> _zoomMap = new();

    // Tag embedded in every zoom-duplicate slide Name so we can find them for
    // cleanup and can rebuild the map after a process restart.
    private const string ZoomSlideTag = "ZoomSlide_";

    // Slide padding fraction when scaling a zoom target to fill the slide.
    private const double ZoomPadFraction = 0.05; // 5% padding on each side

    // Shape-area thresholds: shapes must be between 5 % and 85 % of the slide
    // area to qualify as a zoom target.  This excludes tiny logos / footers
    // and near-full-slide background images.
    private const double MinAreaFraction = 0.05;
    private const double MaxAreaFraction = 0.85;

    // Shape-centre edge exclusion: the shape's centre must be in the inner
    // 70 % of the slide on both axes.  15 % edge band excludes decorations.
    private const double EdgeFraction = 0.15;

    public PowerPointBridge(Logger logger)
    {
        _logger = logger;
    }

    // ─────────────────────────────────────────────────────────────────────────
    //  Public command handlers — called from NativeMessagingHost.Dispatch()
    // ─────────────────────────────────────────────────────────────────────────

    public string Ping()
    {
        _logger.Info("Ping");
        return Ok(new { version = BuildInfo.Version });
    }

    public string Goto(int slideIndex)
    {
        _logger.Info($"Goto slideIndex={slideIndex}");
        return RunOnSta(() =>
        {
            var view = GetSlideShowView();
            // msoFalse = navigate by INDEX (not by slide number).
            // Hidden zoom-duplicate slides are only reachable by index.
            view.GotoSlide(slideIndex, MsoTriState.msoFalse);
            _logger.Info($"Goto: navigated to slide {slideIndex}");
            return Ok();
        });
    }

    public string Next()
    {
        _logger.Info("Next");
        return RunOnSta(() =>
        {
            var view = GetSlideShowView();
            view.Next();
            return Ok();
        });
    }

    public string Prev()
    {
        _logger.Info("Prev");
        return RunOnSta(() =>
        {
            var view = GetSlideShowView();
            view.Previous();
            return Ok();
        });
    }

    /// <summary>
    /// Fast-forwards all pending entrance animations on the current slide.
    /// Uses GetClickCount / GetClickIndex to determine remaining animation
    /// steps and calls view.Next() once per step with a 30 ms delay.
    /// Safety cap of 50 iterations prevents infinite loops on malformed decks.
    /// </summary>
    public string SkipAnimations(int slideIndex)
    {
        _logger.Info($"SkipAnimations slideIndex={slideIndex}");
        return RunOnSta(() =>
        {
            var view   = GetSlideShowView();
            const int  MaxIterations = 50;
            const int  DelayMs       = 30;
            int        iterations    = 0;

            while (iterations < MaxIterations)
            {
                int total   = view.GetClickCount();
                int current = view.GetClickIndex();

                _logger.Debug($"SkipAnimations: click {current}/{total}  iteration={iterations}");

                if (current >= total) break;

                view.Next();
                Thread.Sleep(DelayMs);
                iterations++;
            }

            if (iterations >= MaxIterations)
                _logger.Warning($"SkipAnimations: hit safety cap of {MaxIterations} iterations");
            else
                _logger.Info($"SkipAnimations: complete after {iterations} steps");

            return Ok();
        });
    }

    /// <summary>
    /// Scans every slide in the active presentation for zoom-target shapes
    /// (priority: chart > image > largest shape meeting area/position criteria).
    /// For each qualifying shape, creates a hidden duplicate slide with the
    /// target scaled to fill the slide (5 % padding) and a Morph transition.
    /// Returns { ok: true, zoomMap: { "3": 4, "7": 8, ... } } where each
    /// key is a 1-based original slide index and the value is the duplicate's
    /// 1-based index.
    /// </summary>
    public string PrepareZoom()
    {
        _logger.Info("PrepareZoom: starting");
        return RunOnSta(() =>
        {
            _zoomMap.Clear();

            var pptApp = GetPowerPoint();
            var pres   = pptApp.ActivePresentation;

            // Snapshot the original slide count BEFORE we start adding duplicates.
            // As we add zoom slides, the total count grows; we must only iterate
            // the originals.
            int originalCount = pres.Slides.Count;
            _logger.Info($"PrepareZoom: {originalCount} original slides");

            // Insert offset tracks how many zoom slides we have already added
            // before the current original slide (so we insert at the right position).
            int insertOffset = 0;

            for (int origIdx = 1; origIdx <= originalCount; origIdx++)
            {
                // The slide's actual index shifts as we add duplicates before it
                int shiftedIdx = origIdx + insertOffset;
                var slide      = pres.Slides[shiftedIdx];

                Shape? target = FindZoomTarget(slide);
                if (target is null)
                {
                    _logger.Debug($"PrepareZoom: slide {origIdx} — no qualifying zoom target found");
                    continue;
                }

                _logger.Info($"PrepareZoom: slide {origIdx} — target shape '{target.Name}' type={target.Type}");

                // Create a duplicate slide immediately after the original
                var dupe = CreateZoomDuplicate(pres, slide, target, shiftedIdx, origIdx);
                if (dupe is null) continue;

                int dupeIdx = dupe.SlideIndex;
                _zoomMap[origIdx] = dupeIdx;
                insertOffset++;

                _logger.Info($"PrepareZoom: created zoom slide {dupeIdx} for original {origIdx}");
            }

            // Rebuild a serialisable string-keyed dictionary for the JSON response
            var mapForJson = new Dictionary<string, int>();
            foreach (var (k, v) in _zoomMap) mapForJson[k.ToString()] = v;

            _logger.Info($"PrepareZoom: complete — {_zoomMap.Count} zoom slides created");
            return Ok(new { zoomMap = mapForJson });
        });
    }

    /// <summary>
    /// Deletes all slides whose Name starts with ZoomSlideTag.
    /// Iterates backwards to avoid index-shift issues during deletion.
    /// </summary>
    public string CleanupZoom()
    {
        _logger.Info("CleanupZoom: starting");
        return RunOnSta(() =>
        {
            var pptApp = GetPowerPoint();
            var slides = pptApp.ActivePresentation.Slides;
            int deleted = 0;

            // Iterate backwards — deleting a slide shifts all higher indices down
            for (int i = slides.Count; i >= 1; i--)
            {
                try
                {
                    var slide = slides[i];
                    if (slide.Name.StartsWith(ZoomSlideTag, StringComparison.OrdinalIgnoreCase))
                    {
                        _logger.Debug($"CleanupZoom: deleting slide {i} '{slide.Name}'");
                        slide.Delete();
                        deleted++;
                    }
                }
                catch (COMException ex)
                {
                    _logger.Warning($"CleanupZoom: COMException on slide {i}: {ex.Message}");
                }
            }

            _zoomMap.Clear();
            _logger.Info($"CleanupZoom: deleted {deleted} zoom slides");
            return Ok(new { deleted });
        });
    }

    // ─────────────────────────────────────────────────────────────────────────
    //  COM attachment helpers
    // ─────────────────────────────────────────────────────────────────────────

    // ── P/Invoke declarations ─────────────────────────────────────────────────
    //
    // Marshal.GetActiveObject() was removed in .NET 5 because it is
    // Windows-only.  The replacement is to P/Invoke the two underlying Windows
    // API functions directly from their DLLs — which is what the old managed
    // method was doing internally anyway.
    //
    //  CLSIDFromProgID  (ole32.dll)
    //    Converts a human-readable ProgID string ("PowerPoint.Application") to
    //    the COM class GUID (CLSID) that identifies it in the Windows Registry.
    //
    //  GetActiveObject  (oleaut32.dll)
    //    Looks up the Running Object Table (ROT) for a currently-running COM
    //    server with the given CLSID and returns its IUnknown pointer.
    //    Returns MK_E_UNAVAILABLE (0x800401E3) when no matching instance exists.

    [DllImport("ole32.dll")]
    private static extern int CLSIDFromProgID(
        [MarshalAs(UnmanagedType.LPWStr)] string lpszProgID,
        out Guid lpclsid);

    [DllImport("oleaut32.dll")]
    private static extern int GetActiveObject(
        ref Guid rclsid,
        IntPtr pvReserved,
        [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

    // HRESULT value returned by GetActiveObject when no instance is registered
    private const int MK_E_UNAVAILABLE = unchecked((int)0x800401E3);

    /// <summary>
    /// Attaches to the already-running PowerPoint instance via the Windows
    /// Running Object Table (ROT).
    /// Throws <see cref="InvalidOperationException"/> with a user-friendly
    /// message if PowerPoint is not currently open.
    /// </summary>
    private static Application GetPowerPoint()
    {
        // Step 1 — resolve "PowerPoint.Application" ProgID → CLSID
        int hr = CLSIDFromProgID("PowerPoint.Application", out Guid clsid);
        if (hr != 0)
            Marshal.ThrowExceptionForHR(hr);

        // Step 2 — look up the running instance in the ROT
        hr = GetActiveObject(ref clsid, IntPtr.Zero, out object comObj);

        if (hr == MK_E_UNAVAILABLE)
            throw new InvalidOperationException(
                "PowerPoint is not running. Open a presentation and try again.");

        if (hr != 0)
            Marshal.ThrowExceptionForHR(hr);

        return (Application)comObj;
    }

    /// <summary>
    /// Returns the active SlideShowView (fullscreen presentation in progress).
    /// Throws if no slideshow is running.
    /// </summary>
    private static SlideShowView GetSlideShowView()
    {
        var pptApp = GetPowerPoint();

        if (pptApp.SlideShowWindows.Count < 1)
            throw new InvalidOperationException(
                "No slideshow is running. Start the presentation (F5) first.");

        return pptApp.SlideShowWindows[1].View;
    }

    // ─────────────────────────────────────────────────────────────────────────
    //  Zoom helpers
    // ─────────────────────────────────────────────────────────────────────────

    /// <summary>
    /// Finds the best zoom-target shape on a slide.
    /// Priority: chart > embedded OLE object > picture > largest qualifying shape.
    /// Shapes are filtered by:
    ///   • area between MinAreaFraction and MaxAreaFraction of the slide
    ///   • centre within the inner (1 - 2*EdgeFraction) band of the slide
    /// </summary>
    private Shape? FindZoomTarget(Slide slide)
    {
        float slideW = slide.CustomLayout.Width;
        float slideH = slide.CustomLayout.Height;
        float slideArea = slideW * slideH;

        Shape? bestChart   = null;
        Shape? bestPicture = null;
        Shape? bestLargest = null;
        float  largestArea = 0;

        foreach (Shape shape in slide.Shapes)
        {
            if (!IsQualifyingShape(shape, slideW, slideH, slideArea)) continue;

            switch (shape.Type)
            {
                case MsoShapeType.msoChart:
                    bestChart ??= shape;
                    break;

                case MsoShapeType.msoEmbeddedOLEObject:
                    bestPicture ??= shape; // Treat embedded objects like pictures
                    break;

                case MsoShapeType.msoPicture:
                    bestPicture ??= shape;
                    break;
            }

            float area = shape.Width * shape.Height;
            if (area > largestArea)
            {
                largestArea = area;
                bestLargest = shape;
            }
        }

        return bestChart ?? bestPicture ?? bestLargest;
    }

    /// <summary>
    /// Returns true if the shape meets the area and position criteria for
    /// being a zoom target (not a logo, footer, or full-slide background).
    /// </summary>
    private static bool IsQualifyingShape(
        Shape shape, float slideW, float slideH, float slideArea)
    {
        // Skip placeholders (title, subtitle, content boxes)
        if (shape.Type == MsoShapeType.msoPlaceholder) return false;

        float area     = shape.Width * shape.Height;
        float fraction = area / slideArea;

        if (fraction < MinAreaFraction || fraction > MaxAreaFraction) return false;

        // Shape centre must be in the inner band (excludes edge decorations)
        float cx = shape.Left + shape.Width  / 2f;
        float cy = shape.Top  + shape.Height / 2f;

        float edgeX = slideW * (float)EdgeFraction;
        float edgeY = slideH * (float)EdgeFraction;

        return cx > edgeX && cx < slideW - edgeX &&
               cy > edgeY && cy < slideH - edgeY;
    }

    /// <summary>
    /// Creates a hidden duplicate of <paramref name="sourceSlide"/> immediately
    /// after it in the deck.  Removes all shapes except the target, scales the
    /// target to fill the slide (with padding), strips all animations, applies
    /// a Morph transition, hides the slide, and names it with ZoomSlideTag.
    /// Returns the newly created Slide, or null on failure.
    /// </summary>
    private Slide? CreateZoomDuplicate(
        Presentation pres,
        Slide        sourceSlide,
        Shape        targetShape,
        int          sourceSlideIdx,   // current (shifted) 1-based index
        int          originalSlideIdx) // logical original 1-based index (for naming)
    {
        try
        {
            // Copy the source slide to create the duplicate
            sourceSlide.Copy();
            pres.Slides.Paste(sourceSlideIdx + 1); // insert immediately after source

            var dupe = pres.Slides[sourceSlideIdx + 1];

            // Name the duplicate so CleanupZoom and map-rebuild can find it
            dupe.Name = $"{ZoomSlideTag}{originalSlideIdx}_{SanitiseName(targetShape.Name)}";

            // Hide it — it should not appear in normal slideshow flow.
            // When we navigate to it explicitly with GotoSlide(dupeIdx, msoFalse),
            // hidden slides ARE reachable by index.
            dupe.SlideShowTransition.Hidden = MsoTriState.msoTrue;

            // ── Remove all shapes except the zoom target ──────────────────────
            // CRITICAL: Do NOT call shape.Delete() on shapes that might be
            // PowerPoint placeholders — this throws a COMException and corrupts
            // the COM Shapes enumerator.  Move off-canvas instead.
            string targetName = targetShape.Name;
            foreach (Shape s in dupe.Shapes)
            {
                if (s.Name == targetName) continue; // keep the target
                try
                {
                    s.Left = -10000;
                    s.Top  = -10000;
                }
                catch (COMException)
                {
                    // Some shapes cannot be moved (e.g. locked decorations) — ignore
                }
            }

            // ── Find the target on the duplicate and scale it ─────────────────
            Shape? dupeTarget = null;
            foreach (Shape s in dupe.Shapes)
            {
                if (s.Name == targetName) { dupeTarget = s; break; }
            }

            if (dupeTarget is null)
            {
                _logger.Warning($"PrepareZoom: could not find '{targetName}' on duplicate slide — skipping");
                dupe.Delete();
                return null;
            }

            float slideW   = dupe.CustomLayout.Width;
            float slideH   = dupe.CustomLayout.Height;
            float padX     = slideW * (float)ZoomPadFraction;
            float padY     = slideH * (float)ZoomPadFraction;
            float availW   = slideW - 2 * padX;
            float availH   = slideH - 2 * padY;

            // Scale to fill available area while preserving aspect ratio
            float origW = dupeTarget.Width;
            float origH = dupeTarget.Height;

            float scaleW = availW / origW;
            float scaleH = availH / origH;
            float scale  = Math.Min(scaleW, scaleH);

            dupeTarget.LockAspectRatio = MsoTriState.msoFalse;
            dupeTarget.Width  = origW * scale;
            dupeTarget.Height = origH * scale;

            // Centre the scaled shape on the slide
            dupeTarget.Left = padX + (availW - dupeTarget.Width)  / 2f;
            dupeTarget.Top  = padY + (availH - dupeTarget.Height) / 2f;

            // ── Strip all animations from the duplicate ────────────────────────
            StripAnimations(dupe);

            // ── Apply Morph transition (type 65) to BOTH slides ───────────────
            // Morph requires that both the source and destination slide use it.
            // On the source slide this was set (or will be set) when preparing;
            // here we set it on the duplicate.
            // ppTransitionTypeMorph = 65 (not in the old interop enum, use int cast)
            dupe.SlideShowTransition.EntryEffect       = (PpEntryEffect)65;
            dupe.SlideShowTransition.Duration          = 0.4f;
            dupe.SlideShowTransition.AdvanceOnTime     = MsoTriState.msoFalse;
            dupe.SlideShowTransition.AdvanceOnClick    = MsoTriState.msoFalse;

            sourceSlide.SlideShowTransition.EntryEffect = (PpEntryEffect)65;
            sourceSlide.SlideShowTransition.Duration    = 0.4f;

            _logger.Debug($"CreateZoomDuplicate: done — dupe index={dupe.SlideIndex}  name='{dupe.Name}'");
            return dupe;
        }
        catch (Exception ex)
        {
            _logger.Error($"CreateZoomDuplicate: exception for slide {originalSlideIdx}: {ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// Removes all entrance animations from a slide.
    /// Loops MainSequence effects from the end (index 1 in COM is 1-based) until
    /// the sequence is empty.  Then removes all InteractiveSequences by deleting
    /// their effects individually (the Sequence itself has no Delete() method).
    ///
    /// IMPORTANT: Do NOT iterate a COM collection forward while deleting from it.
    /// Use index 1 in a while loop so the collection shrinks from the front.
    /// </summary>
    private void StripAnimations(Slide slide)
    {
        try
        {
            var tl = slide.TimeLine;

            // Main sequence
            while (tl.MainSequence.Count > 0)
            {
                try { tl.MainSequence[1].Delete(); }
                catch { break; }
            }

            // Interactive sequences
            for (int s = 1; s <= tl.InteractiveSequences.Count; s++)
            {
                var seq = tl.InteractiveSequences[s];
                while (seq.Count > 0)
                {
                    try { seq[1].Delete(); }
                    catch { break; }
                }
            }
        }
        catch (Exception ex)
        {
            _logger.Warning($"StripAnimations: {ex.Message}");
        }
    }

    /// <summary>
    /// Removes characters that would corrupt the slide Name field or the
    /// log output (forward-slashes, colons, etc.).
    /// </summary>
    private static string SanitiseName(string name)
        => name.Replace(' ', '_')
               .Replace('/',  '-')
               .Replace('\\', '-')
               .Replace(':',  '-');

    // ─────────────────────────────────────────────────────────────────────────
    //  STA thread runner
    // ─────────────────────────────────────────────────────────────────────────

    /// <summary>
    /// Runs <paramref name="work"/> on a new STA thread, waits for completion,
    /// and returns its string result.  Any exception thrown by <paramref name="work"/>
    /// is caught here and returned as an error-JSON string.
    ///
    /// WHY STA:
    ///   PowerPoint's COM interfaces are apartment-threaded (STA).  Calling them
    ///   from an MTA thread (the default for .NET thread-pool / async tasks)
    ///   forces COM to marshal every call via a hidden STA proxy — which is both
    ///   slower and causes intermittent RPC_E_CANTCALLOUT_ININPUTSYNCCALL errors
    ///   during fullscreen slideshow.  Using a dedicated STA thread eliminates
    ///   all marshalling overhead and these errors entirely.
    /// </summary>
    private string RunOnSta(Func<string> work)
    {
        string? result    = null;
        Exception? caught = null;

        var thread = new Thread(() =>
        {
            try   { result = work(); }
            catch (Exception ex) { caught = ex; }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join(); // block the calling async task; STA threads are short-lived

        if (caught is not null)
        {
            _logger.Error($"RunOnSta caught: {caught}");
            return Ok(false, caught.Message);
        }

        return result ?? Ok(false, "COM call returned no result");
    }

    // ─────────────────────────────────────────────────────────────────────────
    //  JSON response builders
    // ─────────────────────────────────────────────────────────────────────────

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        WriteIndented      = false,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
    };

    private static string Ok(object? extra = null)
    {
        if (extra is null) return """{"ok":true}""";

        // Merge { ok: true } with the extra fields
        var extraJson = JsonSerializer.Serialize(extra, JsonOpts);
        return extraJson.Length > 2
            ? $"{{\"ok\":true,{extraJson[1..^1]}}}" // strip outer {} and merge
            : """{"ok":true}""";
    }

    private static string Ok(bool success, string errorMessage)
        => JsonSerializer.Serialize(
            new { ok = success, error = errorMessage }, JsonOpts);
}